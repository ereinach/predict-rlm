import argparse
import asyncio
import contextvars
import json
import logging
import os
import random
import re
import shutil
import time
from datetime import datetime

import dspy
from spreadsheet_rlm import SpreadsheetRLM
from tqdm import tqdm

from predict_rlm import File

LM = "openai/gpt-5.4"
SUB_LM = "openai/gpt-5.1"


def get_failed_task_ids():
    """Read the latest run's eval logs and return task IDs that failed."""
    latest_file = os.path.join("logs", "latest")
    if not os.path.exists(latest_file):
        print("No latest run found. Run eval first.")
        return None
    with open(latest_file) as f:
        run_dir = f.read().strip()
    if not os.path.isdir(run_dir):
        print(f"Run dir not found: {run_dir}")
        return None

    failed = set()
    for task_dir in os.listdir(run_dir):
        task_path = os.path.join(run_dir, task_dir)
        if not os.path.isdir(task_path):
            continue
        # Check all eval logs for this task
        for fname in os.listdir(task_path):
            if fname.startswith("eval_") and fname.endswith(".log"):
                with open(os.path.join(task_path, fname)) as f:
                    first_line = f.readline().strip()
                if first_line == "FAIL":
                    failed.add(task_dir)
                    break
    print(f"Found {len(failed)} failed tasks in {run_dir}")
    return failed


def discover_test_cases(spreadsheet_dir, task_id):
    """Discover input/answer file pairs for a task, handling naming variants.

    Datasets use inconsistent naming across tasks and dataset versions:
      - sample_data_200:            {idx}_{id}_input.xlsx / {idx}_{id}_answer.xlsx  (3 cases)
      - spreadsheetbench_verified_400: {idx}_{id}_init.xlsx / {idx}_{id}_golden.xlsx (1 case)
      - 5 tasks in verified_400 (13284, 32023, 32789, 56274, 58109):
            initial.xlsx / golden.xlsx  (unnumbered, treated as case 1)
      - 1 task (42930) has a golden file with a wrong ID in its filename (upstream bug)

    Returns list of (idx, input_path, answer_path) tuples sorted by idx.
    """
    if not os.path.isdir(spreadsheet_dir):
        return []

    files = os.listdir(spreadsheet_dir)
    cases = []

    # Numbered naming: {idx}_{task_id}_{role}.xlsx
    input_pattern = re.compile(rf"^(\d+)_{re.escape(task_id)}_(init|input)\.xlsx$")
    for f in files:
        m = input_pattern.match(f)
        if m:
            idx = int(m.group(1))
            input_path = os.path.join(spreadsheet_dir, f)
            # Try all answer naming variants
            answer_path = None
            for suffix in ("answer", "golden"):
                candidate = os.path.join(spreadsheet_dir, f"{idx}_{task_id}_{suffix}.xlsx")
                if os.path.exists(candidate):
                    answer_path = candidate
                    break
            # Fallback: answer file might have wrong ID (upstream bug, e.g. task 42930)
            if answer_path is None:
                for af in files:
                    if af.startswith(f"{idx}_") and af.endswith((".xlsx",)) and af != f:
                        if "_golden." in af or "_answer." in af:
                            answer_path = os.path.join(spreadsheet_dir, af)
                            break
            cases.append((idx, input_path, answer_path))

    # Unnumbered naming: initial.xlsx / golden.xlsx
    if not cases:
        init = os.path.join(spreadsheet_dir, "initial.xlsx")
        golden = os.path.join(spreadsheet_dir, "golden.xlsx")
        if os.path.exists(init):
            answer_path = golden if os.path.exists(golden) else None
            cases.append((1, init, answer_path))

    cases.sort(key=lambda x: x[0])
    return cases


RLM_LOGGER = "dspy.predict.rlm"

_current_log_file: contextvars.ContextVar[str | None] = contextvars.ContextVar(
    "current_log_file", default=None
)


class _TaskFileHandler(logging.Handler):
    """Routes log records to the file set by each async task's ContextVar."""

    def emit(self, record):
        log_file = _current_log_file.get()
        if log_file is None:
            return
        with open(log_file, "a") as f:
            f.write(self.format(record) + "\n")


def setup_run_logging(log_dir="logs"):
    """Create a run folder and suppress noisy loggers. Returns the run dir path."""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = os.path.join(log_dir, f"run_{timestamp}")
    os.makedirs(run_dir, exist_ok=True)

    # Only let the RLM logger through; silence everything else
    logging.getLogger().setLevel(logging.WARNING)
    rlm_logger = logging.getLogger(RLM_LOGGER)
    rlm_logger.setLevel(logging.DEBUG)

    handler = _TaskFileHandler()
    handler.setFormatter(logging.Formatter("%(message)s"))
    rlm_logger.addHandler(handler)

    return run_dir


def get_model_config(model: str):
    if model == "openai/gpt-5.4":
        return dict(
            model=model,
            num_retries=5,
            reasoning_effort="low",
        )
    elif model == "openai/mercury-2":
        return dict(
            model="openai/mercury-2",
            api_base="https://api.inceptionlabs.ai/v1",
            api_key=os.environ["INCEPTION_API_KEY"],
            num_retries=5,
            extra_body={"reasoning_effort": "instant"},
        )
    else:
        return dict(
            model=model,
        )


async def run_benchmark(opt):
    run_dir = setup_run_logging()
    print(f"Logs: {run_dir}/")

    dataset_path = os.path.abspath(f"data/{opt.dataset}")
    with open(f"{dataset_path}/dataset.json") as fp:
        dataset = json.load(fp)

    output_dir = f"{dataset_path}/outputs/{opt.setting}_{opt.model}"
    os.makedirs(output_dir, exist_ok=True)

    config = get_model_config(LM)

    lm = dspy.LM(**config, cache=False)
    sub_lm = dspy.LM(SUB_LM, reasoning_effort="none", cache=False)

    rlm = SpreadsheetRLM(
        lm=lm,
        sub_lm=sub_lm,
        max_iterations=opt.max_iterations,
        verbose=True,
        debug=True,
    )

    ran = 0
    succeeded = 0
    skipped = 0
    start_time = time.time()

    # Build work items
    work_items = []
    tasks = dataset[:]
    random.Random(13).shuffle(tasks)
    if opt.limit:
        tasks = tasks[: opt.limit]
    if opt.task:
        tasks = [d for d in dataset if str(d["id"]) == opt.task]
    if opt.tasks:
        task_ids = {t.strip() for t in opt.tasks.split(",")}
        tasks = [d for d in dataset if str(d["id"]) in task_ids]
    if opt.rerun_failed:
        failed_ids = get_failed_task_ids()
        if failed_ids is None:
            return
        tasks = [d for d in tasks if str(d["id"]) in failed_ids]
        opt.overwrite = True
    for data in tasks:
        task_id = str(data["id"])
        instruction = data["instruction"]
        spreadsheet_dir = f"{dataset_path}/{data['spreadsheet_path']}"

        cases = discover_test_cases(spreadsheet_dir, task_id)
        for idx, input_file, _answer_path in cases:
            output_file = f"{output_dir}/{idx}_{task_id}_output.xlsx"

            if os.path.exists(output_file) and not opt.overwrite:
                skipped += 1
                continue

            work_items.append((task_id, idx, input_file, output_file, instruction))

    queue = asyncio.Queue()
    for item in work_items:
        queue.put_nowait(item)

    pbar = tqdm(total=len(work_items), desc="Running RLM")

    async def worker():
        nonlocal ran, succeeded
        while True:
            try:
                task_id, idx, input_file, output_file, instruction = queue.get_nowait()
            except asyncio.QueueEmpty:
                break

            task_dir = os.path.join(run_dir, str(task_id))
            os.makedirs(task_dir, exist_ok=True)
            log_file = os.path.join(task_dir, f"run_{idx}.log")

            ran += 1
            t0 = time.time()
            ok = False
            _current_log_file.set(log_file)
            try:
                result = await rlm.aforward(
                    spreadsheet=File(path=input_file),
                    instruction=instruction,
                )
                if result and result.path and os.path.exists(result.path):
                    shutil.copy2(result.path, output_file)
                    ok = True
                    succeeded += 1
                else:
                    print(f"No output for {task_id} test case {idx}")
            except Exception as e:
                print(f"Error on {task_id} test case {idx}: {e}")
                with open(log_file, "a") as f:
                    f.write(f"\nERROR: {e}\n")
            finally:
                elapsed = time.time() - t0
                mins, secs = divmod(int(elapsed), 60)
                with open(log_file, "a") as f:
                    f.write(f"\n{'=' * 40}\n")
                    f.write(f"STATS: task {task_id} case {idx}\n")
                    f.write(f"{'=' * 40}\n")
                    f.write(f"Duration: {mins}m {secs}s\n")
                    f.write(f"Result: {'OK' if ok else 'FAIL'}\n")
                pbar.update(1)

    await asyncio.gather(*(worker() for _ in range(opt.concurrency)))
    pbar.close()
    run_duration = time.time() - start_time

    # Count total outputs on disk
    total_outputs = len([f for f in os.listdir(output_dir) if f.endswith("_output.xlsx")])

    # Collect LM stats
    lm_history = list(lm.history)
    sub_lm_history = list(sub_lm.history)

    lm_cost = sum(e.get("cost", 0) or 0 for e in lm_history)
    lm_input = sum(e.get("usage", {}).get("prompt_tokens", 0) or 0 for e in lm_history)
    lm_output = sum(e.get("usage", {}).get("completion_tokens", 0) or 0 for e in lm_history)

    sub_lm_cost = sum(e.get("cost", 0) or 0 for e in sub_lm_history)
    sub_lm_input = sum(e.get("usage", {}).get("prompt_tokens", 0) or 0 for e in sub_lm_history)
    sub_lm_output = sum(
        e.get("usage", {}).get("completion_tokens", 0) or 0 for e in sub_lm_history
    )

    total_cost = lm_cost + sub_lm_cost
    mins, secs = divmod(int(run_duration), 60)
    tasks_ran = succeeded + (ran - succeeded)

    # Print stats to both terminal and log
    stats = f"""
{"=" * 60}
RUN STATS
{"=" * 60}
Main LM:    {LM}
Sub-LM:     {SUB_LM}
Tasks:      {tasks_ran} ({succeeded}/{ran} test cases succeeded, {skipped} skipped)
Duration:   {mins}m {secs}s
Outputs:    {total_outputs} on disk

Main LM ({len(lm_history)} calls):
  Input:  {lm_input:,} tokens
  Output: {lm_output:,} tokens
  Cost:   ${lm_cost:.4f}

Sub-LM ({len(sub_lm_history)} calls):
  Input:  {sub_lm_input:,} tokens
  Output: {sub_lm_output:,} tokens
  Cost:   ${sub_lm_cost:.4f}

Total cost: ${total_cost:.4f}
{"=" * 60}

Outputs at: {output_dir}

To evaluate, run:
  uv run python evaluate_rlm.py --setting {opt.setting} --model {opt.model} --dataset {opt.dataset}"""

    print(stats)
    with open(os.path.join(run_dir, "summary.log"), "w") as f:
        f.write(stats)

    # Write a pointer so evaluate_rlm.py can find the latest run
    with open(os.path.join("logs", "latest"), "w") as f:
        f.write(run_dir)


def main():
    parser = argparse.ArgumentParser(description="Run SpreadsheetBench with RLM")
    parser.add_argument("--dataset", type=str, default="sample_data_200", help="Dataset name")
    parser.add_argument(
        "--setting",
        type=str,
        default="single",
        help="Setting name for output path (default: single)",
    )
    parser.add_argument(
        "--model",
        type=str,
        default="rlm",
        help="Model name for output path (default: rlm). "
        "Output goes to data/{dataset}/outputs/{setting}_{model}/",
    )
    parser.add_argument(
        "--sub_lm",
        type=str,
        default=None,
        help="Sub-LM model string (e.g. 'openai/gpt-4o')",
    )
    parser.add_argument(
        "--max_iterations", type=int, default=30, help="Max RLM iterations per task"
    )
    parser.add_argument(
        "--limit", type=int, default=None, help="Limit number of tasks (for testing)"
    )
    parser.add_argument(
        "--task", type=str, default=None, help="Run a specific task ID (e.g. '24-23')"
    )
    parser.add_argument(
        "--tasks",
        type=str,
        default=None,
        help="Comma-separated task IDs to run (e.g. '34210,32337,58499')",
    )
    parser.add_argument(
        "--overwrite", action="store_true", help="Overwrite existing output files"
    )
    parser.add_argument(
        "--rerun-failed",
        action="store_true",
        help="Re-run only tasks that failed evaluation in the latest run",
    )
    parser.add_argument("--concurrency", type=int, default=10, help="Max concurrent RLM tasks")
    parser.add_argument("--verbose", action="store_true", help="Verbose RLM output")
    parser.add_argument("--debug", action="store_true", help="Debug mode")
    opt = parser.parse_args()
    import nest_asyncio

    nest_asyncio.apply()
    asyncio.run(run_benchmark(opt))


if __name__ == "__main__":
    main()
