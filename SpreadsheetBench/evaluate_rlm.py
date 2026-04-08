import os
import re
import json
import datetime
import openpyxl
import argparse
import numpy as np
from tqdm import tqdm
from collections import defaultdict
from openpyxl.styles import PatternFill, Font

from run_bench import discover_test_cases


def datetime_to_float(dt):
    excel_start_date = datetime.datetime(1899, 12, 30)
    delta = dt - excel_start_date
    return delta.days + delta.seconds / 86400.0


def transform_value(v):
    if isinstance(v, (int, float)):
        v = round(float(v), 2)
    elif isinstance(v, datetime.time):
        v = str(v)[:-3]
    elif isinstance(v, datetime.datetime):
        v = round(datetime_to_float(v), 0)
    elif isinstance(v, str):
        try:
            v = round(float(v), 2)
        except ValueError:
            pass
    return v


def compare_cell_value(v1, v2):

    v1 = transform_value(v1)
    v2 = transform_value(v2)
    if (v1 == "" and v2 is None) or (v1 is None and v2 == ""):
        return True
    if (v1 == "" and v2 == "") or (v1 is None and v2 is None):
        return True
    if type(v1) != type(v2):
        # print(type(v1), type(v2))
        return False
    if v1 == v2:
        return True
    else:
        return False


def _get_color_rgb(color) -> str:
    """Extract RGB value from color object, defaulting to '00000000' if not a string."""
    if color and isinstance(color.rgb, str):
        return color.rgb
    return "00000000"


def _compare_colors(color1, color2) -> bool:
    """Compare two colors using only last 6 characters (RGB), ignoring alpha channel."""
    rgb1 = _get_color_rgb(color1)
    rgb2 = _get_color_rgb(color2)
    return rgb1[-6:] == rgb2[-6:]


def compare_fill_color(fill1, fill2) -> bool:
    """Compare fill colors between two cells."""
    return _compare_colors(fill1.fgColor, fill2.fgColor) and _compare_colors(
        fill1.bgColor, fill2.bgColor
    )


def compare_font_color(font_gt, font_proc) -> bool:
    """Compare font colors between two cells."""
    return _compare_colors(font_gt.color, font_proc.color)


def col_num2name(n):
    """ Convert a column number to an Excel column name """
    name = ''
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        name = chr(65 + remainder) + name
    return name


def col_name2num(name):
    """ Convert an Excel column name to a column number """
    num = 0
    for c in name:
        num = num * 26 + (ord(c) - ord('A') + 1)
    return num


_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]{1,4}\$?[0-9]{1,7}$")
_CELL_RANGE_RE = re.compile(
    r"^\$?[A-Za-z]{1,4}\$?[0-9]{1,7}:\$?[A-Za-z]{1,4}\$?[0-9]{1,7}$"
)
_COL_RANGE_RE = re.compile(r"^\$?[A-Za-z]{1,4}:\$?[A-Za-z]{1,4}$")
_ROW_RANGE_RE = re.compile(r"^\$?[0-9]{1,7}:\$?[0-9]{1,7}$")


def parse_cell_range(range_str):
    """ Parse a range string like 'A1:AB12' """
    start_cell, end_cell = range_str.split(':')
    start_col, start_row = '', ''
    for char in start_cell:
        if char.isdigit():
            start_row += char
        else:
            start_col += char
    
    end_col, end_row = '', ''
    for char in end_cell:
        if char.isdigit():
            end_row += char
        else:
            end_col += char

    return (col_name2num(start_col), int(start_row)), (col_name2num(end_col), int(end_row))


def generate_cell_names(range_str, ws=None):
    """Generate a list of all cell names in the specified range."""
    range_str = range_str.strip()
    if ':' not in range_str:
        return [range_str]

    start, end = [part.strip() for part in range_str.split(':', 1)]
    start_has_digits = any(char.isdigit() for char in start)
    end_has_digits = any(char.isdigit() for char in end)

    # Column-only ranges (e.g., "A:G") need row bounds from the worksheet
    if not start_has_digits and not end_has_digits:
        if ws is None:
            raise ValueError(
                f"Column-only range '{range_str}' requires worksheet to determine row bounds"
            )
        range_str = f"{start}1:{end}{ws.max_row}"
    (start_col, start_row), (end_col, end_row) = parse_cell_range(range_str)
    columns = [col_num2name(i) for i in range(start_col, end_col + 1)]
    cell_names = [f"{col}{row}" for col in columns for row in range(start_row, end_row + 1)]
    return cell_names


def _looks_like_reference(token: str) -> bool:
    if not token:
        return False
    stripped = token.strip()
    if not stripped:
        return False
    if "!" in stripped:
        return True
    core = stripped.strip("'\"").replace("$", "")
    core = core.strip()
    if _CELL_REF_RE.match(core):
        return True
    if _CELL_RANGE_RE.match(core):
        return True
    if _COL_RANGE_RE.match(core):
        return True
    if _ROW_RANGE_RE.match(core):
        return True
    return False


def split_answer_position(answer_position):
    """Split answer_position by commas, rejoining fragments that break inside sheet names."""
    raw_fragments = answer_position.split(',')
    parts = []
    buffer = []

    for fragment in raw_fragments:
        buffer.append(fragment)
        candidate = ','.join(buffer)
        if _looks_like_reference(candidate):
            cleaned = candidate.strip()
            if cleaned:
                parts.append(cleaned)
            buffer = []

    if buffer:
        dangling = ','.join(buffer).strip()
        if dangling:
            if parts:
                parts[-1] = f"{parts[-1]},{dangling}"
            else:
                parts.append(dangling)

    return parts


def _ensure_cell(cell_obj):
    """openpyxl returns tuples for range lookups; unwrap to a single cell."""
    while isinstance(cell_obj, tuple):
        if not cell_obj:
            return None
        cell_obj = cell_obj[0]
    return cell_obj


def cell_level_compare(wb_gt, wb_proc, sheet_name, cell_range):
    if sheet_name not in wb_proc:
        return False, f"Sheet '{sheet_name}' not found in output (has: {wb_proc.sheetnames})"
    ws_gt = wb_gt[sheet_name]
    ws_proc = wb_proc[sheet_name]

    cell_names = generate_cell_names(cell_range, ws=ws_gt)
    diffs = []
    matched = 0

    for cell_name in cell_names:
        cell_gt = _ensure_cell(ws_gt[cell_name])
        cell_proc = _ensure_cell(ws_proc[cell_name])

        if not compare_cell_value(cell_gt.value, cell_proc.value):
            diffs.append(
                f"  {sheet_name}!{cell_name}: expected={cell_gt.value!r} got={cell_proc.value!r}"
            )
        else:
            matched += 1

    total = len(cell_names)
    if diffs:
        header = f"Sheet '{sheet_name}' range {cell_range}: {matched}/{total} cells match"
        return False, header + "\n" + "\n".join(diffs)

    return True, f"Sheet '{sheet_name}' range {cell_range}: all {total} cells match"


def compare_workbooks(gt_file, proc_file, instruction_type, answer_position):
    if not os.path.exists(proc_file):
        return False, "Output file does not exist"
    # Open workbooks
    try:
        wb_gt = openpyxl.load_workbook(filename=gt_file, data_only=True)
        wb_proc = openpyxl.load_workbook(filename=proc_file, data_only=True)
    except Exception as e:
        return False, f"Failed to load workbooks: {e}"

    sheet_cell_ranges = split_answer_position(answer_position)
    result_list = []
    msg_list = []
    for sheet_cell_range in sheet_cell_ranges:
        sheet_cell_range = sheet_cell_range.strip()
        if '!' in sheet_cell_range:
            sheet_name, cell_range = sheet_cell_range.split('!', 1)
            sheet_name = sheet_name.strip().lstrip("'").rstrip("'")
        else:
            sheet_name = wb_gt.sheetnames[0]
            cell_range = sheet_cell_range

        # process sheet_name and cell_range
        sheet_name = sheet_name.lstrip("'").rstrip("'")
        cell_range = cell_range.strip().lstrip("'").rstrip("'")

        result, msg = cell_level_compare(wb_gt, wb_proc, sheet_name, cell_range)
        result_list.append(result)
        msg_list.append(msg)

    return all(result_list), "\n".join(msg_list)


def parse_option():
    parser = argparse.ArgumentParser("command line arguments for evaluation.")
    
    parser.add_argument('--model', type=str, default='llama', help='model name')
    parser.add_argument('--setting', type=str, default='single',
        help='four setting: single, multi_react_exec, multi_row_exec, multi_row_react_exec')
    parser.add_argument('--dataset', type=str, default="all_data_912", help='dataset name')
    parser.add_argument('--limit', type=int, default=None,
        help='Limit number of tasks to evaluate')
    parser.add_argument('--log_dir', type=str, default=None,
        help='run log directory to write per-test-case eval logs into (e.g. logs/run_20260407_141500)')

    opt = parser.parse_args()

    # Default to latest run dir if not specified
    if opt.log_dir is None:
        latest_file = os.path.join('logs', 'latest')
        if os.path.exists(latest_file):
            with open(latest_file) as f:
                opt.log_dir = f.read().strip()
            print(f"Using latest run: {opt.log_dir}")

    return opt


def evaluation(opt):
    dataset_path = os.path.abspath(f'data/{opt.dataset}')
    with open(f'{dataset_path}/dataset.json', 'r') as fp:
        dataset = json.load(fp)

    output_dir = f"{dataset_path}/outputs/{opt.setting}_{opt.model}"

    if opt.limit:
        dataset = dataset[:opt.limit]

    eval_results = []
    skipped = 0
    for data in tqdm(dataset):
        task_id = str(data['id'])
        spreadsheet_dir = f"{dataset_path}/spreadsheet/{task_id}"
        cases = discover_test_cases(spreadsheet_dir, task_id)

        # Check if any output exists for this task
        has_output = any(
            os.path.exists(f"{output_dir}/{idx}_{task_id}_output.xlsx")
            for idx, _, _ in cases
        )
        if not has_output:
            skipped += 1
            continue

        test_case_results = []
        for idx, _input_path, gt_path in cases:
            proc_path = f"{output_dir}/{idx}_{task_id}_output.xlsx"
            if gt_path is None:
                result, msg = False, "Answer file not found"
            else:
                try:
                    result, msg = compare_workbooks(gt_path, proc_path, data['instruction_type'], data['answer_position'])
                except Exception as e:
                    result, msg = False, f"Exception: {e}"

            if opt.log_dir:
                task_dir = os.path.join(opt.log_dir, task_id)
                os.makedirs(task_dir, exist_ok=True)
                eval_log = os.path.join(task_dir, f"eval_{idx}.log")
                with open(eval_log, 'w') as lf:
                    status = "PASS" if result else "FAIL"
                    lf.write(f"{status}\n")
                    lf.write(f"task: {data['id']} test_case: {idx}\n")
                    lf.write(f"type: {data['instruction_type']}\n")
                    lf.write(f"answer_position: {data['answer_position']}\n")
                    lf.write(f"gt:   {gt_path}\n")
                    lf.write(f"proc: {proc_path}\n")
                    lf.write(f"\n{msg}\n")

            test_case_results.append(int(result))
        soft_restriction = test_case_results.count(1) / len(test_case_results)
        hard_restriction = 0 if 0 in test_case_results else 1
        eval_results.append({
            'id': data['id'],
            'instruction_type': data['instruction_type'],
            'test_case_results': test_case_results,
            'soft_restriction': soft_restriction,
            'hard_restriction': hard_restriction,
        })

    # Print summary
    total = len(eval_results)
    if total > 0:
        avg_soft = sum(r['soft_restriction'] for r in eval_results) / total
        avg_hard = sum(r['hard_restriction'] for r in eval_results) / total
        print(f"\nEvaluated: {total} tasks (skipped {skipped} without outputs)")
        print(f"Soft restriction (avg): {avg_soft:.4f}")
        print(f"Hard restriction (avg): {avg_hard:.4f}")
        print(f"Tasks with all cases passing: {sum(r['hard_restriction'] for r in eval_results)}/{total}")
    else:
        print(f"\nNo tasks with outputs found in {output_dir}")

    os.makedirs('outputs', exist_ok=True)
    with open(f'outputs/eval_{opt.setting}_{opt.model}.json', 'w') as fp:
        json.dump(eval_results, fp, indent=4)


if __name__ == "__main__":
    opt = parse_option()
    print(opt)

    evaluation(opt)
