# File-Sync Tools

Host-side tools that operate on sandbox files.

## Problem

The RLM runs Python code in a sandboxed WASM environment (Pyodide/Deno) with its own in-memory filesystem (MEMFS). Host-side tools registered via `Skill(tools={...})` run on the host machine and cannot access sandbox file paths like `/sandbox/output/file.xlsx`.

Previously, files only synced from sandbox to host at `SUBMIT()` time, making it impossible for tools to read or modify sandbox files during execution.

## Solution: `@file_sync` decorator

The `file_sync` decorator marks tool parameters as sandbox file paths. The framework automatically handles the bidirectional sync:

1. **Before the tool call**: syncs the file from sandbox MEMFS to a temporary host directory
2. **Replaces the path**: the tool receives the host temp path instead of the sandbox path
3. **After the tool returns**: mounts the (possibly modified) file back into the sandbox MEMFS
4. **Cleanup**: removes the temp directory

```python
from predict_rlm import Skill, file_sync

@file_sync("file_path")
def recalculate(file_path: str) -> str:
    """Run LibreOffice on the file to evaluate formulas."""
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", file_path])
    return "ok"

skill = Skill(
    name="spreadsheet",
    tools={"recalculate": recalculate},
    ...
)
```

The RLM code in the sandbox just calls it normally:

```python
# Inside the sandbox — file_path is a sandbox MEMFS path
await recalculate(file_path="/sandbox/output/output_spreadsheet/file.xlsx")

# After the call, the file in MEMFS has been updated with the tool's changes
wb = load_workbook("/sandbox/output/output_spreadsheet/file.xlsx", data_only=True)
```

## API

```python
def file_sync(*param_names: str):
    """Mark tool parameters as sandbox file paths needing host sync."""
```

- `param_names`: Names of function parameters that contain sandbox file paths
- Works with both sync and async tool functions
- Works with both positional and keyword arguments
- Multiple parameters can be marked: `@file_sync("input_path", "output_path")`
- Non-string or `None` values for marked params are silently skipped

## Architecture

### Data flow

```
Sandbox (MEMFS)                Host                     Deno Runner
     |                           |                          |
     |-- tool_call(path) ------->|                          |
     |                           |-- sync_file req -------->|
     |                           |   (read MEMFS, write     |
     |                           |    to host temp dir)     |
     |                           |<-- sync_file resp -------|
     |                           |                          |
     |                           |  [tool runs on host      |
     |                           |   temp file]             |
     |                           |                          |
     |                           |-- mount_file req ------->|
     |                           |   (read host temp,       |
     |                           |    write to MEMFS)       |
     |                           |<-- mount_file resp ------|
     |                           |                          |
     |<-- tool response ---------|                          |
     |                           |                          |
     |  [sandbox reads the       |                          |
     |   modified file from      |                          |
     |   MEMFS normally]         |                          |
```

### Components modified

1. **`sandbox/runner.js`** (`responseReader`): Handles `sync_file` and `mount_file` JSON-RPC requests during tool execution. Previously, these were only handled in the main stdin loop (which is blocked during code execution).

2. **`interpreter.py`** (`JspiInterpreter`):
   - `_pending_file_ops`: dict mapping request IDs to `asyncio.Future` objects
   - `_sync_file_during_tool()`: sends sync_file request, awaits response via Future
   - `_mount_file_during_tool()`: sends mount_file request, awaits response via Future
   - `_execute_async()`: routes file-op responses to pending Futures
   - `_execute_tool_async()`: detects `_file_sync_args` on tools, handles sync before/after

3. **`rlm_skills.py`**: `file_sync()` decorator function

### Concurrency safety

All operations run in the async event loop thread (cooperative, single-threaded):

- `_execute_tool_async` is an asyncio Task
- File sync methods use `_write_stdin_async` (event loop)
- `_execute_async` reads responses and resolves Futures (event loop)
- Sync tool functions run in a thread pool, but file sync happens before/after in the event loop
- Deno's `responseReader` is single-threaded JavaScript

No concurrent stdin/stdout access. No deadlocks.

## Limitations

- The file must exist in the sandbox MEMFS before calling the tool. If it doesn't exist, the sync will fail with an error.
- Large files are transferred in full (no incremental sync). This is fine for typical use cases (spreadsheets, documents) but may be slow for very large files.
- The temp directory is created per-tool-call. If the tool is called many times, each call gets a fresh temp dir (cleaned up after).
