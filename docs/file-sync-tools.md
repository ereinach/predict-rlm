# File-Sync Tools

Host-side tools that operate on sandbox files.

## Problem

The RLM runs Python code in a sandboxed WASM environment (Pyodide/Deno) with its own in-memory filesystem (MEMFS). Host-side tools registered via `Skill(tools={...})` run on the host machine and cannot access sandbox file paths like `/sandbox/output/file.xlsx`.

Previously, files only synced from sandbox to host at `SUBMIT()` time, making it impossible for tools to read or modify sandbox files during execution.

## Solution: `SyncedFile` type annotation

The `SyncedFile` type marks tool parameters as sandbox file paths. Use it with `typing.Annotated` on function parameters — the framework automatically handles the sync:

1. **Before the tool call**: syncs the file from sandbox MEMFS to the host
2. **Replaces the path**: the tool receives the host path instead of the sandbox path
3. **After the tool returns** (if `writeback=True`): mounts the (possibly modified) file back into the sandbox MEMFS
4. **Cleanup**: removes temp directories (but not user-specified `host_dir`)

```python
from typing import Annotated
from pathlib import Path
from predict_rlm import Skill, SyncedFile

def recalculate(
    file_path: Annotated[Path, SyncedFile()],
) -> str:
    """Run LibreOffice on the file to evaluate formulas."""
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", str(file_path)])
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
@dataclass(frozen=True)
class SyncedFile:
    writeback: bool = True          # False → read-only, skip mount-after
    host_dir: str | None = None     # None → temp dir, cleaned up after call
```

- **`writeback`**: If `True` (default), the framework mounts the file back into the sandbox after the tool returns. Set to `False` for read-only tools that don't modify the file.
- **`host_dir`**: Host directory for the synced file. If `None`, a temporary directory is created and cleaned up after the call. If specified, the directory is used as-is and not cleaned up.
- Works with both sync and async tool functions
- Works with both positional and keyword arguments
- Multiple parameters can be annotated independently
- Non-string or `None` values for annotated params are silently skipped

### Examples

```python
# Read-write (default): file synced before, mounted back after
def recalculate(
    workbook: Annotated[Path, SyncedFile()],
) -> str: ...

# Read-only: file synced before, NOT mounted back after
def extract_metadata(
    document: Annotated[Path, SyncedFile(writeback=False)],
) -> str: ...

# Custom host directory (not cleaned up):
def process(
    workbook: Annotated[Path, SyncedFile(host_dir="/tmp/workbooks")],
) -> str: ...

# Multiple synced parameters:
def compare(
    file_a: Annotated[Path, SyncedFile(writeback=False)],
    file_b: Annotated[Path, SyncedFile(writeback=False)],
) -> str: ...
```

## Architecture

### Data flow

```
Sandbox (MEMFS)                Host                     Deno Runner
     |                           |                          |
     |-- tool_call(path) ------->|                          |
     |                           |-- sync_file req -------->|
     |                           |   (read MEMFS, write     |
     |                           |    to host dir)          |
     |                           |<-- sync_file resp -------|
     |                           |                          |
     |                           |  [tool runs on host      |
     |                           |   file]                  |
     |                           |                          |
     |                           |-- mount_file req ------->|  (only if writeback=True)
     |                           |   (read host file,       |
     |                           |    write to MEMFS)       |
     |                           |<-- mount_file resp ------|
     |                           |                          |
     |<-- tool response ---------|                          |
     |                           |                          |
     |  [sandbox reads the       |                          |
     |   modified file from      |                          |
     |   MEMFS normally]         |                          |
```

### Components

1. **`files.py`**: `SyncedFile` frozen dataclass and `get_synced_file_params()` introspection helper that extracts `SyncedFile` markers from `Annotated` type hints.

2. **`sandbox/runner.js`** (`responseReader`): Handles `sync_file` and `mount_file` JSON-RPC requests during tool execution.

3. **`interpreter.py`** (`JspiInterpreter`):
   - `_pending_file_ops`: dict mapping request IDs to `asyncio.Future` objects
   - `_sync_file_during_tool()`: sends sync_file request, awaits response via Future
   - `_mount_file_during_tool()`: sends mount_file request, awaits response via Future
   - `_execute_async()`: routes file-op responses to pending Futures
   - `_execute_tool_async()`: detects `SyncedFile` annotations, handles sync before/after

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
- When `host_dir` is `None`, a temp directory is created per-tool-call and cleaned up after. When `host_dir` is specified, the directory persists across calls.
