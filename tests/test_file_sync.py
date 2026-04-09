"""Tests for the @file_sync decorator and host-side file sync during tool calls.

Unit tests verify the decorator mechanics. Integration tests verify the full
flow: sandbox code calls a @file_sync tool → framework syncs the file from
sandbox MEMFS to a host temp dir → tool runs on host → framework mounts the
modified file back into the sandbox.
"""

import os

import pytest

from predict_rlm.interpreter import JspiInterpreter
from predict_rlm.rlm_skills import file_sync

# ─── Unit tests ───────────────────────────────────────────────────────────────


class TestFileSyncDecorator:
    """Unit tests for the @file_sync decorator."""

    def test_decorator_sets_attribute(self):
        @file_sync("file_path")
        def my_tool(file_path: str) -> str:
            return "ok"

        assert hasattr(my_tool, "_file_sync_args")
        assert my_tool._file_sync_args == ("file_path",)

    def test_decorator_multiple_params(self):
        @file_sync("input_path", "output_path")
        def my_tool(input_path: str, output_path: str) -> str:
            return "ok"

        assert my_tool._file_sync_args == ("input_path", "output_path")

    def test_decorator_preserves_function(self):
        @file_sync("path")
        def my_tool(path: str) -> str:
            """My docstring."""
            return f"processed {path}"

        assert my_tool("/tmp/test.txt") == "processed /tmp/test.txt"
        assert my_tool.__doc__ == "My docstring."
        assert my_tool.__name__ == "my_tool"

    def test_no_decorator_means_no_attribute(self):
        def plain_tool(x: str) -> str:
            return x

        assert not hasattr(plain_tool, "_file_sync_args")

    def test_decorator_empty_params(self):
        @file_sync()
        def my_tool(x: str) -> str:
            return x

        assert my_tool._file_sync_args == ()


# ─── Integration tests ───────────────────────────────────────────────────────


@pytest.mark.integration
class TestFileSyncIntegration:
    """Integration tests for @file_sync tools running through the interpreter.

    These tests verify the full flow: sandbox writes a file, calls a
    @file_sync tool, the framework syncs the file to the host, the tool
    modifies it, and the modified file is mounted back into the sandbox.
    """

    def test_tool_receives_host_path_and_file_is_synced_back(self):
        """A @file_sync tool gets a real host path with the sandbox file's content,
        and the modified file is mounted back into the sandbox."""
        received_paths = []

        @file_sync("file_path")
        def modify_file(file_path: str) -> str:
            received_paths.append(file_path)
            # Verify the file was synced from sandbox to host
            with open(file_path, "r") as f:
                content = f.read()
            assert content == "hello from sandbox"
            # Modify it
            with open(file_path, "w") as f:
                f.write("modified by host tool")
            return "ok"

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"modify_file": modify_file}
        )
        try:
            output = interpreter.execute("""
# Write a file in the sandbox
with open("/tmp/test_file.txt", "w") as f:
    f.write("hello from sandbox")

# Call the file_sync tool
result = await modify_file(file_path="/tmp/test_file.txt")
print(f"tool returned: {result}")

# Read the file back — should have the modified content
with open("/tmp/test_file.txt", "r") as f:
    content = f.read()
print(f"content after tool: {content}")
""")
            assert "tool returned: ok" in str(output)
            assert "content after tool: modified by host tool" in str(output)
            # Verify the tool received a real host path, not the sandbox path
            assert len(received_paths) == 1
            assert received_paths[0] != "/tmp/test_file.txt"
            assert os.path.basename(received_paths[0]) == "test_file.txt"
        finally:
            interpreter.shutdown()

    def test_tool_with_positional_arg(self):
        """@file_sync works when the sandbox passes the path as a positional arg."""
        @file_sync("file_path")
        def read_file(file_path: str) -> str:
            with open(file_path, "r") as f:
                return f.read().strip()

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"read_file": read_file}
        )
        try:
            output = interpreter.execute("""
with open("/tmp/pos_test.txt", "w") as f:
    f.write("positional arg test")

result = await read_file("/tmp/pos_test.txt")
print(f"got: {result}")
""")
            assert "got: positional arg test" in str(output)
        finally:
            interpreter.shutdown()

    def test_binary_file_roundtrip(self):
        """@file_sync handles binary files correctly."""
        @file_sync("file_path")
        def flip_bytes(file_path: str) -> str:
            with open(file_path, "rb") as f:
                data = f.read()
            with open(file_path, "wb") as f:
                f.write(bytes(b ^ 0xFF for b in data))
            return "ok"

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"flip_bytes": flip_bytes}
        )
        try:
            output = interpreter.execute("""
# Write binary data
data = bytes([0, 1, 2, 3, 255])
with open("/tmp/binary_test.bin", "wb") as f:
    f.write(data)

result = await flip_bytes(file_path="/tmp/binary_test.bin")

# Read back and verify bytes were flipped
with open("/tmp/binary_test.bin", "rb") as f:
    result_data = f.read()

expected = bytes([255, 254, 253, 252, 0])
assert result_data == expected, f"Expected {list(expected)}, got {list(result_data)}"
print("binary roundtrip ok")
""")
            assert "binary roundtrip ok" in str(output)
        finally:
            interpreter.shutdown()

    def test_tool_without_file_sync_unchanged(self):
        """Tools without @file_sync are unaffected."""
        @file_sync("file_path")
        def synced_tool(file_path: str) -> str:
            return "synced"

        def plain_tool(msg: str) -> str:
            return f"echo: {msg}"

        interpreter = JspiInterpreter(
            preinstall_packages=False,
            tools={"synced_tool": synced_tool, "plain_tool": plain_tool},
        )
        try:
            output = interpreter.execute("""
result = await plain_tool(msg="hello")
print(result)
""")
            assert "echo: hello" in str(output)
        finally:
            interpreter.shutdown()

    def test_file_sync_with_nonexistent_file(self):
        """Tool call with a nonexistent sandbox file produces an error."""
        @file_sync("file_path")
        def read_it(file_path: str) -> str:
            with open(file_path) as f:
                return f.read()

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"read_it": read_it}
        )
        try:
            output = interpreter.execute("""
try:
    result = await read_it(file_path="/tmp/nonexistent_file.txt")
    print(f"unexpected: {result}")
except Exception as e:
    print(f"error: {e}")
""")
            assert "error:" in str(output)
        finally:
            interpreter.shutdown()

    def test_tool_can_grow_file(self):
        """@file_sync handles a tool that makes the file larger."""
        @file_sync("file_path")
        def append_data(file_path: str) -> str:
            with open(file_path, "a") as f:
                f.write("\nextra line from host")
            return "ok"

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"append_data": append_data}
        )
        try:
            output = interpreter.execute("""
with open("/tmp/grow_test.txt", "w") as f:
    f.write("original line")

await append_data(file_path="/tmp/grow_test.txt")

with open("/tmp/grow_test.txt", "r") as f:
    lines = f.readlines()
print(f"line count: {len(lines)}")
print(f"last line: {lines[-1].strip()}")
""")
            assert "line count: 2" in str(output)
            assert "last line: extra line from host" in str(output)
        finally:
            interpreter.shutdown()

    def test_multiple_file_sync_calls(self):
        """Multiple @file_sync tool calls in the same execution work correctly."""
        call_count = [0]

        @file_sync("file_path")
        def increment_file(file_path: str) -> str:
            call_count[0] += 1
            with open(file_path, "r") as f:
                val = int(f.read().strip())
            with open(file_path, "w") as f:
                f.write(str(val + 1))
            return str(val + 1)

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"increment_file": increment_file}
        )
        try:
            output = interpreter.execute("""
with open("/tmp/counter.txt", "w") as f:
    f.write("0")

r1 = await increment_file(file_path="/tmp/counter.txt")
r2 = await increment_file(file_path="/tmp/counter.txt")
r3 = await increment_file(file_path="/tmp/counter.txt")

with open("/tmp/counter.txt", "r") as f:
    final = f.read().strip()
print(f"results: {r1}, {r2}, {r3}")
print(f"final: {final}")
""")
            assert "results: 1, 2, 3" in str(output)
            assert "final: 3" in str(output)
            assert call_count[0] == 3
        finally:
            interpreter.shutdown()

    def test_file_sync_tool_error_still_works(self):
        """If a @file_sync tool raises an error, subsequent calls still work."""
        @file_sync("file_path")
        def maybe_fail(file_path: str, should_fail: bool = False) -> str:
            if should_fail:
                raise ValueError("intentional failure")
            with open(file_path, "r") as f:
                return f.read().strip()

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"maybe_fail": maybe_fail}
        )
        try:
            output = interpreter.execute("""
with open("/tmp/err_test.txt", "w") as f:
    f.write("test data")

# First call fails
try:
    await maybe_fail(file_path="/tmp/err_test.txt", should_fail=True)
except Exception as e:
    print(f"caught: {e}")

# Second call succeeds
result = await maybe_fail(file_path="/tmp/err_test.txt", should_fail=False)
print(f"after error: {result}")
""")
            assert "caught:" in str(output)
            assert "after error: test data" in str(output)
        finally:
            interpreter.shutdown()

    def test_mixed_sync_and_file_sync_tools(self):
        """@file_sync and plain tools work together in the same interpreter."""
        @file_sync("file_path")
        def transform_file(file_path: str) -> str:
            with open(file_path, "r") as f:
                content = f.read()
            with open(file_path, "w") as f:
                f.write(content.upper())
            return "ok"

        def compute(x: int, y: int) -> int:
            return x + y

        interpreter = JspiInterpreter(
            preinstall_packages=False,
            tools={"transform_file": transform_file, "compute": compute},
        )
        try:
            output = interpreter.execute("""
# Use plain tool
total = await compute(x=10, y=20)
print(f"total: {total}")

# Use file_sync tool
with open("/tmp/mixed_test.txt", "w") as f:
    f.write("hello world")

await transform_file(file_path="/tmp/mixed_test.txt")

with open("/tmp/mixed_test.txt", "r") as f:
    result = f.read()
print(f"transformed: {result}")
""")
            assert "total: 30" in str(output)
            assert "transformed: HELLO WORLD" in str(output)
        finally:
            interpreter.shutdown()

    def test_file_sync_with_nested_directory(self):
        """@file_sync handles files in nested sandbox directories."""
        @file_sync("file_path")
        def stamp_file(file_path: str) -> str:
            with open(file_path, "a") as f:
                f.write(" [stamped]")
            return "ok"

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"stamp_file": stamp_file}
        )
        try:
            output = interpreter.execute("""
import os
os.makedirs("/tmp/deep/nested/dir", exist_ok=True)

with open("/tmp/deep/nested/dir/data.txt", "w") as f:
    f.write("deep file")

await stamp_file(file_path="/tmp/deep/nested/dir/data.txt")

with open("/tmp/deep/nested/dir/data.txt", "r") as f:
    result = f.read()
print(f"result: {result}")
""")
            assert "result: deep file [stamped]" in str(output)
        finally:
            interpreter.shutdown()

    def test_async_file_sync_tool(self):
        """@file_sync works with async tool functions too."""
        import asyncio

        @file_sync("file_path")
        async def async_transform(file_path: str) -> str:
            # Simulate async work
            await asyncio.sleep(0.01)
            with open(file_path, "r") as f:
                content = f.read()
            with open(file_path, "w") as f:
                f.write(content[::-1])  # Reverse the content
            return "ok"

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"async_transform": async_transform}
        )
        try:
            output = interpreter.execute("""
with open("/tmp/async_test.txt", "w") as f:
    f.write("abcdef")

await async_transform(file_path="/tmp/async_test.txt")

with open("/tmp/async_test.txt", "r") as f:
    result = f.read()
print(f"reversed: {result}")
""")
            assert "reversed: fedcba" in str(output)
        finally:
            interpreter.shutdown()

    def test_temp_dir_cleanup(self):
        """Temp directories created for file sync are cleaned up."""
        temp_dirs = []

        @file_sync("file_path")
        def capture_dir(file_path: str) -> str:
            temp_dirs.append(os.path.dirname(file_path))
            return "ok"

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"capture_dir": capture_dir}
        )
        try:
            interpreter.execute("""
with open("/tmp/cleanup_test.txt", "w") as f:
    f.write("data")
await capture_dir(file_path="/tmp/cleanup_test.txt")
""")
            assert len(temp_dirs) == 1
            # The temp dir should have been cleaned up
            assert not os.path.exists(temp_dirs[0])
        finally:
            interpreter.shutdown()

    def test_file_sync_preserves_tool_return_value(self):
        """The tool's return value is correctly passed back to the sandbox."""
        @file_sync("file_path")
        def analyze_file(file_path: str) -> dict:
            with open(file_path, "r") as f:
                content = f.read()
            return {"length": len(content), "lines": content.count("\n") + 1}

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"analyze_file": analyze_file}
        )
        try:
            output = interpreter.execute("""
with open("/tmp/analyze_test.txt", "w") as f:
    f.write("line1\\nline2\\nline3")

result = await analyze_file(file_path="/tmp/analyze_test.txt")
print(f"length: {result['length']}, lines: {result['lines']}")
""")
            assert "length: 17, lines: 3" in str(output)
        finally:
            interpreter.shutdown()

    def test_file_sync_non_string_param_skipped(self):
        """If a @file_sync param receives a non-string value, it's skipped."""
        @file_sync("file_path")
        def flexible_tool(file_path: str = None, data: str = "default") -> str:
            return f"path={file_path}, data={data}"

        interpreter = JspiInterpreter(
            preinstall_packages=False, tools={"flexible_tool": flexible_tool}
        )
        try:
            # Call without file_path — should not crash
            output = interpreter.execute("""
result = await flexible_tool(data="hello")
print(result)
""")
            assert "path=None, data=hello" in str(output)
        finally:
            interpreter.shutdown()
