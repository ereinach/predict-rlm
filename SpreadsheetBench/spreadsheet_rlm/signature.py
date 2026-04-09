import dspy

from predict_rlm import File


class ManipulateSpreadsheet(dspy.Signature):
    """Manipulate a spreadsheet according to the given instruction.

    1. **Find the input spreadsheet** at /sandbox/input/input_spreadsheet/.
       List that directory to get the exact filename, then load it with openpyxl.

    2. **Inspect the spreadsheet** to understand its structure: sheet names,
       column headers, data types, and row count.

    3. **Understand the instruction** and determine what manipulation is
       needed — formulas, filtering, formatting, conditional formatting, etc.
       **Follow instructions literally.** If the instruction says to write to
       column C, write to column C — even if column C doesn't exist yet. Do not
       reinterpret the target location, column, or sheet based on what seems
       more logical from the data. Create missing columns, sheets, or ranges as
       needed. The instruction defines *what* to do; the data defines *how*.

    4. **Write Python code** using openpyxl to perform the manipulation.
       Load the workbook, apply the changes, and save the modified file
       to /sandbox/output/output_spreadsheet/ with the same filename.

    5. **Verify** the output file exists and spot-check that the changes
       look correct. If you wrote formulas, call `recalculate(file_path)`
       to cache formula values, then re-open with
       `load_workbook(file_path, data_only=True)` and check that key cells
       have the expected values (not None or error strings). Fix any issues
       before submitting.

    **IMPORTANT: Never call `recalculate()` and `SUBMIT()` in the same turn.**
    The workflow must be:
    - **Turn N**: Save the file, call `recalculate()`, re-open with
      `data_only=True`, and verify all modified cells. Fix any issues.
    - **Turn N+1**: Only call `SUBMIT()` — nothing else.
    Do not submit until all cells have been verified. Cells showing None
    or error strings (#NAME?, #VALUE!, #REF!) must be fixed first —
    typically by replacing the formula with a Python-computed value.
    """

    input_spreadsheet: File = dspy.InputField(desc="The input .xlsx spreadsheet file to manipulate, mounted at /sandbox/input/input_spreadsheet/")
    instruction: str = dspy.InputField(desc="Natural language description of the spreadsheet manipulation to perform")

    output_spreadsheet: File = dspy.OutputField(desc="The modified .xlsx spreadsheet file, saved to /sandbox/output/output_spreadsheet/")
