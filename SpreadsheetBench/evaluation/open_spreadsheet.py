"""
Open and recalculate spreadsheet files so that formula values are cached,
enabling openpyxl to read computed values with data_only=True.

Cross-platform: uses LibreOffice (macOS/Linux) or win32com+Excel (Windows).

Usage:
    python open_spreadsheet.py --dir_path /path/to/spreadsheets

    # To force a specific backend:
    python open_spreadsheet.py --dir_path /path/to/spreadsheets --backend libreoffice
    python open_spreadsheet.py --dir_path /path/to/spreadsheets --backend win32com

    # To specify a custom LibreOffice path:
    python open_spreadsheet.py --dir_path /path/to/spreadsheets --soffice /path/to/soffice

Requirements (one of):
    - LibreOffice 7.5+ (macOS: brew install --cask libreoffice, Linux: apt install libreoffice-calc)
    - Windows with Microsoft Excel and pywin32 installed (pip install pywin32)
"""

import os
import sys
import shutil
import argparse
import subprocess
import tempfile
import platform
from concurrent.futures import ProcessPoolExecutor
from tqdm import tqdm


# ---- LibreOffice backend (macOS / Linux / Windows) ----

def find_libreoffice():
    """Locate the LibreOffice binary."""
    candidates = [
        "libreoffice",
        "soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",  # macOS
    ]
    for candidate in candidates:
        path = shutil.which(candidate)
        if path:
            return path
        if os.path.isfile(candidate):
            return candidate
    return None


def _run_libreoffice_convert(filename, soffice_path, user_profile=None):
    """Run a single LibreOffice --convert-to invocation. Returns the path to the
    converted file on success, or None on failure."""
    original_dir = os.path.dirname(filename)
    basename = os.path.basename(filename)
    name, ext = os.path.splitext(basename)

    with tempfile.TemporaryDirectory() as tmpdir:
        cmd = [
            soffice_path,
            "--headless",
            "--calc",
            "--convert-to", "xlsx:Calc MS Excel 2007 XML",
            "--outdir", tmpdir,
        ]
        if user_profile:
            cmd.append(f"-env:UserInstallation=file://{user_profile}")
        cmd.append(filename)

        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=120,
        )

        if result.returncode != 0:
            print(f"LibreOffice error for {basename}: {result.stderr.strip()}")
            return None

        # LibreOffice may rename the output file; find whatever it produced
        converted = os.path.join(tmpdir, name + ".xlsx")
        if not os.path.isfile(converted):
            produced = [f for f in os.listdir(tmpdir) if f.endswith(".xlsx")]
            if len(produced) == 1:
                converted = os.path.join(tmpdir, produced[0])
            elif not produced:
                return None  # empty tmpdir — caller will retry
            else:
                print(f"Ambiguous output for {basename}: {produced}")
                return None

        dest = os.path.join(original_dir, name + ".xlsx")
        shutil.move(converted, dest)

        # If the original was .xls (not .xlsx), remove the old file
        if ext.lower() == ".xls":
            os.remove(filename)

        return dest


MAX_RETRIES = 3


def just_open_libreoffice(filename, soffice_path):
    """
    Open an xlsx/xls file in LibreOffice Calc headlessly, which triggers
    formula recalculation, then save it back as xlsx so that openpyxl
    can read the cached computed values with data_only=True.

    Retries up to MAX_RETRIES times with a fresh user profile on empty-output
    failures (LibreOffice parallel instance collisions).
    """
    filename = os.path.abspath(filename)
    if not os.path.isfile(filename):
        print(f"File not found: {filename}")
        return False

    basename = os.path.basename(filename)

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            profile = tempfile.mkdtemp(prefix="soffice_profile_")
            try:
                result = _run_libreoffice_convert(filename, soffice_path, profile)
            finally:
                shutil.rmtree(profile, ignore_errors=True)
            if result is not None:
                return True
            if attempt < MAX_RETRIES:
                print(f"Retrying {basename} (attempt {attempt + 1}/{MAX_RETRIES})")
        except subprocess.TimeoutExpired:
            print(f"Timeout processing: {basename} (attempt {attempt}/{MAX_RETRIES})")
        except Exception as e:
            print(f"Error processing {basename}: {e}")
            return False

    print(f"Converted file not found for {basename} after {MAX_RETRIES} attempts")
    return False


def _worker_process_file(args):
    """Top-level function for ProcessPoolExecutor (must be picklable)."""
    filename, soffice_path = args
    ok = just_open_libreoffice(filename, soffice_path)
    return filename, ok


# ---- win32com backend (Windows only) ----

def just_open_win32com(filename):
    """Open and save a spreadsheet using Excel COM automation (Windows only)."""
    from win32com.client import Dispatch

    filename = os.path.abspath(filename)
    xlApp = Dispatch("Excel.Application")
    xlApp.Visible = False
    xlApp.DisplayAlerts = False
    xlApp.ScreenUpdating = False
    try:
        xlBook = xlApp.Workbooks.Open(Filename=filename, UpdateLinks=False, ReadOnly=False)
        xlBook.Save()
        xlBook.Close(SaveChanges=True)
        return True
    except Exception as e:
        print(f"An error occurred: {e}")
        return False
    finally:
        xlApp.Quit()


# ---- Shared logic ----

def open_all_spreadsheet_in_dir(dir_path, backend, soffice_path=None, recursive=False,
                                workers=1):
    if not os.path.isdir(dir_path):
        print(f"Not a valid dir path: {dir_path}")
        return

    supported_extensions = {'.xlsx', '.xls'}

    if recursive:
        files = sorted(
            os.path.join(root, f)
            for root, _, filenames in os.walk(dir_path)
            for f in filenames
            if os.path.splitext(f)[1].lower() in supported_extensions
        )
    else:
        files = sorted(
            os.path.join(dir_path, f)
            for f in os.listdir(dir_path)
            if os.path.splitext(f)[1].lower() in supported_extensions
        )

    if not files:
        print(f"No spreadsheet files found in {dir_path}")
        return

    failed = []
    pbar = tqdm(total=len(files), desc="Recalculating", unit="file")

    if backend == "libreoffice" and workers > 1:
        tasks = [(f, soffice_path) for f in files]
        with ProcessPoolExecutor(max_workers=workers) as pool:
            for filename, ok in pool.map(_worker_process_file, tasks):
                if not ok:
                    failed.append(filename)
                    tqdm.write(f"FAIL: {filename}")
                pbar.update(1)
    else:
        for full_path in files:
            if backend == "libreoffice":
                ok = just_open_libreoffice(full_path, soffice_path)
            else:
                ok = just_open_win32com(full_path)
            if not ok:
                failed.append(full_path)
                tqdm.write(f"FAIL: {full_path}")
            pbar.update(1)

    pbar.close()
    success = len(files) - len(failed)
    print(f"\nDone. {success} succeeded, {len(failed)} failed out of {len(files)} files.")
    if failed:
        print("Failed files:")
        for f in failed:
            print(f"  {f}")


def detect_backend():
    """Auto-detect the best available backend."""
    if platform.system() == "Windows":
        try:
            from win32com.client import Dispatch
            return "win32com"
        except ImportError:
            pass
    soffice = find_libreoffice()
    if soffice:
        return "libreoffice"
    if platform.system() == "Windows":
        return "win32com"  # will fail with import error, but gives a clear message
    return None


if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        description="Open and recalculate spreadsheets to cache formula values."
    )
    parser.add_argument('--dir_path', type=str, required=True,
                        help='Directory containing spreadsheet files')
    parser.add_argument('--backend', type=str, choices=['libreoffice', 'win32com'],
                        default=None,
                        help='Recalculation backend (auto-detected if omitted)')
    parser.add_argument('--soffice', type=str, default=None,
                        help='Path to LibreOffice binary (auto-detected if omitted)')
    parser.add_argument('--recursive', action='store_true',
                        help='Recursively process spreadsheets in subdirectories')
    parser.add_argument('--workers', type=int, default=1,
                        help='Number of parallel workers (default: 1). '
                             'Each gets its own LibreOffice user profile.')
    opt = parser.parse_args()

    backend = opt.backend or detect_backend()
    if backend is None:
        print(
            "ERROR: No recalculation backend found.\n"
            "  Install LibreOffice (macOS: brew install --cask libreoffice, "
            "Linux: apt install libreoffice-calc)\n"
            "  Or on Windows, install pywin32: pip install pywin32"
        )
        sys.exit(1)

    soffice_path = None
    if backend == "libreoffice":
        soffice_path = opt.soffice or find_libreoffice()
        if not soffice_path:
            print(
                "ERROR: LibreOffice not found. Install it or pass --soffice /path/to/soffice\n"
                "  macOS:  brew install --cask libreoffice\n"
                "  Linux:  sudo apt install libreoffice-calc"
            )
            sys.exit(1)
        print(f"Using LibreOffice: {soffice_path}")

    open_all_spreadsheet_in_dir(opt.dir_path, backend, soffice_path,
                                recursive=opt.recursive, workers=opt.workers)
