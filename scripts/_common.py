"""Small helpers shared by the scripts."""
import argparse
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

# An .xlsx is a zip file. Refuse inputs that would expand far beyond what these scripts are meant for
# (zip bombs). Both limits are generous for ordinary spreadsheets.
MAX_FILE_BYTES = 100 * 1024 * 1024  # compressed size on disk
MAX_UNPACKED_BYTES = 500 * 1024 * 1024  # total size of the files inside the zip
MAX_ENTRIES = 5000


def archive_problem(path):
    """Return a message if the workbook zip looks unsafe to open, else None. Reads only the zip index."""
    if Path(path).stat().st_size > MAX_FILE_BYTES:
        return f"file is larger than {MAX_FILE_BYTES // 2**20} MB"
    try:
        with zipfile.ZipFile(path) as z:
            entries = z.infolist()
    except zipfile.BadZipFile:
        return "not a valid .xlsx (zip) file"
    if len(entries) > MAX_ENTRIES:
        return f"too many entries in the archive ({len(entries)})"
    if sum(e.file_size for e in entries) > MAX_UNPACKED_BYTES:
        return f"archive would expand to more than {MAX_UNPACKED_BYTES // 2**20} MB"
    return None


def existing_file(path):
    """argparse type: fail with a clear message (exit 2) if the file is missing or not a readable workbook."""
    if not Path(path).is_file():
        raise argparse.ArgumentTypeError(f"file not found: {path}")
    problem = archive_problem(path)
    if problem:
        raise argparse.ArgumentTypeError(f"cannot read {path} as an Excel workbook: {problem}")
    try:
        load_workbook(path, read_only=True).close()
    except Exception as e:
        raise argparse.ArgumentTypeError(f"cannot read {path} as an Excel workbook: {e}")
    return path


def output_problem(output, inputs):
    """Return an error message if -o cannot be used, else None.

    Refuses an output that is one of the inputs (it would overwrite the source) and an output
    whose folder does not exist (pandas and openpyxl would fail with a traceback).
    """
    out = Path(output).resolve()
    if out in {Path(p).resolve() for p in inputs}:
        return "output path is the same as an input file; pick a different -o"
    if not out.parent.is_dir():
        return f"output folder does not exist: {out.parent}"
    return None


def fail(message):
    """Print `error: <message>` to stderr and return exit code 2 (bad usage or input)."""
    print(f"error: {message}", file=sys.stderr)
    return 2


def missing_columns(df, names):
    """The names (in the order given) that are not columns of df."""
    return [n for n in names if n not in df.columns]


def write_excel(df, path, **kwargs):
    """Write df to path like DataFrame.to_excel, but store text that starts with "=" as text.

    openpyxl turns such strings into formulas, so a hostile input cell like =HYPERLINK(...) would
    become a live formula in the output (spreadsheet formula injection). Here every string cell
    keeps the exact text and Excel shows it instead of running it.
    """
    df.to_excel(path, **kwargs)
    wb = load_workbook(path)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
    wb.save(path)
