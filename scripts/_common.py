"""Small helpers shared by the scripts."""
import argparse
from pathlib import Path

from openpyxl import load_workbook


def existing_file(path):
    """argparse type: fail with a clear message (exit 2) if the file is missing or not a readable workbook."""
    if not Path(path).is_file():
        raise argparse.ArgumentTypeError(f"file not found: {path}")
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
