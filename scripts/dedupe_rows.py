"""Remove duplicate rows from a workbook, keeping the first occurrence."""
import argparse
import sys

import pandas as pd
from _common import write_excel, existing_file, fail, missing_columns, output_problem


def dedupe(df, keys=None):
    return df.drop_duplicates(subset=keys, keep="first")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0])
    ap.add_argument("input", type=existing_file, help="input .xlsx file")
    ap.add_argument("-o", "--output", required=True, help="output .xlsx file")
    ap.add_argument("--keys", nargs="+", help="columns that define a duplicate (default: all columns)")
    args = ap.parse_args(argv)
    problem = output_problem(args.output, [args.input])
    if problem:
        return fail(problem)
    df = pd.read_excel(args.input)
    missing = missing_columns(df, args.keys or [])
    if missing:
        return fail(f"unknown column(s): {', '.join(missing)}")
    out = dedupe(df, args.keys)
    write_excel(out, args.output, index=False)
    print(f"{len(df)} rows in, {len(df) - len(out)} duplicates removed, {len(out)} rows out -> {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
