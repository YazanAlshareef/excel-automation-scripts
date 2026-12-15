"""Build a pivot summary (group + aggregate) and save it as a workbook."""
import argparse
import sys

import pandas as pd
from _common import write_excel, existing_file, fail, missing_columns, output_problem


def pivot(df, index, values, columns=None, agg="sum"):
    return pd.pivot_table(df, index=index, columns=columns, values=values, aggfunc=agg, margins=True)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0])
    ap.add_argument("input", type=existing_file, help="input .xlsx file")
    ap.add_argument("-o", "--output", required=True, help="output .xlsx file")
    ap.add_argument("--index", required=True, help="column for the rows")
    ap.add_argument("--values", required=True, help="numeric column to aggregate")
    ap.add_argument("--columns", help="optional column to spread across the top")
    ap.add_argument("--agg", default="sum", choices=["sum", "mean", "count", "min", "max"])
    args = ap.parse_args(argv)
    problem = output_problem(args.output, [args.input])
    if problem:
        return fail(problem)
    df = pd.read_excel(args.input)
    missing = missing_columns(df, [c for c in (args.index, args.values, args.columns) if c])
    if missing:
        return fail(f"unknown column(s): {', '.join(missing)}")
    try:
        table = pivot(df, args.index, args.values, args.columns, args.agg).round(2)
    except (TypeError, ValueError, pd.errors.DataError) as e:
        return fail(f"cannot apply '{args.agg}' to column '{args.values}' (is it numeric?): {e}")
    write_excel(table, args.output)
    print(table.to_string())
    print(f"wrote {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
