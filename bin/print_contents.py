#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    Prints out the content for given rows and columns

Usage:
    $ print_contents [options] 

Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           print_contents
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0

Supports:
  --row N                     → row number (1-based)
  --col N                     → column number (1-based)
  --name "NameA,NameB,..."    → one or more column names (ordered, case-insensitive)
  --schema                    → changes output format to <file> : <row> : <col> : <contents>

In non-schema mode, CSV output is quoted safely for commas.
"""

import sys
import re
import argparse
import csv
from pathlib import Path
import pandas as pd
sys.dont_write_bytecode = True


def clean(s: str) -> str:
    """Trim and normalize whitespace."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    text = str(s)
    text = text.replace("&", " and ")
    text = re.sub(r"\s+", " ", text.strip())
    return text


def read_data(path: Path):
    """Load CSV or XLSX into a DataFrame with headers."""
    ext = path.suffix.lower()
    if ext == ".csv":
        df = pd.read_csv(path, header=0, dtype=str)
    elif ext in [".xlsx", ".xls"]:
        df = pd.read_excel(path, header=0, dtype=str)
    else:
        print(f"Unsupported file type: {ext}", file=sys.stderr)
        sys.exit(2)
    return df.fillna("")


def match_columns(df: pd.DataFrame, names: list[str]) -> list[int]:
    """Find all matching column indices (1-based), in provided order."""
    headers = [clean(h).lower() for h in df.columns]
    indices = []
    for name in names:
        cleaned = clean(name).lower()
        if cleaned in headers:
            idx = headers.index(cleaned) + 1
            indices.append(idx)
        else:
            print(f"Warning: column '{name}' not found.", file=sys.stderr)
    return indices


def print_schema_row(file: str, row_idx: int, row_vals: list):
    """print out the specific schema row contents """
    for ci, val in enumerate(row_vals, start=1):
        print(f"{file} : {row_idx:04d} : {ci:03d} : {val}")


def print_schema_col(file: str, col_idx: int, col_vals: list):
    """print out the specific schema column contents """
    for ri, val in enumerate(col_vals, start=1):
        print(f"{file} : {ri:04d} : {col_idx:03d} : {val}")


def csv_safe_print(rows: list[list[str]]):
    """Write quoted CSV-safe output to stdout."""
    writer = csv.writer(sys.stdout, quoting=csv.QUOTE_MINIMAL)
    writer.writerows(rows)


def main():
    """ main driver logic """
    parser = argparse.ArgumentParser(
        description="Print CSV/XLSX contents by row, column, or column name(s)."
    )
    parser.add_argument("file", help="Input CSV/XLSX file")
    parser.add_argument("--row", type=int, \
      help="Row number (1-based)")
    parser.add_argument("--col", type=int, \
      help="Column number (1-based)")
    parser.add_argument("--name", type=str, \
      help="Comma-separated list of column names (ordered)")
    parser.add_argument("--schema", action="store_true", \
      help="Use schema output format (<file> : <row> : <col> : <contents>)")

    args = parser.parse_args()
    path = Path(args.file).expanduser()
    basename = path.stem  # File name without extension

    df = read_data(path)

    # Clean headers + contents
    df.columns = [clean(c) for c in df.columns]
    if hasattr(df, "map"):
        df = df.map(clean)
    else:
        df = df.applymap(clean)

    nrows, ncols = df.shape

    # Resolve columns by name list
    selected_cols = []
    if args.name:
        col_names = [x.strip() for x in args.name.split(",") if x.strip()]
        selected_cols = match_columns(df, col_names)
        if not selected_cols:
            print("No matching columns found.", file=sys.stderr)
            sys.exit(1)
        args.col = None  # ignore numeric col if name list provided

    # When --name used and no --schema, print row-based CSV style
    if args.name and not args.schema:
        out_rows = []
        if args.row:
            # Only one row requested
            r = args.row - 1
            if r >= nrows:
                print("Row out of range", file=sys.stderr)
                sys.exit(1)
            row_vals = [df.iat[r, c - 1] for c in selected_cols]
            out_rows.append([basename] + row_vals)
        else:
            # All rows
            for ri in range(nrows):
                row_vals = [df.iat[ri, c - 1] for c in selected_cols]
                out_rows.append([basename] + row_vals)
        csv_safe_print(out_rows)
        return

    # If both row and col(s) specified
    if args.row and (args.col or selected_cols):
        r = args.row - 1
        if r >= nrows:
            print("Row out of range", file=sys.stderr)
            sys.exit(1)
        cols = selected_cols if selected_cols else [args.col]
        for c in cols:
            if c > ncols:
                print(f"Column {c} out of range", file=sys.stderr)
                continue
            val = df.iat[r, c - 1]
            if args.schema:
                print(f"{basename} : {args.row:04d} : {c:03d} : {val}")
            else:
                print(f"{basename} : {val}")
        return

    # Row only
    if args.row and not (args.col or selected_cols):
        r = args.row - 1
        vals = [str(x) for x in df.iloc[r].tolist()]
        if args.schema:
            print_schema_row(basename, args.row, vals)
        else:
            csv_safe_print([[basename] + vals])
        return

    # Column(s)
    if args.col or selected_cols:
        cols = selected_cols if selected_cols else [args.col]
        for c in cols:
            if c > ncols:
                print(f"Column {c} out of range", file=sys.stderr)
                continue
            vals = [str(x) for x in df.iloc[:, c - 1].tolist()]
            if args.schema:
                print_schema_col(basename, c, vals)
            else:
                out_rows = [[basename, str(i), str(c), val] \
                  for i, val in enumerate(vals, start=1)]
                csv_safe_print(out_rows)
        return

    # Entire dataset
    for ri, row in df.iterrows():
        vals = [str(x) for x in row.tolist()]
        if args.schema:
            print_schema_row(basename, ri + 1, vals)
        else:
            csv_safe_print([[basename] + vals])


if __name__ == "__main__":
    main()
