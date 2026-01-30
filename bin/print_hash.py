#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    Provide a hash of the individual cell/file content

Usage:
    $ print_hash [options]


Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           print_hash
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0

Modes:
  (no row/col)        → hash entire dataset
  --row N             → hash one row (all columns)
  --col N             → hash one column (all rows)
  --row N --col M     → hash a single cell

Examples:
  print-hash.py file.csv
  print-hash.py file.csv --row 5
  print-hash.py file.csv --col 3
  print-hash.py file.csv --row 5 --col 3
"""

import sys
import re
### import csv
import hashlib
import argparse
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
    """Load all data from CSV/XLSX."""
    ext = path.suffix.lower()
    if ext == ".csv":
        df = pd.read_csv(path, header=None, dtype=str)
    elif ext in [".xlsx", ".xls"]:
        df = pd.read_excel(path, header=None, dtype=str)
    else:
        print(f"Unsupported file type: {ext}", file=sys.stderr)
        sys.exit(2)
    return df.fillna("")


def hash_string(s: str) -> str:
    """Create a hash of the passed in content."""
    return hashlib.sha1(s.encode("utf-8")).hexdigest()


def main():
    """main driver of the script."""
    parser = argparse.ArgumentParser(description="Compute SHA1 hash for all or select data.")
    parser.add_argument("file", help="Input CSV/XLSX file")
    parser.add_argument("--row", type=int, help="Row number (1-based)")
    parser.add_argument("--col", type=int, help="Column number (1-based)")

    args = parser.parse_args()
    path = Path(args.file).expanduser()

    df = read_data(path)

    # Use DataFrame.map() for pandas >= 2.2 (applymap deprecated)
    if hasattr(df, "map"):
        df = df.map(clean)
    else:
        df = df.applymap(clean)

    nrows, ncols = df.shape

    if args.row and args.col:
        # Specific cell
        r, c = args.row - 1, args.col - 1
        if r >= nrows or c >= ncols:
            print("Row/column out of range", file=sys.stderr)
            sys.exit(1)
        val = str(df.iat[r, c])
        digest = hash_string(val)
        scope = f"cell_({args.row},{args.col})"
        target = val
    elif args.row:
        # One row
        r = args.row - 1
        if r >= nrows:
            print("Row out of range", file=sys.stderr)
            sys.exit(1)
        vals = [str(x) for x in df.iloc[r].tolist()]
        target = " | ".join(vals)
        digest = hash_string(target)
        scope = f"row_{args.row}"
    elif args.col:
        # One column
        c = args.col - 1
        if c >= ncols:
            print("Column out of range", file=sys.stderr)
            sys.exit(1)
        vals = [str(x) for x in df.iloc[:, c].tolist()]
        target = " | ".join(vals)
        digest = hash_string(target)
        scope = f"column_{args.col}"
    else:
        # Whole dataset
        all_text = []
        for _, row in df.iterrows():
            all_text.append(" | ".join(str(x) for x in row.tolist()))
        target = "\n".join(all_text)
        digest = hash_string(target)
        scope = "entire_file"

    print(f"{digest} :: {path.name} :: {scope}")

if __name__ == "__main__":
    main()
