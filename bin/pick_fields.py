#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    Choose specific fields

Usage:
    $ pick_fields [options] 


Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           pick_fields
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0
"""

import sys
import re
import csv
from pathlib import Path
import pandas as pd

sys.dont_write_bytecode = True

### Exact source headers (as they appear in your sheet), mapped to output names
SOURCE_TO_OUT = {
    "Classification (Tier)": "Tier",
    "Geographical location of Data Centre": "Geo Location",
    "System/ Application Name": "Category",
    "Sub Component": "Sub Category",
    "Territory": "Territory",
    "Purpose/ Function": "Function",
}

def squash_ws(s: str) -> str:
    """ cleanup the data associated with a given cell. """
    return re.sub(r"\s+", " ", ("" if s is None else str(s))).strip()

def main():
    """ main driver for the script. """
    if not 2 <= len(sys.argv) <= 3:
        print("usage: pick6_exact.py <file.xlsx> [header_row_1based (default 5)]", file=sys.stderr)
        sys.exit(2)

    path = Path(sys.argv[1]).expanduser()
    header_row = int(sys.argv[2]) if len(sys.argv) == 3 else 5

    # Read exactly the header row (to capture true labels), then data
    hdr_df = pd.read_excel(path, header=None, skiprows=max(header_row-1,0), nrows=1, dtype=str)
    if hdr_df.empty:
        # nothing to do
        sys.exit(0)

    # Normalize header texts to collapse line breaks/spaces
    raw_headers = [squash_ws(x) for x in hdr_df.iloc[0].tolist()]

    # Map normalized headers to column indices
    header_index = {h: i for i, h in enumerate(raw_headers)}

    # Resolve indices for our six exact fields (None if missing)
    picks = []
    for src, outname in SOURCE_TO_OUT.items():
        norm_src = squash_ws(src)
        picks.append((outname, header_index.get(norm_src, None), norm_src))

    # Read all rows beneath the header
    df = pd.read_excel(path, header=None, skiprows=header_row, dtype=str)
    # Assign columns (truncate to existing width)
    df.columns = raw_headers[:len(df.columns)]

    # Output CSV
    w = csv.writer(sys.stdout, lineterminator="\n")
    w.writerow(["file"] + [p[0] for p in picks])  # output header

    for _, row in df.iterrows():
        out_row = [path.name]
        empty = True
        for outname, idx, norm_src in picks:
            if idx is None or idx >= len(df.columns):
                val = ""  # missing column
            else:
                col = df.columns[idx]
                v = row.get(col, "")
                v = "" if pd.isna(v) else squash_ws(v)
                val = v
            if val:
                empty = False
            out_row.append(val)
        if not empty:  # skip fully-empty rows
            w.writerow(out_row)

if __name__ == "__main__":
    main()
