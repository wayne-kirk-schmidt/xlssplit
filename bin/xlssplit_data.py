#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    Looking only at data actions, not the scope.

Usage:
    $ xlssplit_data [options] <verb> <object> [arguments...]


Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           xlssplit_data
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0
"""

from __future__ import annotations
import sys
import re
from pathlib import Path
import pandas as pd
sys.dont_write_bytecode = True

def sanitize(name: str) -> str:
    """ general cleanup for the data passed in."""
    # Replace Windows-illegal filename characters and trim length
    safe = re.sub(r'[\\/:*?"<>|]', "_", name).strip()
    return (safe or "Sheet")[:200]

def main() -> None:
    """ main driver logic. """
    if len(sys.argv) < 2:
        print("Usage: split-xlsx-data INPUT.xlsx [OUTPUT_DIR]", file=sys.stderr)
        sys.exit(2)

    src = Path(sys.argv[1]).expanduser().resolve()
    if not src.exists():
        print(f"ERROR: input not found: {src}", file=sys.stderr)
        sys.exit(1)

    outdir = (
        Path(sys.argv[2]).expanduser().resolve()
        if len(sys.argv) > 2
        else src.parent / f"{src.stem}_sheets"
    )
    outdir.mkdir(parents=True, exist_ok=True)

    xls = pd.ExcelFile(src)
    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet)
        fname = sanitize(sheet) + ".xlsx"
        out_path = outdir / fname
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=sheet)
        print(f"Wrote {out_path}")

    print(f"Done. {len(xls.sheet_names)} files in: {outdir}")

if __name__ == "__main__":
    main()
