#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    This is a splitter and cleanup for Windows

Usage:
    $ xlssplit_windows [options]


Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           xlssplit_windows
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

sys.dont_write_bytecode = True

def sanitize(name: str) -> str:
    """ generalized data cleanup function for passed in data."""
    safe = re.sub(r'[\\/:*?"<>|]', "_", name).strip()
    return (safe or "Sheet")[:200]

def main() -> None:
    """ main driver logic. """
    try:
        import win32com.client as win32  # type: ignore
    except Exception:
        print("ERROR: pywin32 required and Microsoft Excel required.", file=sys.stderr)
        sys.exit(1)

    if len(sys.argv) < 2:
        print("Usage: split-xlsx-preserve INPUT.xlsx [OUTPUT_DIR]", file=sys.stderr)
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

    xl = None
    try:
        import pythoncom  # ensure COM init in some environments
        pythoncom.CoInitialize()
        xl = win32.gencache.EnsureDispatch("Excel.Application")
        xl.DisplayAlerts = False

        wb = xl.Workbooks.Open(str(src))
        count = 0
        for ws in wb.Worksheets:
            # Copy each visible/hidden sheet as-is into its own workbook
            ws.Copy()
            newwb = xl.ActiveWorkbook
            fname = sanitize(ws.Name) + ".xlsx"
            newwb.SaveAs(str((outdir / fname).resolve()), FileFormat=51)  # 51 = xlsx
            newwb.Close(False)
            count += 1

        wb.Close(False)
        print(f"Done. Wrote {count} files to: {outdir}")
    finally:
        if xl is not None:
            xl.Quit()

if __name__ == "__main__":
    main()
