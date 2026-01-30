#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    This extracts and cleans a multi tab workbook

Usage:
    $ extractor [options]

Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           extractor
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0

Features:
- Reads all sheets from an Excel workbook
- Cleans every cell (trims, replaces &, removes newlines, collapses spaces)
- Applies tier normalization only for tier/level columns
- Preserves all columns
- Outputs one cleaned CSV per sheet in <workbook>_cleaned_tabs/

"""

import sys
import re
import argparse

from pathlib import Path
import pandas as pd

sys.dont_write_bytecode = True


HEADER_ROW_DEFAULT = 5  # 1-based

# Optional renaming (does not filter columns)
SOURCE_TO_OUT = {
    "Classification (Tier)": "Tier",
    "Geographical location of Data Centre": "Geo Location",
    "System/ Application Name": "Category",
    "Sub Component": "Sub Category",
    "Territory": "Territory",
}

TIER_PATTERNS = {
    r"\b(tier|level|t)[\s\-]*(1|one|i)\b": "Tier-1",
    r"\b(tier|level|t)[\s\-]*(2|two|ii)\b": "Tier-2",
    r"\b(tier|level|t)[\s\-]*(3|three|iii)\b": "Tier-3",
    r"\b(tier|level|t)[\s\-]*(4|four|iv)\b": "Tier-4",
    r"\b(tier|level|t)[\s\-]*(5|five|v)\b": "Tier-5",
}


def squash_ws(s: str) -> str:
    """Generic cleanup for all cells."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    text = str(s).strip()
    text = text.replace("\r", " ").replace("\n", " ")
    text = text.replace("&", " and ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def normalize_tier(text: str) -> str:
    """Return normalized Tier-N if matched, else text unchanged."""
    if not text:
        return text
    for pattern, replacement in TIER_PATTERNS.items():
        if re.search(pattern, text, flags=re.IGNORECASE):
            return replacement
    return text


def clean_sheet(df: pd.DataFrame) -> pd.DataFrame:
    """Clean all cells; apply tier normalization only in tier/level columns."""
    # Clean and rename headers
    cleaned_headers = [squash_ws(h) for h in df.columns]
    renamed_headers = [SOURCE_TO_OUT.get(h, h) for h in cleaned_headers]
    df.columns = renamed_headers

    # Clean all cells (modern API)
    df = df.map(squash_ws)

    # Identify tier/level columns
    tier_cols = [c for c in df.columns if re.search(r"\btier|\blevel\b", c, flags=re.IGNORECASE)]

    # Apply tier normalization only where needed
    for col in tier_cols:
        df[col] = df[col].map(normalize_tier)

    return df


def process_workbook(input_path: Path, header_row_1based: int, out_dir: Path):
    """Process every sheet in the workbook."""
    xls = pd.ExcelFile(input_path)
    print(f"Workbook: {input_path.name} ({len(xls.sheet_names)} sheets)")
    print(f"Header row: {header_row_1based}")
    out_dir.mkdir(parents=True, exist_ok=True)

    for sheet in xls.sheet_names:
        print(f"\nProcessing sheet: {sheet}")
        try:
            header_row = header_row_1based - 1
            # Read header row and data
            hdr = pd.read_excel(
                input_path,
                sheet_name=sheet,
                skiprows=header_row,
                nrows=1,
                header=None,
                dtype=str
            )
            if hdr.empty:
                print(f"  Skipping empty sheet: {sheet}")
                continue

            headers = [squash_ws(x) for x in hdr.iloc[0].tolist()]

            df = pd.read_excel(
                input_path,
                sheet_name=sheet,
                skiprows=header_row_1based,
                header=None,
                dtype=str
            )
            df.columns = headers[: len(df.columns)]

            # Clean and normalize
            df = clean_sheet(df)

            # Output
            out_path = out_dir / f"{sheet}.csv"
            df.to_csv(out_path, index=False)
            print(f"  Wrote {out_path}")

        except Exception as e:
            print(f"  [ERROR] Failed processing {sheet}: {e}")

    print(f"\nDone. Cleaned CSVs written to: {out_dir}")


def main():
    """ Main driver. Assigning options and then driving processing. """
    parser = argparse.ArgumentParser(
        description="Split and clean an Excel workbook into per-sheet CSVs."
    )
    parser.add_argument("workbook", help="Path to the input .xlsx workbook")
    parser.add_argument("--header-row", type=int, default=HEADER_ROW_DEFAULT, \
      help="Header row (1-based, default 5)")
    parser.add_argument("--out-dir", type=str, default=None, \
      help="Output directory (default: <workbook>_cleaned_tabs)")

    args = parser.parse_args()
    input_path = Path(args.workbook).expanduser().resolve()
    out_dir = Path(args.out_dir) if args.out_dir else \
      input_path.parent / f"{input_path.stem}_cleaned_tabs"

    process_workbook(input_path, args.header_row, out_dir)


if __name__ == "__main__":
    main()
