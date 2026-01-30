#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    This will extract and check on headers of CSV and XLSX files.

Usage:
    $ check_headers [options]

Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           check_headers
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0
"""

from __future__ import annotations

import json
import sys
import argparse

from pathlib import Path
from typing import List, Dict, Tuple

import pandas as pd

sys.dont_write_bytecode = True

def normalize(s: str) -> str:
    """
    Clean up Cell entries, simple and effective.
    """
    return " ".join(str(s).strip().split()).casefold()

def read_xlsx_header(path: Path):
    """
    Read the excel header and put this into columns to establish a schema
    """
    df = pd.read_excel(path, nrows=0)        # first sheet in the file
    return (path.name, [str(c) for c in df.columns])

def read_csv_header(path: Path):
    """
    Read the CSV header and put this into columns to establish a schema
    """
    df = pd.read_csv(path, nrows=0)
    return (path.name, [str(c) for c in df.columns])

def parse_args(argv: List[str]) -> argparse.Namespace:
    """
    Setup arguments for the script.
    """
    p = argparse.ArgumentParser(description="Find and compare headers from files.")
    p.add_argument("path", nargs="?", default=".", \
      help="Dir or file pattern (default: current dir)")
    p.add_argument("--include-csv", action="store_true", \
      help="Also scan CSV files")
    p.add_argument("--json", action="store_true", \
      help="Output JSON mapping of file -> headers")
    p.add_argument("--diff", action="store_true", \
      help="Show differences vs the majority/header reference")
    return p.parse_args(argv)

def main() -> None:
    """
    Main logic. Driver for the script
    """
    args = parse_args(sys.argv[1:])
    p = Path(args.path).expanduser().resolve()

    # Gather files
    files = []
    if p.is_dir():
        files += sorted(p.glob("*.xlsx"))
        if args.include_csv:
            files += sorted(p.glob("*.csv"))
    else:
        files += sorted(p.parent.glob(p.name))  # allow globs

    if not files:
        print("No files found. Use dir or glob like 'out/*.xlsx'.", file=sys.stderr)
        sys.exit(1)

    results: Dict[str, list[str]] = {}
    for f in files:
        try:
            name, hdr = (read_csv_header(f) if f.suffix.lower()==".csv" else read_xlsx_header(f))
            results[name] = hdr
        except Exception as e:
            print(f"ERROR reading {f}: {e}", file=sys.stderr)

    ### Print headers
    if args.json:
        print(json.dumps(results, indent=2, ensure_ascii=False))
    else:
        for name, hdr in results.items():
            print(f"{name}: {', '.join(hdr)}")

    ### Consistency summary
    sig_to_files: Dict[Tuple[str, ...], list[str]] = {}
    for name, hdr in results.items():
        sig = tuple(normalize(h) for h in hdr)
        sig_to_files.setdefault(sig, []).append(name)

    print("\n=== Summary ===")
    if len(sig_to_files) == 1:
        print(f"All {len(files)} files share identical headers.")
        print(f"Headers: {', '.join(next(iter(results.values())))}")
        return

    majority_sig = max(sig_to_files.items(), key=lambda kv: len(kv[1]))[0]
    ref_file = sig_to_files[majority_sig][0]
    ref_headers = results[ref_file]
    print(f"Found {len(sig_to_files)} unique header sets. Majority \
      appears in {len(sig_to_files[majority_sig])}/{len(files)} files.")
    print(f"Reference file: {ref_file}")
    print(f"Reference headers: {', '.join(ref_headers)}")

    if args.diff:
        ref_set = set(majority_sig)
        for sig, names in sig_to_files.items():
            if sig == majority_sig:
                continue
            cur_set = set(sig)
            missing = ref_set - cur_set
            extra = cur_set - ref_set
            print(f"\n-- {len(names)} differing file(s):")
            for n in names:
                print(f"   {n}")
            if missing:
                print("   Missing vs reference:", ", ".join(sorted(missing)))
            if extra:
                print("   Extra vs reference:", ", ".join(sorted(extra)))

if __name__ == "__main__":
    main()
