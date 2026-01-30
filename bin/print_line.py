#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    Print out the contents of a given line

Usage:
    $ print_line [options] 


Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           print_line
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0
"""

import sys
import re
from pathlib import Path
import pandas as pd

sys.dont_write_bytecode = True

if len(sys.argv) != 2 + 1:
    print("usage: print-line.py <file.xlsx> <rownum-1based>", file=sys.stderr)
    sys.exit(2)

path = Path(sys.argv[1]).expanduser()
row  = int(sys.argv[2])  # 1-based

### Read exactly that row from the first (only) sheet
df = pd.read_excel(path, header=None, skiprows=max(row - 1, 0), nrows=1, dtype=str)
if df.empty:
    sys.exit(0)

def clean(s: str) -> str:
    """ general cleaning function for processing. """
    # replace CR/LF/TAB with spaces, then collapse multiple spaces
    return re.sub(r"\s+", " ", "" if s is None else str(s)).strip()

vals = [clean(x) for x in df.iloc[0].tolist()]
print(" | ".join(vals))
