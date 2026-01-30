#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Explanation:

    This is a cleaner for the individual data within a cell

Usage:
    $ cleaner [options]

Style:
    Google Python Style Guide:
    http://google.github.io/styleguide/pyguide.html

    @name           cleaner
    @version        0.7.0
    @author-name    Wayne Schmidt
    @author-email   wayne.kirk.schmidt@gmail.com
    @license-name   Apache
    @license-url    https://www.apache.org/licenses/LICENSE-2.0
"""

import sys
import re
import pandas as pd

sys.dont_write_bytecode = True

### Tier normalization patterns

TIER_PATTERNS = {
    r'\b(tier|level|t)[\s\-]*(1|one|i)\b': 'tier-1',
    r'\b(tier|level|t)[\s\-]*(2|two|ii)\b': 'tier-2',
    r'\b(tier|level|t)[\s\-]*(3|three|iii)\b': 'tier-3',
    r'\b(tier|level|t)[\s\-]*(4|four|iv)\b': 'tier-4',
    r'\b(tier|level|t)[\s\-]*(5|five|v)\b': 'tier-5',
}

def normalize_tier(text):
    """
    helper function to handle normalization of tier information
    """
    for pattern, replacement in TIER_PATTERNS.items():
        if re.search(pattern, text, flags=re.IGNORECASE):
            return replacement
    return 'tier-6'

def clean_text(cell):
    """
    remove excessive spaces, new lines, and other items
    """
    if pd.isna(cell):
        return cell
    text = str(cell).strip().replace("\r", " ").replace("\n", " ")
    text = text.replace("&", " and ")
    text = re.sub(r"\s+", " ", text)
    text = normalize_tier(text)
    return text.strip()

def clean_dataframe(df):
    """
    apply logic for cleanup to the existing data frame
    """
    return df.applymap(clean_text)
