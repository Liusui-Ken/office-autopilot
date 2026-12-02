"""Spreadsheet output that can't be turned against whoever opens it.

Names, products and notes come from files other people send. Excel runs a cell that starts with "="
(in a CSV also "+", "-" or "@") as a formula, and a formula can fetch web pages or send the sheet's
contents elsewhere. These helpers keep such text as plain text.
"""

from __future__ import annotations

import pandas as pd

FORMULA_START = ("=", "+", "-", "@", "\t", "\r")


def csv_text(df: pd.DataFrame) -> str:
    """CSV in which risky text gets a leading apostrophe, so Excel shows it instead of running it.
    Starts with a byte-order mark so Excel reads it as UTF-8 and accented names stay intact."""
    return "﻿" + df.map(lambda v: "'" + v if isinstance(v, str) and v.startswith(FORMULA_START) else v).to_csv(index=False)


def keep_as_text(ws, own_formulas: set[str] = frozenset()) -> None:
    """Every formula in the sheet becomes plain text, except the cells we wrote formulas into ourselves."""
    for row in ws.iter_rows():
        for c in row:
            if c.data_type == "f" and c.coordinate not in own_formulas:
                c.data_type = "s"
