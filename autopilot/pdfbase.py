"""Shared PDF setup: fonts and text that the built-in PDF fonts can't show."""

from __future__ import annotations

import unicodedata
from decimal import Decimal
from functools import lru_cache
from pathlib import Path

from fpdf import FPDF

from .branding import Brand

_ASCII = str.maketrans({"–": "-", "—": "-", "‘": "'", "’": "'", "“": '"', "”": '"', "…": "...", "•": "-", "€": "EUR", " ": " ",
                        # Letters that don't decompose into base letter + accent:
                        "Ł": "L", "ł": "l", "Đ": "D", "đ": "d", "Ħ": "H", "ħ": "h", "ı": "i", "Œ": "OE", "œ": "oe", "Ŋ": "N", "ŋ": "n", "ſ": "s"})


class Doc(FPDF):
    """FPDF with the brand's font. Without a custom TTF, text is limited to Latin-1 and other
    characters are transliterated (é stays é, ł becomes l) instead of crashing the whole batch."""

    def __init__(self, brand: Brand, orientation: str = "P"):
        super().__init__(orientation=orientation, unit="mm", format="A4")
        self.brand = brand
        self.family = "Helvetica"
        self.unicode = False
        if brand.font:
            self.add_font("Brand", "", str(brand.font))
            self.add_font("Brand", "B", str(brand.font))
            self.family = "Brand"
            self.unicode = True
        self.set_title(brand.company_name)
        self.set_author(brand.company_name)
        self.set_creator("Office Autopilot")
        self.alias_nb_pages()

    def t(self, s: object) -> str:
        s = "" if s is None else str(s)
        if self.unicode:
            return s
        return self.t_plain(s)

    @staticmethod
    def t_plain(s: str) -> str:
        """Text as the built-in Latin-1 font will print it."""
        s = s.translate(_ASCII)
        try:
            s.encode("latin-1")
            return s
        except UnicodeEncodeError:
            out = []
            for ch in s:
                try:
                    ch.encode("latin-1")
                    out.append(ch)
                except UnicodeEncodeError:
                    base = unicodedata.normalize("NFKD", ch).encode("ascii", "ignore").decode()
                    out.append(base or "?")
            return "".join(out)

    def font(self, size: float, bold: bool = False, color: tuple[int, int, int] = (17, 24, 39)) -> None:
        self.set_font(self.family, "B" if bold else "", size)
        self.set_text_color(*color)


@lru_cache(maxsize=8)
def _font_chars(path: str) -> frozenset[int]:
    from fontTools.ttLib import TTFont

    return frozenset(TTFont(path, fontNumber=0).getBestCmap())


def cannot_print(brand: Brand, *texts: object) -> str | None:
    """Why these texts would not come out right in the PDF, or None if they would.

    Without a brand font only Latin letters print (accents too; ł becomes l). Anything else would
    become "?", so the caller holds the document back instead. Right-to-left scripts would print
    backwards with unjoined letters even with a font."""
    chars = dict.fromkeys(ch for t in texts for ch in ("" if t is None else str(t)) if not ch.isspace())
    if any(unicodedata.bidirectional(ch) in ("R", "AL") for ch in chars):
        return "right-to-left text (Arabic, Hebrew…) can't be printed correctly yet, even with another font"
    if brand.font:
        have = _font_chars(str(brand.font))
        missing = [ch for ch in chars if ord(ch) not in have]
    else:
        missing = [ch for ch in chars if Doc.t_plain(ch) == "?" and ch != "?"]
    if not missing:
        return None
    shown = " ".join(missing[:6]) + (" …" if len(missing) > 6 else "")
    where = f"the font {Path(brand.font).name}" if brand.font else "the built-in PDF font (Latin letters only)"
    return f"{shown} can't be shown with {where}; set font = \"a .ttf that has these letters\" in brand.toml"


def money(brand: Brand, x) -> str:
    return f"{brand.currency}{x:,.2f}"


def unit_money(brand: Brand, x: Decimal) -> str:
    """A unit price with all its decimals (at least two), so Qty x price visibly gives the amount."""
    places = max(2, -min(0, x.normalize().as_tuple().exponent))
    return f"{brand.currency}{x:,.{places}f}"
