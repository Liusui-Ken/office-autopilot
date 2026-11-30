"""Shared PDF setup: fonts and text that the built-in PDF fonts can't show."""

from __future__ import annotations

import unicodedata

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


def money(brand: Brand, x) -> str:
    return f"{brand.currency}{x:,.2f}"
