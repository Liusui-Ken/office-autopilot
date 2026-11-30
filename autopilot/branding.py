"""Company details shared by every generated document, loaded from a small TOML file."""

from __future__ import annotations

import tomllib
from dataclasses import dataclass, field, fields
from decimal import Decimal
from pathlib import Path


@dataclass
class Brand:
    company_name: str = "Northwind Studio"
    address: list[str] = field(default_factory=lambda: ["42 Market Street", "Portside, 10115"])
    email: str = "billing@northwind.example"
    website: str = "northwind.example"
    accent: str = "#1F6FEB"
    currency: str = "$"
    tax_rate: Decimal = Decimal("0.08")
    tax_label: str = "Sales tax"
    payment_terms_days: int = 14
    payment_note: str = "Bank transfer to Northwind Studio, account 0012 3456 7890. Please quote the invoice number."
    signer_name: str = "Alex Morgan"
    signer_title: str = "Program Director"
    logo: Path | None = None
    font: Path | None = None

    @property
    def rgb(self) -> tuple[int, int, int]:
        h = self.accent.lstrip("#")
        if len(h) != 6:
            raise ValueError(f"accent must look like #1F6FEB, got {self.accent!r}")
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def load_brand(path: str | Path | None) -> Brand:
    """Read brand.toml. Unknown keys are an error so a typo doesn't silently fall back to defaults."""
    if path is None:
        return Brand()
    path = Path(path)
    data = tomllib.loads(path.read_text(encoding="utf-8"))
    known = {f.name for f in fields(Brand)}
    unknown = set(data) - known
    if unknown:
        raise ValueError(f"Unknown setting(s) in {path.name}: {', '.join(sorted(unknown))}")
    if "tax_rate" in data:
        data["tax_rate"] = Decimal(str(data["tax_rate"]))
    if isinstance(data.get("address"), str):
        data["address"] = [data["address"]]
    for key in ("logo", "font"):
        if data.get(key):
            p = Path(data[key])
            data[key] = p if p.is_absolute() else (path.parent / p)
    brand = Brand(**data)
    brand.rgb  # validate the colour early
    return brand
