from __future__ import annotations

LAKH = 1_00_000
CRORE = 1_00_00_000


def format_inr(value: float, decimals: int = 2) -> str:
    """Format a Rupee amount using the Indian lakh/crore convention.

    < 1 lakh:  "₹45,000"   (Western and Indian grouping coincide below 1,00,000)
    >= 1 lakh: "₹3.20 L"
    >= 1 crore: "₹1.45 Cr"
    """
    sign = "-" if value < 0 else ""
    v = abs(value)
    if v < LAKH:
        return f"{sign}₹{v:,.0f}"
    lakh_value = round(v / LAKH, decimals)
    if lakh_value >= 100:  # rounds up to (or past) 1 crore -- promote the unit
        return f"{sign}₹{v / CRORE:.{decimals}f} Cr"
    return f"{sign}₹{lakh_value:.{decimals}f} L"


def to_lakh_cr_unit(value: float) -> tuple[float, str]:
    """Scale a Rupee amount into lakh/crore units for chart axes/series data,
    returning (scaled_value, unit_label) so every value in a series can be
    scaled consistently by the same unit -- pick the unit from the max value
    in the series, not per-point, or the axis becomes meaningless."""
    v = abs(value)
    if v >= CRORE:
        return value / CRORE, "Cr"
    if v >= LAKH:
        return value / LAKH, "L"
    return value, ""
