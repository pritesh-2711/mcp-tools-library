"""Color parsing shared by every tool that accepts a color.

Colors are documented and accepted as hex strings ("FFC7CE" or "#FFC7CE") rather
than pre-packed 24-bit integers - that's how Excel/Calc's own color picker shows
a color, and it's what models and humans naturally reach for when describing one
(observed directly: a real tool-use run sent a hex string for a color parameter
typed as `int` and it failed - this module is the fix).
"""

from __future__ import annotations


def parse_color(value: int | str) -> int:
    """Parse a color into the 24-bit int (0xRRGGBB) the engine layer expects.

    Accepts a hex string ("FFC7CE", "#FFC7CE", case-insensitive) as the primary
    form, or a plain int for callers that already have a packed value.
    """
    if isinstance(value, bool):
        raise TypeError(f"Not a valid color: {value!r}")
    if isinstance(value, int):
        return value
    if isinstance(value, str):
        text = value.strip().lstrip("#")
        if len(text) != 6:
            raise ValueError(f"Not a valid 6-digit hex color: {value!r}")
        try:
            return int(text, 16)
        except ValueError as exc:
            raise ValueError(f"Not a valid hex color: {value!r}") from exc
    raise TypeError(f"Not a valid color: {value!r}")
