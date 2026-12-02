"""Estimate editable text space in points for mixed Chinese and Latin copy."""

from math import ceil
import unicodedata


def text_width(text: str) -> float:
    total = 0.0
    for char in text:
        if unicodedata.combining(char):
            continue
        if char.isspace():
            total += 0.30
        elif unicodedata.east_asian_width(char) in {"W", "F"}:
            total += 1.0
        elif char in "ilI.,:;!|'":
            total += 0.30
        elif char in "mwMW@%":
            total += 0.84
        else:
            total += 0.57
    return total


def text_height(text: str, width_pt: float, size_pt: float) -> float:
    width_pt = max(1, width_pt)
    lines = sum(max(1, ceil(text_width(line) * size_pt / width_pt)) for line in text.splitlines() or [""])
    return lines * size_pt * 1.22


def fit_size(text: str, w: float, h: float, desired: int, minimum: int) -> int:
    for size in range(desired, minimum - 1, -1):
        if text_height(text, w * 72 * 0.96, size) <= h * 72:
            return size
    return minimum
