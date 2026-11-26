"""Единицы измерения: мм / см -> dxa (twentieths of a point). Округление совпадает с историческим."""

from __future__ import annotations


def mm_to_dxa(mm: float) -> int:
    """Перевести миллиметры в dxa (twentieths of a point)."""
    return round(mm * 1440.0 / 25.4)


def cm_to_dxa(cm: float) -> int:
    """Перевести сантиметры в dxa (twentieths of a point)."""
    return mm_to_dxa(cm * 10.0)
