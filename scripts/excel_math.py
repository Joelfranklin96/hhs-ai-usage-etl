"""Arithmetic that reproduces Excel's floating-point results bit for bit."""
from __future__ import annotations

import operator
from fractions import Fraction
from functools import reduce
from typing import Iterable

EXTENDED_PRECISION_BITS = 64


def excel_sum(values: Iterable[float]) -> float:
    """Left-to-right double sum, as Excel's SUM/SUMIF accumulate.

    Avoid numpy/pandas sums and Python 3.12+ ``sum()`` here: they use pairwise or
    compensated summation and drift from Excel in the last bits.
    """
    return reduce(operator.add, values, 0)


def _round_to_bits(value: Fraction, bits: int) -> Fraction:
    if not value:
        return value
    magnitude = abs(value)
    exponent = magnitude.numerator.bit_length() - magnitude.denominator.bit_length()
    if magnitude < Fraction(2) ** exponent:
        exponent -= 1
    step = Fraction(2) ** (exponent - bits + 1)
    return round(value / step) * step


def _excel_round(exact: Fraction) -> float:
    """Excel rounds to an 80-bit extended significand before storing a double.

    The double rounding differs from IEEE double arithmetic in rare near-tie cases,
    e.g. 4113 * 2.5e-06 is 0.0102825 in Excel but 0.010282500000000002 in IEEE.
    """
    return float(_round_to_bits(exact, EXTENDED_PRECISION_BITS))


def excel_multiply(a: float, b: float) -> float:
    if isinstance(a, int) and isinstance(b, int):
        return a * b
    return _excel_round(Fraction(a) * Fraction(b))


def excel_divide(numerator: float, denominator: float) -> float:
    return _excel_round(Fraction(numerator) / Fraction(denominator))


def safe_divide(numerator: float, denominator: float) -> float:
    return numerator / denominator if denominator else 0
