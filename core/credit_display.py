"""Shared credit display: always 4 decimal places (matches calculation quantize)."""
from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

CREDIT_DECIMAL_PLACES = 4
CREDIT_QUANT = Decimal('0.0001')


def quantize_credit(value) -> Decimal:
    if value is None or value == '':
        return Decimal('0')
    try:
        d = Decimal(str(value))
    except (InvalidOperation, TypeError, ValueError):
        return Decimal('0')
    return d.quantize(CREDIT_QUANT, rounding=ROUND_HALF_UP)


def format_credit(value, *, empty: str = '') -> str:
    """Format a credit amount with exactly 4 decimal places."""
    if value is None or value == '':
        return empty
    try:
        d = quantize_credit(value)
    except Exception:
        return str(value)
    return f'{d:.{CREDIT_DECIMAL_PLACES}f}'
