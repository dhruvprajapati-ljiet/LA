"""Template filters for credit display (4 decimal places)."""

from django import template

from core.credit_display import format_credit

register = template.Library()


@register.filter
def creditformat(value):
    """Display credits with 4 decimal places (e.g. 9.6800)."""
    return format_credit(value, empty='')
