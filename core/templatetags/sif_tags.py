"""Template filters for SIF faculty/admission templates."""

from __future__ import annotations

import re

from django import template

register = template.Library()

_HTTP_URI_RE = re.compile(
    r'^https?://[^\s<>"\'{}|\\^`\[\]\x00-\x20]+$',
    re.IGNORECASE,
)


@register.filter
def sif_external_http_url(value) -> str:
    """Return the string if it looks like a single http(s) URL (safe for href); else ''."""
    if value is None:
        return ''
    if not isinstance(value, str):
        value = str(value)
    v = value.strip().rstrip('.,);]\'"•·')
    if len(v) < 8 or len(v) > 2048:
        return ''
    if not _HTTP_URI_RE.match(v):
        return ''
    low = v.lower()
    if low.startswith(('javascript:', 'data:', 'vbscript:')):
        return ''
    return v


@register.filter
def sif_pdf_url_wrap(value):
    """Insert zero-width spaces after `/` and `.` so PDF engines wrap long URLs."""
    from django.utils.html import escape
    from django.utils.safestring import mark_safe

    if value is None:
        return ''
    s = str(value).strip()
    if not s:
        return ''
    if not re.match(r'^https?://', s, re.I):
        return escape(s)
    proto = s.find('://')
    start_break = (proto + 3) if proto != -1 else 8
    parts: list[str] = []
    for i, ch in enumerate(s):
        parts.append(ch)
        if i < start_break:
            continue
        if ch in '/.':
            parts.append('\u200b')
    return mark_safe(escape(''.join(parts)))


@register.filter
def sif_pdf_url_multiline(value, max_chars: int = 26):
    """Break long URLs into lines with <br/> for xhtml2pdf (avoids clipped cells)."""
    from django.utils.html import escape
    from django.utils.safestring import mark_safe

    if value is None:
        return ''
    s = str(value).strip()
    if not s:
        return ''
    esc = escape(s)
    if not re.match(r'^https?://', s, re.I):
        return mark_safe(esc)
    try:
        n = int(max_chars)
    except (TypeError, ValueError):
        n = 26
    n = max(12, min(n, 80))
    if len(esc) <= n:
        return mark_safe(esc)
    chunks = [esc[i : i + n] for i in range(0, len(esc), n)]
    return mark_safe('<br/>'.join(chunks))


@register.filter
def sif_form_title_lines(title) -> dict:
    """Split admission SIF masthead title into main + batch lines."""
    from core.sif_template import split_admission_sif_form_title

    main, batch = split_admission_sif_form_title(str(title or ''))
    return {'main': main, 'batch': batch}


@register.filter
def sif_row_has_any_key(row, keys) -> bool:
    """True when any non-skip cell key in this row exists in keys list."""
    if not row or not keys:
        return False
    try:
        ks = set(keys)
    except Exception:
        return False
    for cell in (row.get('cells') or []):
        if cell.get('skip'):
            continue
        if cell.get('key') in ks:
            return True
    return False


@register.filter
def get_item(mapping, key):
    """Dictionary key lookup for templates."""
    try:
        return mapping.get(key)
    except Exception:
        return ''


@register.filter
def sif_multivalue_lines(value):
    """Render pipe-separated values on separate lines for PDF/print tables."""
    from django.utils.html import escape
    from django.utils.safestring import mark_safe

    if value is None:
        return ''
    s = str(value).strip()
    if not s:
        return ''
    parts = [p.strip() for p in s.split('|') if p.strip()]
    if len(parts) <= 1:
        return escape(s)
    return mark_safe('<br/>'.join(escape(p) for p in parts))
