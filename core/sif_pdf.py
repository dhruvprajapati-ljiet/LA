"""HTML → PDF for full SIF export (xhtml2pdf)."""
from __future__ import annotations

from io import BytesIO  # used by pisa.CreatePDF dest=
from pathlib import Path


def sif_pdf_link_callback(uri: str, rel: str) -> str:
    """Resolve /static/ URLs to absolute filesystem paths for xhtml2pdf."""
    if not uri:
        return uri
    from django.conf import settings
    from django.contrib.staticfiles import finders

    u = uri.strip()
    if u.startswith(('http://', 'https://')):
        return u
    marker = '/static/'
    if marker in u:
        tail = u.split(marker, 1)[-1].lstrip('/')
        path = finders.find(tail)
        if path:
            return str(Path(path).resolve())
    base = (getattr(settings, 'STATIC_URL', None) or '/static/').rstrip('/') + '/'
    if u.startswith(base):
        tail = u[len(base) :].lstrip('/')
        path = finders.find(tail)
        if path:
            return str(Path(path).resolve())
    return u


def sif_html_to_pdf_bytes(html: str) -> tuple[bytes | None, int]:
    """
    Returns (pdf_bytes, err_count). err_count is 0 on success.
    """
    try:
        from xhtml2pdf import pisa
    except ImportError:
        return None, 1

    out = BytesIO()
    pdf = pisa.CreatePDF(
        html,
        dest=out,
        encoding='utf-8',
        link_callback=sif_pdf_link_callback,
    )
    err = int(getattr(pdf, 'err', 0) or 0)
    if err:
        return None, err
    return out.getvalue(), 0
