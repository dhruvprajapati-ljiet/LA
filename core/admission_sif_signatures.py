"""Admission SIF Page 7: digital signatures (father, mother, student) stored in draft meta."""

from __future__ import annotations

import base64
import binascii
import re
from typing import Any

from django.utils import timezone

# Same key as ``ADMISSION_SIF_META_KEY`` in admission_views (avoid circular import).
_ADMISSION_SIF_META_KEY = '__meta__'

ADMISSION_SIGNATURES_PAGE7_KEY = 'admission_signatures_page7'
ADMISSION_SIGNATURES_NAV_LABEL = 'E-SIGN'
ADMISSION_SIGNATURES_NAV_HEADING = 'E-SIGN'

SIGNATURE_ROLE_FATHER = 'father'
SIGNATURE_ROLE_MOTHER = 'mother'
SIGNATURE_ROLE_STUDENT = 'student'

ADMISSION_SIGNATURE_ROLES: tuple[str, ...] = (
    SIGNATURE_ROLE_FATHER,
    SIGNATURE_ROLE_MOTHER,
    SIGNATURE_ROLE_STUDENT,
)

ADMISSION_SIGNATURE_ROLE_LABELS: dict[str, str] = {
    SIGNATURE_ROLE_FATHER: "Father's signature",
    SIGNATURE_ROLE_MOTHER: "Mother's signature",
    SIGNATURE_ROLE_STUDENT: "Student's signature",
}

META_SIGNATURES_KEY = 'signatures'
META_SIGNATURES_UPDATED_AT_KEY = 'signatures_updated_at'

_DATA_URL_RE = re.compile(
    r'^data:image/(png|jpeg|jpg);base64,([A-Za-z0-9+/=\s]+)$',
    re.IGNORECASE,
)
_MAX_DECODED_BYTES = 180_000
_MAX_DATA_URL_CHARS = 280_000

# Blue ink on white background — dark enough for print/PDF (#1e40af family).
_SIGNATURE_INK_RGB = (30, 64, 175)


def _strip_white_background(img) -> None:
    """Make near-white pixels transparent so only ink shows in the sign box."""
    px = img.load()
    for y in range(img.height):
        for x in range(img.width):
            r, g, b, a = px[x, y]
            if a < 8:
                px[x, y] = (255, 255, 255, 0)
                continue
            if r > 238 and g > 238 and b > 238:
                px[x, y] = (255, 255, 255, 0)


def _encode_rgba_png(img) -> str:
    import io

    buf = io.BytesIO()
    img.save(buf, format='PNG', optimize=True)
    return f'data:image/png;base64,{base64.b64encode(buf.getvalue()).decode("ascii")}'


def _blueify_signature_data_url(data_url: str) -> str:
    """Recolor dark signature strokes to blue and slightly boost opacity for a bolder look."""
    raw = (data_url or '').strip()
    m = _DATA_URL_RE.match(raw)
    if not m:
        return raw
    b64_part = re.sub(r'\s+', '', m.group(2))
    try:
        decoded = base64.b64decode(b64_part, validate=True)
    except (binascii.Error, ValueError):
        return raw
    try:
        from PIL import Image
        import io

        img = Image.open(io.BytesIO(decoded)).convert('RGBA')
        _strip_white_background(img)
        pixels = img.load()
        ink = _SIGNATURE_INK_RGB
        for y in range(img.height):
            for x in range(img.width):
                r, g, b, a = pixels[x, y]
                if a > 12 and (r < 248 or g < 248 or b < 248):
                    bold_a = min(255, a + 25) if a < 230 else a
                    pixels[x, y] = (ink[0], ink[1], ink[2], bold_a)
        return _encode_rgba_png(img)
    except Exception:
        return raw


# Canvas aspect ~ signature box inner area (35mm × ~10.5mm).
_PDF_SIGNATURE_MAX_W = 525
_PDF_SIGNATURE_MAX_H = 158


def _signature_ink_bbox(img) -> tuple[int, int, int, int] | None:
    """Bounding box of actual ink strokes (ignore empty canvas margin)."""
    from PIL import Image

    mask = Image.new('L', img.size, 0)
    mp = mask.load()
    px = img.load()
    for y in range(img.height):
        for x in range(img.width):
            r, g, b, a = px[x, y]
            if a > 20 and (r < 245 or g < 245 or b < 245):
                mp[x, y] = 255
    return mask.getbbox()


def _prepare_signature_for_pdf_export(data_url: str) -> str:
    """
    Crop whitespace, upscale strokes to fill the signature box, blue-tint, and
    lightly thicken — without filling the whole rectangle (old MaxFilter+fill bug).
    """
    raw = (data_url or '').strip()
    m = _DATA_URL_RE.match(raw)
    if not m:
        return _blueify_signature_data_url(data_url)
    b64_part = re.sub(r'\s+', '', m.group(2))
    try:
        decoded = base64.b64decode(b64_part, validate=True)
    except (binascii.Error, ValueError):
        return _blueify_signature_data_url(data_url)
    try:
        from PIL import Image, ImageFilter
        import io

        img = Image.open(io.BytesIO(decoded)).convert('RGBA')
        _strip_white_background(img)
        bbox = _signature_ink_bbox(img)
        if not bbox:
            return _blueify_signature_data_url(data_url)

        pad = 2
        x0 = max(0, bbox[0] - pad)
        y0 = max(0, bbox[1] - pad)
        x1 = min(img.width, bbox[2] + pad)
        y1 = min(img.height, bbox[3] + pad)
        crop = img.crop((x0, y0, x1, y1))

        tw, th = _PDF_SIGNATURE_MAX_W, _PDF_SIGNATURE_MAX_H
        fill_w = int(tw * 0.99)
        fill_h = int(th * 0.99)
        scale = min(fill_w / max(crop.width, 1), fill_h / max(crop.height, 1))
        nw = max(1, int(crop.width * scale))
        nh = max(1, int(crop.height * scale))
        crop = crop.resize((nw, nh), Image.Resampling.LANCZOS)
        canvas = Image.new('RGBA', (tw, th), (255, 255, 255, 0))
        ox = max(0, (tw - crop.width) // 2)
        oy = max(0, th - crop.height - 1)
        canvas.paste(crop, (ox, oy), crop)

        ink = _SIGNATURE_INK_RGB
        px = canvas.load()
        for y in range(canvas.height):
            for x in range(canvas.width):
                r, g, b, a = px[x, y]
                if a > 10 and (r < 248 or g < 248 or b < 248):
                    bold_a = min(255, a + 30) if a < 235 else a
                    px[x, y] = (ink[0], ink[1], ink[2], bold_a)

        alpha = canvas.split()[3]
        a_thick = alpha.filter(ImageFilter.MaxFilter(3))
        out = Image.new('RGBA', canvas.size, (255, 255, 255, 0))
        op = out.load()
        ap = a_thick.load()
        for y in range(canvas.height):
            for x in range(canvas.width):
                av = ap[x, y]
                if av < 14:
                    continue
                strength = min(255, int(av * 1.06))
                op[x, y] = (ink[0], ink[1], ink[2], strength)
        return _encode_rgba_png(out)
    except Exception:
        return _blueify_signature_data_url(data_url)


def _valid_role(role: str) -> bool:
    return (role or '').strip().lower() in ADMISSION_SIGNATURE_ROLES


def get_admission_signatures_from_payloads(payloads: dict | None) -> dict[str, str]:
    """Return role -> data URL for stored signatures."""
    meta = dict((payloads or {}).get(_ADMISSION_SIF_META_KEY) or {})
    raw = dict(meta.get(META_SIGNATURES_KEY) or {})
    out: dict[str, str] = {}
    for role in ADMISSION_SIGNATURE_ROLES:
        val = str(raw.get(role) or '').strip()
        if val and val.startswith('data:image/'):
            out[role] = _blueify_signature_data_url(val)
    return out


def get_admission_signatures_for_pdf_export(payloads: dict | None) -> dict[str, str]:
    """Signatures optimized for print/PDF (larger, thicker strokes)."""
    base = get_admission_signatures_from_payloads(payloads)
    return {
        role: _prepare_signature_for_pdf_export(url)
        for role, url in base.items()
        if url
    }


def validate_signature_data_url(data_url: str) -> tuple[str | None, str | None]:
    """
    Validate and normalize a canvas data URL.
    Returns (normalized_url, error_message).
    """
    raw = (data_url or '').strip()
    if not raw:
        return None, 'No signature drawn. Use Clear and try again.'
    if len(raw) > _MAX_DATA_URL_CHARS:
        return None, 'Signature image is too large. Draw a smaller signature and save again.'
    m = _DATA_URL_RE.match(raw)
    if not m:
        return None, 'Invalid signature format. Save again from the signature screen.'
    fmt = m.group(1).lower()
    b64_part = re.sub(r'\s+', '', m.group(2))
    try:
        decoded = base64.b64decode(b64_part, validate=True)
    except (binascii.Error, ValueError):
        return None, 'Invalid signature data. Draw again and save.'
    if not decoded:
        return None, 'Signature is empty. Draw your signature before saving.'
    if len(decoded) > _MAX_DECODED_BYTES:
        return None, 'Signature file is too large. Use a simpler stroke and save again.'
    mime = 'image/png' if fmt == 'png' else 'image/jpeg'
    normalized = f'data:{mime};base64,{b64_part}'
    if mime == 'image/png':
        normalized = _blueify_signature_data_url(normalized)
    return normalized, None


def save_signature_in_payloads(
    payloads: dict,
    role: str,
    data_url: str,
) -> tuple[dict, str | None]:
    """Return updated payloads copy and optional error."""
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return payloads, 'Invalid signature type.'
    normalized, err = validate_signature_data_url(data_url)
    if err:
        return payloads, err
    out = dict(payloads or {})
    meta = dict(out.get(_ADMISSION_SIF_META_KEY) or {})
    sigs = dict(meta.get(META_SIGNATURES_KEY) or {})
    sigs[role_key] = normalized
    meta[META_SIGNATURES_KEY] = sigs
    meta[META_SIGNATURES_UPDATED_AT_KEY] = timezone.now().isoformat()
    out[_ADMISSION_SIF_META_KEY] = meta
    return out, None


def clear_signature_in_payloads(payloads: dict, role: str) -> dict:
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return dict(payloads or {})
    out = dict(payloads or {})
    meta = dict(out.get(_ADMISSION_SIF_META_KEY) or {})
    sigs = dict(meta.get(META_SIGNATURES_KEY) or {})
    sigs.pop(role_key, None)
    if sigs:
        meta[META_SIGNATURES_KEY] = sigs
        meta[META_SIGNATURES_UPDATED_AT_KEY] = timezone.now().isoformat()
    else:
        meta.pop(META_SIGNATURES_KEY, None)
        meta.pop(META_SIGNATURES_UPDATED_AT_KEY, None)
    if meta:
        out[_ADMISSION_SIF_META_KEY] = meta
    else:
        out.pop(_ADMISSION_SIF_META_KEY, None)
    return out


def signatures_filled_count(signatures: dict[str, str]) -> int:
    return sum(1 for r in ADMISSION_SIGNATURE_ROLES if (signatures.get(r) or '').strip())


def signature_cards_for_ui(signatures: dict[str, str]) -> list[dict[str, Any]]:
    cards = []
    for role in ADMISSION_SIGNATURE_ROLES:
        cards.append(
            {
                'role': role,
                'label': ADMISSION_SIGNATURE_ROLE_LABELS[role],
                'data_url': signatures.get(role) or '',
                'has_signature': bool((signatures.get(role) or '').strip()),
            }
        )
    return cards


def get_signatures_updated_at(payloads: dict | None):
    """Return aware datetime for last signature save, or None."""
    meta = dict((payloads or {}).get(_ADMISSION_SIF_META_KEY) or {})
    raw = str(meta.get(META_SIGNATURES_UPDATED_AT_KEY) or '').strip()
    if not raw:
        return None
    from django.utils.dateparse import parse_datetime

    dt = parse_datetime(raw)
    if dt and timezone.is_naive(dt):
        dt = timezone.make_aware(dt, timezone.get_current_timezone())
    return dt
