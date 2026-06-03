"""Admission SIF passport photos (father, mother, student) stored in draft meta."""

from __future__ import annotations

import base64
import binascii
import re
from typing import Any

from django.utils import timezone

_ADMISSION_SIF_META_KEY = '__meta__'

PHOTO_ROLE_FATHER = 'father'
PHOTO_ROLE_MOTHER = 'mother'
PHOTO_ROLE_STUDENT = 'student'

ADMISSION_PHOTO_ROLES: tuple[str, ...] = (
    PHOTO_ROLE_FATHER,
    PHOTO_ROLE_MOTHER,
    PHOTO_ROLE_STUDENT,
)

ADMISSION_PHOTO_ROLE_LABELS: dict[str, str] = {
    PHOTO_ROLE_FATHER: "Father's photograph",
    PHOTO_ROLE_MOTHER: "Mother's photograph",
    PHOTO_ROLE_STUDENT: "Student's photograph",
}

META_PHOTOS_KEY = 'photos'
META_PHOTOS_UPDATED_AT_KEY = 'photos_updated_at'

MAX_PHOTO_BYTES = 102_400  # 100 KB per photo — hard limit
_MAX_DATA_URL_CHARS = 140_000

_DATA_URL_RE = re.compile(
    r'^data:image/([a-z0-9+.-]+);base64,([A-Za-z0-9+/=\s]+)$',
    re.IGNORECASE,
)

_PHOTO_SIZE_ERROR = 'Photo must be 100 KB or smaller. Choose a smaller file — files over 100 KB are not accepted.'


def _valid_role(role: str) -> bool:
    return (role or '').strip().lower() in ADMISSION_PHOTO_ROLES


def _detect_image_mime(decoded: bytes) -> str | None:
    """Return stored data-URL mime for recognized raster image bytes."""
    if not decoded:
        return None
    if decoded[:3] == b'\xff\xd8\xff':
        return 'image/jpeg'
    if decoded[:8] == b'\x89PNG\r\n\x1a\n':
        return 'image/png'
    if decoded[:6] in (b'GIF87a', b'GIF89a'):
        return 'image/gif'
    if len(decoded) >= 12 and decoded[:4] == b'RIFF' and decoded[8:12] == b'WEBP':
        return 'image/webp'
    if decoded[:2] == b'BM':
        return 'image/bmp'
    return None


def get_admission_photos_from_payloads(payloads: dict | None) -> dict[str, str]:
    """Return role -> data URL for stored passport photos."""
    meta = dict((payloads or {}).get(_ADMISSION_SIF_META_KEY) or {})
    raw = dict(meta.get(META_PHOTOS_KEY) or {})
    out: dict[str, str] = {}
    for role in ADMISSION_PHOTO_ROLES:
        val = str(raw.get(role) or '').strip()
        if val and val.startswith('data:image/'):
            out[role] = val
    return out


def validate_photo_data_url(data_url: str) -> tuple[str | None, str | None]:
    """Validate and normalize an uploaded passport photo data URL."""
    raw = (data_url or '').strip()
    if not raw:
        return None, 'No photo selected. Choose an image file (max 100 KB).'
    if len(raw) > _MAX_DATA_URL_CHARS:
        return None, _PHOTO_SIZE_ERROR
    m = _DATA_URL_RE.match(raw)
    if not m:
        return None, 'Invalid photo format. Upload an image file (max 100 KB).'
    b64_part = re.sub(r'\s+', '', m.group(2))
    try:
        decoded = base64.b64decode(b64_part, validate=True)
    except (binascii.Error, ValueError):
        return None, 'Invalid photo data. Upload again.'
    if not decoded:
        return None, 'Photo file is empty.'
    if len(decoded) > MAX_PHOTO_BYTES:
        return None, _PHOTO_SIZE_ERROR
    mime = _detect_image_mime(decoded)
    if not mime:
        return None, 'Unsupported image type. Use a standard photo format (max 100 KB).'
    normalized = f'data:{mime};base64,{b64_part}'
    return normalized, None


def save_photo_in_payloads(
    payloads: dict,
    role: str,
    data_url: str,
) -> tuple[dict, str | None]:
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return payloads, 'Invalid photo type.'
    normalized, err = validate_photo_data_url(data_url)
    if err:
        return payloads, err
    out = dict(payloads or {})
    meta = dict(out.get(_ADMISSION_SIF_META_KEY) or {})
    photos = dict(meta.get(META_PHOTOS_KEY) or {})
    photos[role_key] = normalized
    meta[META_PHOTOS_KEY] = photos
    meta[META_PHOTOS_UPDATED_AT_KEY] = timezone.now().isoformat()
    out[_ADMISSION_SIF_META_KEY] = meta
    return out, None


def clear_photo_in_payloads(payloads: dict, role: str) -> dict:
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return dict(payloads or {})
    out = dict(payloads or {})
    meta = dict(out.get(_ADMISSION_SIF_META_KEY) or {})
    photos = dict(meta.get(META_PHOTOS_KEY) or {})
    photos.pop(role_key, None)
    if photos:
        meta[META_PHOTOS_KEY] = photos
        meta[META_PHOTOS_UPDATED_AT_KEY] = timezone.now().isoformat()
    else:
        meta.pop(META_PHOTOS_KEY, None)
        meta.pop(META_PHOTOS_UPDATED_AT_KEY, None)
    if meta:
        out[_ADMISSION_SIF_META_KEY] = meta
    else:
        out.pop(_ADMISSION_SIF_META_KEY, None)
    return out


def photos_filled_count(photos: dict[str, str]) -> int:
    return sum(1 for r in ADMISSION_PHOTO_ROLES if (photos.get(r) or '').strip())


def photo_cards_for_ui(photos: dict[str, str]) -> list[dict[str, Any]]:
    cards = []
    for role in ADMISSION_PHOTO_ROLES:
        cards.append(
            {
                'role': role,
                'label': ADMISSION_PHOTO_ROLE_LABELS[role],
                'data_url': photos.get(role) or '',
                'has_photo': bool((photos.get(role) or '').strip()),
            }
        )
    return cards


def get_photos_updated_at(payloads: dict | None):
    meta = dict((payloads or {}).get(_ADMISSION_SIF_META_KEY) or {})
    raw = str(meta.get(META_PHOTOS_UPDATED_AT_KEY) or '').strip()
    if not raw:
        return None
    from django.utils.dateparse import parse_datetime

    dt = parse_datetime(raw)
    if dt and timezone.is_naive(dt):
        dt = timezone.make_aware(dt, timezone.get_current_timezone())
    return dt
