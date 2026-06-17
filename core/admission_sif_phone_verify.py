"""Admission SIF Page 8: WhatsApp OTP verification for student / father / mother mobiles."""

from __future__ import annotations

import re
import secrets
from typing import Any

from django.conf import settings
from django.core.cache import cache
from django.utils import timezone

from core import sif_template
from core.whatsapp_otp import send_whatsapp_otp, whatsapp_otp_backend

_ADMISSION_SIF_META_KEY = '__meta__'

ADMISSION_PHONE_VERIFY_PAGE8_KEY = 'admission_phone_verify_page8'
ADMISSION_PHONE_VERIFY_NAV_LABEL = 'WhatsApp'
ADMISSION_PHONE_VERIFY_NAV_HEADING = 'WhatsApp verification'

PHONE_ROLE_STUDENT = 'student'
PHONE_ROLE_FATHER = 'father'
PHONE_ROLE_MOTHER = 'mother'

ADMISSION_PHONE_VERIFY_ROLES: tuple[str, ...] = (
    PHONE_ROLE_STUDENT,
    PHONE_ROLE_FATHER,
    PHONE_ROLE_MOTHER,
)

# Match SIF workbook fields by column label (not serial number — Sr. can change).
ADMISSION_PHONE_VERIFY_ROLE_LABEL_FALLBACK: dict[str, str] = {
    PHONE_ROLE_STUDENT: "Student's Mobile No. (WhatsApp No.)",
    PHONE_ROLE_FATHER: "Father's Mobile No. ( WhatsApp No. )",
    PHONE_ROLE_MOTHER: "Mother's Mobile No. ( WhatsApp No. )",
}

ROLE_TO_SIF_LABEL_MATCH: dict[str, tuple[str, ...]] = {
    PHONE_ROLE_STUDENT: ("student's mobile no", 'whatsapp'),
    PHONE_ROLE_FATHER: ("father's mobile no", 'whatsapp'),
    PHONE_ROLE_MOTHER: ("mother's mobile no", 'whatsapp'),
}

META_PHONE_VERIFY_KEY = 'phone_verify'
META_PHONE_VERIFY_UPDATED_AT_KEY = 'phone_verify_updated_at'

OTP_TTL_SECONDS = 600
OTP_MAX_VERIFY_ATTEMPTS = 5
OTP_SEND_COOLDOWN_SECONDS = 60
OTP_MAX_SENDS_PER_HOUR = 5

_ADMISSION_PERSONAL_SECTION_KEYS = (
    '1_personal_info1_l',
    '2_personal_info2_r',
    '3_personal_info3_l',
    '4_personal_info4_r',
)

_sif_target_cache: dict[str, dict[str, Any]] | None = None


def _valid_role(role: str) -> bool:
    return (role or '').strip().lower() in ADMISSION_PHONE_VERIFY_ROLES


def normalize_indian_mobile_10(raw: str) -> tuple[str | None, str | None]:
    """Return 10-digit mobile or error message."""
    digits = re.sub(r'\D', '', str(raw or ''))
    if digits.startswith('91') and len(digits) == 12:
        digits = digits[2:]
    if len(digits) != 10:
        return None, 'Enter a valid 10-digit mobile number.'
    if digits[0] not in '6789':
        return None, 'Indian mobile numbers must start with 6, 7, 8, or 9.'
    return digits, None


def mobile_to_whatsapp_e164(mobile10: str) -> str:
    cc = (getattr(settings, 'WHATSAPP_DEFAULT_COUNTRY_CODE', '') or '91').strip()
    cc = re.sub(r'\D', '', cc) or '91'
    return f'{cc}{mobile10}'


def _norm_sif_label(text: str) -> str:
    return re.sub(r'\s+', ' ', str(text or '').strip().lower())


def _label_matches_role(normalized_label: str, role: str) -> bool:
    """True when workbook column label is the primary WhatsApp mobile field for ``role``."""
    n = normalized_label
    if 'other no' in n:
        return False
    snippets = ROLE_TO_SIF_LABEL_MATCH.get(role) or ()
    return all(snippet in n for snippet in snippets)


def _resolve_sif_targets() -> dict[str, dict[str, Any]]:
    """
    Resolve student / father / mother targets from SIF column labels
    (e.g. \"Student's Mobile No. (WhatsApp No.)\"), not workbook Sr. numbers.
    """
    global _sif_target_cache
    if _sif_target_cache is not None:
        return _sif_target_cache
    sec_by = {s['key']: s for s in sif_template.load_sif_sections()}
    out: dict[str, dict[str, Any]] = {}
    for role in ADMISSION_PHONE_VERIFY_ROLES:
        found: dict[str, Any] | None = None
        for sk in _ADMISSION_PERSONAL_SECTION_KEYS:
            section = sec_by.get(sk)
            if not section:
                continue
            label_map = sif_template.sif_section_editable_label_map(section)
            for field_key, label in label_map.items():
                if not _label_matches_role(_norm_sif_label(label), role):
                    continue
                found = {
                    'key': field_key,
                    'label': label,
                    'section_key': sk,
                }
                break
            if found:
                break
        if found:
            out[role] = found
    _sif_target_cache = out
    return out


def role_sif_field_label(role: str) -> str:
    """Human label for UI — from live workbook, not hard-coded Sr. numbers."""
    target = _resolve_sif_targets().get((role or '').strip().lower()) or {}
    label = str(target.get('label') or '').strip()
    if label:
        return label
    return ADMISSION_PHONE_VERIFY_ROLE_LABEL_FALLBACK.get(
        (role or '').strip().lower(),
        role or '',
    )


def _otp_cache_key(draft_id: int, role: str) -> str:
    return f'adm_wa_otp:{draft_id}:{role}'


def _otp_send_count_key(draft_id: int, role: str) -> str:
    return f'adm_wa_otp_send_count:{draft_id}:{role}'


def _otp_send_cooldown_key(draft_id: int, role: str) -> str:
    return f'adm_wa_otp_send_cd:{draft_id}:{role}'


def get_verified_phones_from_payloads(payloads: dict | None) -> dict[str, dict[str, str]]:
    meta = dict((payloads or {}).get(_ADMISSION_SIF_META_KEY) or {})
    raw = dict(meta.get(META_PHONE_VERIFY_KEY) or {})
    out: dict[str, dict[str, str]] = {}
    for role in ADMISSION_PHONE_VERIFY_ROLES:
        entry = dict(raw.get(role) or {})
        phone = re.sub(r'\D', '', str(entry.get('phone') or ''))
        if len(phone) == 12 and phone.startswith('91'):
            phone = phone[2:]
        if len(phone) == 10:
            out[role] = {
                'phone': phone,
                'verified_at': str(entry.get('verified_at') or '').strip(),
            }
    return out


def get_phone_verify_updated_at(payloads: dict | None):
    meta = dict((payloads or {}).get(_ADMISSION_SIF_META_KEY) or {})
    raw = str(meta.get(META_PHONE_VERIFY_UPDATED_AT_KEY) or '').strip()
    if not raw:
        return None
    from django.utils.dateparse import parse_datetime

    dt = parse_datetime(raw)
    if dt and timezone.is_naive(dt):
        dt = timezone.make_aware(dt, timezone.get_current_timezone())
    return dt


def phones_verified_count(verified: dict[str, dict[str, str]]) -> int:
    return sum(1 for r in ADMISSION_PHONE_VERIFY_ROLES if (verified.get(r) or {}).get('phone'))


def phone_verify_cards_for_ui(verified: dict[str, dict[str, str]]) -> list[dict[str, Any]]:
    cards = []
    for role in ADMISSION_PHONE_VERIFY_ROLES:
        entry = verified.get(role) or {}
        phone = entry.get('phone') or ''
        cards.append(
            {
                'role': role,
                'label': role_sif_field_label(role),
                'phone': phone,
                'is_verified': bool(phone),
                'verified_at': entry.get('verified_at') or '',
            }
        )
    return cards


def mask_mobile(phone10: str) -> str:
    p = re.sub(r'\D', '', str(phone10 or ''))
    if len(p) != 10:
        return p
    return f'{p[:2]}******{p[-2:]}'


def issue_otp_for_role(
    draft_id: int,
    role: str,
    mobile10: str,
    *,
    student_name: str = '',
) -> tuple[bool, str, dict]:
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return False, 'Invalid contact type.', {}
    phone10, err = normalize_indian_mobile_10(mobile10)
    if err:
        return False, err, {}

    if cache.get(_otp_send_cooldown_key(draft_id, role_key)):
        return False, f'Wait {OTP_SEND_COOLDOWN_SECONDS} seconds before requesting another OTP.', {}

    send_count = int(cache.get(_otp_send_count_key(draft_id, role_key)) or 0)
    if send_count >= OTP_MAX_SENDS_PER_HOUR:
        return False, 'Too many OTP requests. Try again after an hour.', {}

    otp = f'{secrets.randbelow(900000) + 100000:06d}'
    e164 = mobile_to_whatsapp_e164(phone10)
    ok, msg, extra = send_whatsapp_otp(e164, otp, student_name=student_name)
    if not ok:
        return False, msg, extra

    cache.set(
        _otp_cache_key(draft_id, role_key),
        {'otp': otp, 'phone': phone10, 'attempts': 0},
        OTP_TTL_SECONDS,
    )
    cache.set(_otp_send_cooldown_key(draft_id, role_key), 1, OTP_SEND_COOLDOWN_SECONDS)
    cache.set(_otp_send_count_key(draft_id, role_key), send_count + 1, 3600)

    out_extra = dict(extra)
    out_extra['cooldown_seconds'] = OTP_SEND_COOLDOWN_SECONDS
    out_extra['backend'] = whatsapp_otp_backend()
    if whatsapp_otp_backend() == 'console':
        out_extra['dev_otp'] = otp
    return True, msg, out_extra


def verify_otp_for_role(
    draft_id: int,
    role: str,
    mobile10: str,
    otp_entered: str,
) -> tuple[bool, str]:
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return False, 'Invalid contact type.'
    phone10, err = normalize_indian_mobile_10(mobile10)
    if err:
        return False, err
    code = re.sub(r'\D', '', str(otp_entered or ''))
    if len(code) != 6:
        return False, 'Enter the 6-digit OTP from WhatsApp.'

    cached = cache.get(_otp_cache_key(draft_id, role_key))
    if not cached:
        return False, 'OTP expired or not sent. Request a new OTP.'
    if cached.get('phone') != phone10:
        return False, 'Mobile number changed. Send OTP again for this number.'

    attempts = int(cached.get('attempts') or 0) + 1
    if attempts > OTP_MAX_VERIFY_ATTEMPTS:
        cache.delete(_otp_cache_key(draft_id, role_key))
        return False, 'Too many wrong attempts. Request a new OTP.'

    if str(cached.get('otp') or '') != code:
        cached['attempts'] = attempts
        cache.set(_otp_cache_key(draft_id, role_key), cached, OTP_TTL_SECONDS)
        remaining = OTP_MAX_VERIFY_ATTEMPTS - attempts
        return False, f'Incorrect OTP. {remaining} attempt(s) left.'

    cache.delete(_otp_cache_key(draft_id, role_key))
    return True, ''


def apply_verified_phone_to_payloads(payloads: dict, role: str, mobile10: str) -> tuple[dict, str | None]:
    """Write verified phone to draft meta and matching SIF workbook field."""
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return payloads, 'Invalid contact type.'
    phone10, err = normalize_indian_mobile_10(mobile10)
    if err:
        return payloads, err

    targets = _resolve_sif_targets()
    target = targets.get(role_key)
    if not target:
        return payloads, 'SIF mobile field not found in template. Contact admin.'

    section_key = str(target['section_key'])
    field_key = str(target['key'])
    label = str(target.get('label') or '')
    normalized_value = sif_template.sif_normalize_field_value_for_save(label, phone10)

    out = dict(payloads or {})
    meta = dict(out.get(_ADMISSION_SIF_META_KEY) or {})
    verified = dict(meta.get(META_PHONE_VERIFY_KEY) or {})
    verified[role_key] = {
        'phone': phone10,
        'verified_at': timezone.now().isoformat(),
        'channel': 'whatsapp',
    }
    meta[META_PHONE_VERIFY_KEY] = verified
    meta[META_PHONE_VERIFY_UPDATED_AT_KEY] = timezone.now().isoformat()
    out[_ADMISSION_SIF_META_KEY] = meta

    section_payload = dict(out.get(section_key) or {})
    section_payload[field_key] = normalized_value
    out[section_key] = section_payload
    return out, None


def clear_verified_phone_in_payloads(payloads: dict, role: str) -> dict:
    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return dict(payloads or {})

    out = dict(payloads or {})
    meta = dict(out.get(_ADMISSION_SIF_META_KEY) or {})
    verified = dict(meta.get(META_PHONE_VERIFY_KEY) or {})
    verified.pop(role_key, None)
    if verified:
        meta[META_PHONE_VERIFY_KEY] = verified
        meta[META_PHONE_VERIFY_UPDATED_AT_KEY] = timezone.now().isoformat()
    else:
        meta.pop(META_PHONE_VERIFY_KEY, None)
        meta.pop(META_PHONE_VERIFY_UPDATED_AT_KEY, None)
    if meta:
        out[_ADMISSION_SIF_META_KEY] = meta
    else:
        out.pop(_ADMISSION_SIF_META_KEY, None)

    targets = _resolve_sif_targets()
    target = targets.get(role_key)
    if target:
        section_key = str(target['section_key'])
        field_key = str(target['key'])
        section_payload = dict(out.get(section_key) or {})
        section_payload.pop(field_key, None)
        if section_payload:
            out[section_key] = section_payload
        else:
            out.pop(section_key, None)
    return out
