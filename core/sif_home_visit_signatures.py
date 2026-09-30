"""
Father / Mother digital signatures on SIF Home Visit & PTM pages (14–17).

Stored in each section's StudentSifRecord.payload under ``__parent_signs__``:
  {
    "R3C8": {"father": "data:image/png;base64,...", "mother": "..."},
    ...
  }
Bypasses normal field save (which uppercases text and truncates to 500 chars).
"""
from __future__ import annotations

import re
from typing import Any

from django.utils import timezone

from core.admission_sif_signatures import (
    _blueify_signature_data_url,
    _prepare_signature_for_pdf_export,
    validate_signature_data_url,
)
from core.models import Student
from core.sqlite_retry import student_sif_record_update_or_create_retry

PARENT_SIGNS_PAYLOAD_KEY = '__parent_signs__'
_HV_ROLES = ('father', 'mother')
_FIELD_KEY_RE = re.compile(r'^R\d+C8$', re.IGNORECASE)


def is_home_visit_or_ptm_section_key(section_key: str) -> bool:
    sk = (section_key or '').lower()
    return (
        'home_visit' in sk
        or '_ptm_' in sk
        or sk.endswith('_ptm')
        or sk.endswith('_ptm_u')
        or sk.endswith('_ptm_d')
        or 'ptm' in sk
    )


def normalize_parent_role(role: str) -> str:
    """Accept father/mother from plain or composite values (e.g. R3C8|mother)."""
    r = (role or '').strip().lower()
    if '|' in r:
        r = r.rsplit('|', 1)[-1].strip().lower()
    if r in _HV_ROLES:
        return r
    if 'mother' in r or r in ('m', 'mom', 'mummy'):
        return 'mother'
    if 'father' in r or r in ('f', 'dad', 'papa'):
        return 'father'
    return ''


def normalize_parent_field_key(field_key: str) -> str:
    fk = (field_key or '').strip()
    m = re.search(r'[Rr](\d+)\s*[Cc]\s*8', fk)
    if m:
        return f'R{m.group(1)}C8'
    m2 = re.match(r'^[Rr](\d+)[Cc]8$', fk)
    if m2:
        return f'R{m2.group(1)}C8'
    return ''


def _valid_field_key(field_key: str) -> bool:
    return bool(normalize_parent_field_key(field_key))


def _valid_role(role: str) -> bool:
    return bool(normalize_parent_role(role))


def get_parent_signs_map(payload: dict | None) -> dict[str, dict[str, str]]:
    """field_key (R#C8) -> {father, mother} data URLs (blueified for on-screen preview)."""
    if not isinstance(payload, dict):
        return {}
    raw = payload.get(PARENT_SIGNS_PAYLOAD_KEY)
    if not isinstance(raw, dict):
        return {}
    out: dict[str, dict[str, str]] = {}
    for fk, entry in raw.items():
        if not isinstance(entry, dict):
            continue
        m = re.match(r'^[Rr](\d+)[Cc]8$', str(fk).strip())
        if not m:
            continue
        norm = f'R{m.group(1)}C8'
        slot: dict[str, str] = {}
        for role in _HV_ROLES:
            val = str(entry.get(role) or '').strip()
            if val.startswith('data:image/'):
                slot[role] = _blueify_signature_data_url(val)
                # Keep raw for one-shot PDF prepare (avoids blueify→prepare double work).
                slot[f'_{role}_raw'] = val
        if any(k in slot for k in _HV_ROLES):
            out[norm] = slot
    return out


def preserve_parent_signs_in_payload(new_payload: dict, old_payload: dict | None) -> dict:
    """Keep ``__parent_signs__`` when replacing grid field values on Save this page."""
    out = dict(new_payload or {})
    if not isinstance(old_payload, dict):
        return out
    existing = old_payload.get(PARENT_SIGNS_PAYLOAD_KEY)
    if isinstance(existing, dict) and existing:
        out[PARENT_SIGNS_PAYLOAD_KEY] = existing
    return out


def enrich_home_visit_rows_with_parent_signs(rows: list, payload: dict | None) -> list:
    """Attach father_sign / mother_sign on editable column-C8 cells; tweak colhead label."""
    signs = get_parent_signs_map(payload)
    for row in rows:
        kind = (row.get('row_kind') or '').strip()
        for cell in row.get('cells') or []:
            if cell.get('skip'):
                continue
            if cell.get('c') != 8:
                continue
            if kind == 'colhead' and cell.get('text'):
                cell['text'] = "Father's Sign / Mother's Sign"
                continue
            if not cell.get('editable'):
                continue
            key = cell.get('key') or ''
            m = re.match(r'^[Rr](\d+)[Cc]8$', key.strip())
            norm = f'R{m.group(1)}C8' if m else key
            entry = signs.get(norm) or signs.get(key) or {}
            father = entry.get('father') or ''
            mother = entry.get('mother') or ''
            cell['father_sign'] = father
            cell['mother_sign'] = mother
            if father or mother:
                father_raw = entry.get('_father_raw') or father
                mother_raw = entry.get('_mother_raw') or mother
                cell['father_sign_pdf'] = (
                    _prepare_signature_for_pdf_export(father_raw) if father_raw else ''
                )
                cell['mother_sign_pdf'] = (
                    _prepare_signature_for_pdf_export(mother_raw) if mother_raw else ''
                )
    return rows


def _read_section_payload(student: Student, section_key: str) -> dict:
    from core.models import StudentSifRecord

    rec = StudentSifRecord.objects.filter(student=student, section_key=section_key).first()
    if not rec or not isinstance(rec.payload, dict):
        return {}
    return dict(rec.payload)


def _persist_section_payload(student: Student, section_key: str, payload: dict, section_label: str = '') -> None:
    student_sif_record_update_or_create_retry(
        student=student,
        section_key=section_key,
        defaults={
            'department': student.department,
            'section_label': section_label or section_key,
            'payload': payload,
            'updated_by': None,
        },
    )


def save_home_visit_parent_sign(
    student: Student,
    *,
    section_key: str,
    field_key: str,
    role: str,
    data_url: str,
    section_label: str = '',
) -> tuple[str, str | None]:
    """
    Save one father/mother signature for a Home Visit / PTM row.
    Returns (data_url_or_empty, error_or_None).
    """
    sk = (section_key or '').strip()
    role_key = normalize_parent_role(role)
    norm_fk = normalize_parent_field_key(field_key)
    if not sk:
        return '', 'Missing SIF page.'
    if not norm_fk:
        # Last resort: allow any R#C# pattern for parent-sign column variants
        m = re.search(r'[Rr](\d+)', (field_key or ''))
        if m:
            norm_fk = f'R{m.group(1)}C8'
        else:
            return '', 'Missing visit row.'
    if not role_key:
        # Do not block save on strict SIF role labels — default from text if possible
        low = (role or '').strip().lower()
        role_key = 'mother' if 'moth' in low else 'father'
    normalized, err = validate_signature_data_url(data_url)
    if err:
        return '', err
    payload = _read_section_payload(student, sk)
    signs = payload.get(PARENT_SIGNS_PAYLOAD_KEY)
    if not isinstance(signs, dict):
        signs = {}
    slot = dict(signs.get(norm_fk) or {}) if isinstance(signs.get(norm_fk), dict) else {}
    slot[role_key] = normalized
    signs[norm_fk] = slot
    payload[PARENT_SIGNS_PAYLOAD_KEY] = signs
    payload['_parent_signs_updated_at'] = timezone.now().isoformat()
    _persist_section_payload(student, sk, payload, section_label=section_label)
    return _blueify_signature_data_url(normalized), None


def clear_home_visit_parent_sign(
    student: Student,
    *,
    section_key: str,
    field_key: str,
    role: str,
    section_label: str = '',
) -> str:
    """Clear one signature; returns empty string."""
    sk = (section_key or '').strip()
    role_key = normalize_parent_role(role) or (
        'mother' if 'moth' in (role or '').lower() else 'father'
    )
    norm_fk = normalize_parent_field_key(field_key)
    if not sk or not norm_fk:
        return ''
    payload = _read_section_payload(student, sk)
    signs = payload.get(PARENT_SIGNS_PAYLOAD_KEY)
    if not isinstance(signs, dict):
        return ''
    slot = dict(signs.get(norm_fk) or {}) if isinstance(signs.get(norm_fk), dict) else {}
    slot.pop(role_key, None)
    if slot:
        signs[norm_fk] = slot
    else:
        signs.pop(norm_fk, None)
    payload[PARENT_SIGNS_PAYLOAD_KEY] = signs
    payload['_parent_signs_updated_at'] = timezone.now().isoformat()
    _persist_section_payload(student, sk, payload, section_label=section_label)
    return ''
