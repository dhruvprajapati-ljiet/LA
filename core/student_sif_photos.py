"""Passport photos on faculty/admin student SIF (Page 1), synced from admission when possible."""

from __future__ import annotations

from django.utils import timezone
from django.utils.dateparse import parse_datetime

from core.admission_sif_photos import (
    ADMISSION_PHOTO_ROLES,
    get_admission_photos_from_payloads,
    validate_photo_data_url,
)
from core.models import Student
from core.sqlite_retry import student_sif_record_update_or_create_retry

STUDENT_SIF_PHOTOS_SECTION_KEY = '__portal_photos__'
_PAYLOAD_UPDATED_AT = '_updated_at'


def _read_payload(student: Student) -> dict:
    from core.models import StudentSifRecord

    rec = StudentSifRecord.objects.filter(
        student=student,
        section_key=STUDENT_SIF_PHOTOS_SECTION_KEY,
    ).first()
    if not rec or not isinstance(rec.payload, dict):
        return {}
    return dict(rec.payload)


def _payload_to_photos(payload: dict) -> dict[str, str]:
    out: dict[str, str] = {}
    for role in ADMISSION_PHOTO_ROLES:
        val = str(payload.get(role) or '').strip()
        if val and val.startswith('data:image/'):
            out[role] = val
    return out


def get_student_portal_photos(student: Student, *, sync_from_draft: bool = True) -> dict[str, str]:
    photos = _payload_to_photos(_read_payload(student))
    if any(photos.values()) or not sync_from_draft:
        return photos
    from core.admission_views import find_admission_draft

    dept = student.department
    if not dept:
        return photos
    draft = find_admission_draft(dept, student.merit_number or '')
    if not draft:
        return photos
    adm = get_admission_photos_from_payloads(draft.payloads)
    if not any(adm.values()):
        return photos
    copy_admission_photos_to_student(student, draft.payloads)
    return adm


def copy_admission_photos_to_student(student: Student, draft_payloads: dict | None) -> bool:
    adm = get_admission_photos_from_payloads(draft_payloads)
    if not any(adm.values()):
        return False
    if any(_payload_to_photos(_read_payload(student)).values()):
        return False
    payload = dict(adm)
    payload[_PAYLOAD_UPDATED_AT] = timezone.now().isoformat()
    _persist_payload(student, payload)
    return True


def _persist_payload(student: Student, payload: dict) -> None:
    student_sif_record_update_or_create_retry(
        student=student,
        section_key=STUDENT_SIF_PHOTOS_SECTION_KEY,
        defaults={
            'department': student.department,
            'section_label': 'Passport photographs',
            'payload': payload,
            'updated_by': None,
        },
    )


def save_student_portal_photo(
    student: Student, role: str, data_url: str
) -> tuple[dict[str, str], str | None]:
    from core.admission_sif_photos import _valid_role

    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return {}, 'Invalid photo type.'
    normalized, err = validate_photo_data_url(data_url)
    if err:
        return {}, err
    payload = _read_payload(student)
    payload[role_key] = normalized
    payload[_PAYLOAD_UPDATED_AT] = timezone.now().isoformat()
    _persist_payload(student, payload)
    return _payload_to_photos(payload), None


def clear_student_portal_photo(student: Student, role: str) -> dict[str, str]:
    from core.admission_sif_photos import _valid_role
    from core.models import StudentSifRecord

    role_key = (role or '').strip().lower()
    if not _valid_role(role_key):
        return _payload_to_photos(_read_payload(student))
    payload = _read_payload(student)
    payload.pop(role_key, None)
    if _payload_to_photos(payload):
        payload[_PAYLOAD_UPDATED_AT] = timezone.now().isoformat()
        _persist_payload(student, payload)
    else:
        StudentSifRecord.objects.filter(
            student=student,
            section_key=STUDENT_SIF_PHOTOS_SECTION_KEY,
        ).delete()
    return _payload_to_photos(payload)


def get_student_photos_updated_at(student: Student):
    raw = str(_read_payload(student).get(_PAYLOAD_UPDATED_AT) or '').strip()
    if not raw:
        return None
    dt = parse_datetime(raw)
    if dt and timezone.is_naive(dt):
        dt = timezone.make_aware(dt, timezone.get_current_timezone())
    return dt
