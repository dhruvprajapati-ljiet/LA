"""
Student Hostel / PG Details ↔ SIF page 34 (``39_34_hostel_data_d``).

Workbook: two rows per semester; primary row ``pr = 3 + 2*(sem-1)``:
  C2 address, C3 rent, C4 rector, C5 rector mob, C6 roommate, C7 roommate mob.
Continuation row is cleared on save (same as Excel import).
"""
from __future__ import annotations

from typing import Any

from core.models import Student, StudentSifRecord
from core.sif_misc_semester_excel_import import (
    HOSTEL_SECTION_KEY,
    build_hostel_semester_patch,
)
from core.sqlite_retry import student_sif_record_update_or_create_retry

HOSTEL_SECTION_LABEL = '34 Hostel Data D'

HOSTEL_FIELD_KEYS = (
    'address',
    'rent',
    'rector',
    'rector_mob',
    'roommate',
    'roommate_mob',
)


def hostel_primary_row(sem_num: int) -> int:
    return 3 + 2 * (sem_num - 1)


def hostel_field_keys(sem_num: int) -> dict[str, str]:
    if not (1 <= sem_num <= 8):
        return {}
    pr = hostel_primary_row(sem_num)
    return {
        'address': f'R{pr}C2',
        'rent': f'R{pr}C3',
        'rector': f'R{pr}C4',
        'rector_mob': f'R{pr}C5',
        'roommate': f'R{pr}C6',
        'roommate_mob': f'R{pr}C7',
    }


def load_hostel_payload(student: Student) -> dict:
    rec = StudentSifRecord.objects.filter(
        student=student,
        section_key=HOSTEL_SECTION_KEY,
    ).first()
    if not rec or not isinstance(rec.payload, dict):
        return {}
    return dict(rec.payload)


def hostel_form_data_for_semester(payload: dict, sem_num: int) -> dict[str, str]:
    keys = hostel_field_keys(sem_num)
    out: dict[str, str] = {}
    for logical, cell_key in keys.items():
        out[logical] = str(payload.get(cell_key, '') or '').strip()
    return out


def all_semesters_hostel_form(payload: dict) -> list[dict]:
    rows = []
    for sem in range(1, 9):
        data = hostel_form_data_for_semester(payload, sem)
        data['sem'] = sem
        data['label'] = f'Semester {sem}'
        data['has_data'] = any((data.get(k) or '').strip() for k in HOSTEL_FIELD_KEYS)
        rows.append(data)
    return rows


def save_hostel_semester(student: Student, sem_num: int, hostel: dict[str, Any]) -> dict[str, str]:
    """Merge one semester band into StudentSifRecord for page 34. Returns patch written."""
    patch = build_hostel_semester_patch(sem_num, hostel)
    if not patch:
        return {}
    existing = load_hostel_payload(student)
    merged = {**existing, **patch}
    student_sif_record_update_or_create_retry(
        student=student,
        section_key=HOSTEL_SECTION_KEY,
        defaults={
            'department': student.department,
            'section_label': HOSTEL_SECTION_LABEL,
            'payload': merged,
            'updated_by': None,
        },
    )
    return patch
