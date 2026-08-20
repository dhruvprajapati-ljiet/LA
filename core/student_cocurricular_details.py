"""
Student Co-curricular Activities ↔ SIF page 35 (``40_35_co_curricular_r``).

Workbook (one value column C3):
  Technical Sem-N  → R{3+N}C3
  Sports Sem-N     → R{13+N}C3
  Cultural Sem-N   → R{23+N}C3
"""
from __future__ import annotations

from typing import Any

from core.models import Student, StudentSifRecord
from core.sif_misc_semester_excel_import import (
    CO_CURRICULAR_SECTION_KEY,
    build_cocurricular_semester_patch,
)
from core.sqlite_retry import student_sif_record_update_or_create_retry

CO_CURRICULAR_SECTION_LABEL = '35 CO-CURRICULAR R'

COCURR_FIELD_KEYS = ('technical', 'sports', 'cultural')

COCURR_FIELD_LABELS = {
    'technical': 'Technical Events',
    'sports': 'Sports Events',
    'cultural': 'Cultural Events',
}


def _na_if_blank(val: Any) -> str:
    s = str(val or '').strip()
    return s if s else 'NA'


def cocurr_field_keys(sem_num: int) -> dict[str, str]:
    if not (1 <= sem_num <= 8):
        return {}
    return {
        'technical': f'R{3 + sem_num}C3',
        'sports': f'R{13 + sem_num}C3',
        'cultural': f'R{23 + sem_num}C3',
    }


def load_cocurricular_payload(student: Student) -> dict:
    rec = StudentSifRecord.objects.filter(
        student=student,
        section_key=CO_CURRICULAR_SECTION_KEY,
    ).first()
    if not rec or not isinstance(rec.payload, dict):
        return {}
    return dict(rec.payload)


def cocurr_form_data_for_semester(payload: dict, sem_num: int) -> dict[str, str]:
    keys = cocurr_field_keys(sem_num)
    out: dict[str, str] = {}
    for logical, cell_key in keys.items():
        out[logical] = str(payload.get(cell_key, '') or '').strip()
    return out


def all_semesters_cocurricular_form(payload: dict) -> list[dict]:
    rows = []
    for sem in range(1, 9):
        data = cocurr_form_data_for_semester(payload, sem)
        data['sem'] = sem
        data['label'] = f'Semester {sem}'
        data['has_data'] = any((data.get(k) or '').strip() for k in COCURR_FIELD_KEYS)
        data['fields'] = [
            {
                'key': k,
                'label': COCURR_FIELD_LABELS[k],
                'value': data.get(k, ''),
            }
            for k in COCURR_FIELD_KEYS
        ]
        rows.append(data)
    return rows


def save_cocurricular_semester(student: Student, sem_num: int, cocurr: dict[str, Any]) -> dict[str, str]:
    cleaned = {k: _na_if_blank(cocurr.get(k)) for k in COCURR_FIELD_KEYS}
    patch = build_cocurricular_semester_patch(sem_num, cleaned)
    if not patch:
        return {}
    existing = load_cocurricular_payload(student)
    merged = {**existing, **patch}
    student_sif_record_update_or_create_retry(
        student=student,
        section_key=CO_CURRICULAR_SECTION_KEY,
        defaults={
            'department': student.department,
            'section_label': CO_CURRICULAR_SECTION_LABEL,
            'payload': merged,
            'updated_by': None,
        },
    )
    return patch
