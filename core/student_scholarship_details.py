"""
Student Scholarship Details ↔ SIF pages 36 / 37.

Sem 1–4 → ``41_36_scholarship_l``
Sem 5–8 → ``42_37_scholarship_r``

Each semester is an 8-row block (R{base}C3 … R{base+7}C3):
  name, sanctioned, received, account, bank_name, branch, ifsc, bank_holder.
"""
from __future__ import annotations

from typing import Any

from core.models import Student, StudentSifRecord
from core.sif_misc_semester_excel_import import (
    SCHOLARSHIP_L_SECTION_KEY,
    SCHOLARSHIP_R_SECTION_KEY,
    build_scholarship_semester_patch,
    scholarship_section_key_for_semester,
)
from core.sqlite_retry import student_sif_record_update_or_create_retry

SCHOLARSHIP_L_LABEL = '36 SCHOLARSHIP L'
SCHOLARSHIP_R_LABEL = '37 SCHOLARSHIP R'

SCHOLARSHIP_FIELD_KEYS = (
    'name',
    'sanctioned',
    'received',
    'account',
    'bank_name',
    'branch',
    'ifsc',
    'bank_holder',
)

SCHOLARSHIP_FIELD_LABELS = {
    'name': 'Name of Scholarship',
    'sanctioned': 'Scholarship Sanctioned Amount',
    'received': 'Scholarship Received Amount',
    'account': "Student's Bank Account No.",
    'bank_name': "Student's Bank Name",
    'branch': "Student's Bank Branch",
    'ifsc': "Student's Bank's IFSC Code",
    'bank_holder': "Student's Name as per Bank Account",
}


def scholarship_block_base_row(sem_num: int) -> int | None:
    sk = scholarship_section_key_for_semester(sem_num)
    if not sk:
        return None
    if sk == SCHOLARSHIP_L_SECTION_KEY:
        block = sem_num - 1
    else:
        block = sem_num - 5
    return 2 + 8 * block


def scholarship_field_keys(sem_num: int) -> dict[str, str]:
    base = scholarship_block_base_row(sem_num)
    if base is None:
        return {}
    return {logical: f'R{base + i}C3' for i, logical in enumerate(SCHOLARSHIP_FIELD_KEYS)}


def load_scholarship_payload(student: Student, section_key: str) -> dict:
    rec = StudentSifRecord.objects.filter(
        student=student,
        section_key=section_key,
    ).first()
    if not rec or not isinstance(rec.payload, dict):
        return {}
    return dict(rec.payload)


def scholarship_form_data_for_semester(payload: dict, sem_num: int) -> dict[str, str]:
    keys = scholarship_field_keys(sem_num)
    out: dict[str, str] = {}
    for logical, cell_key in keys.items():
        out[logical] = str(payload.get(cell_key, '') or '').strip()
    return out


def all_semesters_scholarship_form(student: Student) -> list[dict]:
    payload_l = load_scholarship_payload(student, SCHOLARSHIP_L_SECTION_KEY)
    payload_r = load_scholarship_payload(student, SCHOLARSHIP_R_SECTION_KEY)
    rows = []
    for sem in range(1, 9):
        sk = scholarship_section_key_for_semester(sem)
        payload = payload_l if sk == SCHOLARSHIP_L_SECTION_KEY else payload_r
        data = scholarship_form_data_for_semester(payload, sem)
        data['sem'] = sem
        data['label'] = f'Semester {sem}'
        data['sif_page'] = '36 SCHOLARSHIP L' if sem <= 4 else '37 SCHOLARSHIP R'
        data['has_data'] = any((data.get(k) or '').strip() for k in SCHOLARSHIP_FIELD_KEYS)
        data['fields'] = [
            {
                'key': k,
                'label': SCHOLARSHIP_FIELD_LABELS[k],
                'value': data.get(k, ''),
            }
            for k in SCHOLARSHIP_FIELD_KEYS
        ]
        rows.append(data)
    return rows


def save_scholarship_semester(student: Student, sem_num: int, sch: dict[str, Any]) -> dict[str, str]:
    """Merge one semester band into SIF 36 (sem 1–4) or 37 (sem 5–8)."""
    sk = scholarship_section_key_for_semester(sem_num)
    if not sk:
        return {}
    patch = build_scholarship_semester_patch(sem_num, sch)
    if not patch:
        return {}
    existing = load_scholarship_payload(student, sk)
    merged = {**existing, **patch}
    label = SCHOLARSHIP_L_LABEL if sk == SCHOLARSHIP_L_SECTION_KEY else SCHOLARSHIP_R_LABEL
    student_sif_record_update_or_create_retry(
        student=student,
        section_key=sk,
        defaults={
            'department': student.department,
            'section_label': label,
            'payload': merged,
            'updated_by': None,
        },
    )
    return patch
