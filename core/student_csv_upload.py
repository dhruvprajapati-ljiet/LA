"""
Student CSV upload: update or add rows by roll number without wiping mentor/risk history.

Replacing ``delete()`` + ``create()`` preserves ``Student`` primary keys so related
``RiskStudentMentorLog`` (daily risky student, introduction calls, etc.) stay linked.
"""
from __future__ import annotations

import re

from django.db import transaction

from core.models import Batch, Department, Faculty, Student
from core.sif_d2d_excel_import import normalize_enrollment
from core.sif_enrollment_transfer import normalize_application_id


def _norm_mentor_token(raw: str) -> str:
    """Normalize mentor / short-name text for comparison."""
    s = (raw or '').replace('\xa0', ' ').strip().strip('"').strip("'")
    s = re.sub(r'[\u200b\u200c\u200d\ufeff]', '', s)
    s = re.sub(r'\s+', ' ', s)
    return s.casefold()


def resolve_faculty_mentor(
    faculties: list[Faculty],
    mentor_val: str,
    *,
    preferred_department_id: int | None = None,
) -> Faculty | None:
    """
    Match CSV mentor cell to a faculty row by short_name or full_name
    (case-insensitive; ignores extra spaces). Prefer exact short_name,
    and prefer a row whose primary department is ``preferred_department_id``.
    """
    want = _norm_mentor_token(mentor_val)
    if not want:
        return None
    want_compact = re.sub(r'[\s.]+', '', want)

    short_hits: list[Faculty] = []
    full_hits: list[Faculty] = []
    for f in faculties:
        sn = _norm_mentor_token(getattr(f, 'short_name', None) or '')
        fn = _norm_mentor_token(getattr(f, 'full_name', None) or '')
        if sn and (sn == want or re.sub(r'[\s.]+', '', sn) == want_compact):
            short_hits.append(f)
            continue
        if fn and (fn == want or re.sub(r'[\s.]+', '', fn) == want_compact):
            full_hits.append(f)

    def _prefer(cands: list[Faculty]) -> Faculty | None:
        if not cands:
            return None
        if preferred_department_id is not None:
            for f in cands:
                if getattr(f, 'department_id', None) == preferred_department_id:
                    return f
        return cands[0]

    return _prefer(short_hits) or _prefer(full_hits)


def _apply_row_to_student(student: Student, row: dict) -> None:
    student.name = row['name']
    student.enrollment_no = normalize_enrollment(row.get('enrollment_no', '') or '')
    student.merit_number = normalize_enrollment(row.get('merit_number') or '')[:64]
    student.branch = row.get('branch', '') or ''
    # Only change mentor when CSV provided a matched faculty. Blank mentor column
    # must not clear an existing assignment (preserves mentorship + related SIF work).
    if row.get('mentor') is not None:
        student.mentor = row.get('mentor')
    student.student_phone_number = row.get('student_phone_number', '') or ''
    student.parents_contact_number = row.get('parents_contact_number', '') or ''


@transaction.atomic
def upsert_students_for_batch(
    department: Department,
    batch: Batch,
    rows: list[dict],
) -> dict:
    """
    Upsert students for one batch. Never bulk-deletes the batch.

    - Same ``roll_no`` → update fields (mentor only if CSV matched one; risk/SIF keep same PK).
    - New ``roll_no`` but same ``enrollment_no`` as a row not in this CSV → update
      that student’s roll (keeps PK and all history).
    - Students in DB but not in CSV → left unchanged (history preserved).

    Returns counts plus ``created_pks`` for post-upload SIF prefill (new students only).
    """
    existing = list(Student.objects.filter(department=department, batch=batch))
    by_roll = {s.roll_no: s for s in existing}
    csv_rolls: set[str] = set()
    touched_pks: set[int] = set()
    created_pks: list[int] = []

    created = 0
    updated = 0
    roll_changed = 0

    for row in rows:
        roll = row['roll_no']
        csv_rolls.add(roll)

        if roll in by_roll:
            st = by_roll[roll]
            _apply_row_to_student(st, row)
            st.save()
            touched_pks.add(st.pk)
            updated += 1
            continue

        en_key = normalize_enrollment(row.get('enrollment_no'))
        app_key = normalize_application_id(row.get('merit_number'))
        merge_target = None
        if en_key or app_key:
            for s in existing:
                if s.pk in touched_pks:
                    continue
                if s.roll_no in csv_rolls:
                    continue
                if en_key and normalize_enrollment(s.enrollment_no) == en_key:
                    merge_target = s
                    break
                # Same person before LJU enrollment: match application / merit number.
                if app_key and normalize_application_id(s.merit_number) == app_key:
                    merge_target = s
                    break
                if app_key and normalize_enrollment(s.enrollment_no).casefold() == app_key:
                    merge_target = s
                    break

        if merge_target is not None:
            old_roll = merge_target.roll_no
            _apply_row_to_student(merge_target, row)
            merge_target.roll_no = roll
            merge_target.save()
            by_roll.pop(old_roll, None)
            by_roll[roll] = merge_target
            touched_pks.add(merge_target.pk)
            roll_changed += 1
            continue

        st = Student.objects.create(
            department=department,
            batch=batch,
            roll_no=roll,
            name=row['name'],
            enrollment_no=normalize_enrollment(row.get('enrollment_no', '') or ''),
            merit_number=normalize_enrollment(row.get('merit_number') or '')[:64],
            branch=row.get('branch', '') or '',
            mentor=row.get('mentor'),
            student_phone_number=row.get('student_phone_number', '') or '',
            parents_contact_number=row.get('parents_contact_number', '') or '',
        )
        by_roll[roll] = st
        existing.append(st)
        touched_pks.add(st.pk)
        created_pks.append(st.pk)
        created += 1

    kept_not_in_csv = sum(1 for s in existing if s.roll_no not in csv_rolls)

    return {
        'created': created,
        'updated': updated,
        'roll_changed': roll_changed,
        'kept_not_in_csv': kept_not_in_csv,
        'total_in_csv': len(rows),
        'created_pks': created_pks,
    }
