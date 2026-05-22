"""
Carry StudentSifRecord data to a new Student row when enrollment matches another student
(e.g. promoted from SY_1 to TY_1 with a new mentor). Removes SIF rows from the donor so the
canonical SIF lives on the current department's student only.
"""
from __future__ import annotations

from django.db import transaction

from core.models import Student, StudentSifRecord
from core.sqlite_retry import student_sif_queryset_delete_retry, student_sif_record_update_or_create_retry
from core.sif_d2d_excel_import import normalize_enrollment


def _institute_semester_sort_key(student: Student) -> tuple:
    sem = getattr(student.department, 'institute_semester', None) if student.department_id else None
    if not sem:
        return (0, 0)
    return (sem.sort_order, sem.pk)


def find_sif_donor_by_enrollment(target: Student) -> Student | None:
    """
    Pick another Student (different department) with the same normalized enrollment_no
    who has at least one StudentSifRecord. Prefers a donor in a different academic semester,
    then the lowest semester sort_order (older period first, e.g. SY before TY).
    """
    en_key = normalize_enrollment(getattr(target, 'enrollment_no', None))
    if not en_key:
        return None
    if not target.department_id:
        return None

    candidates = (
        Student.objects.exclude(pk=target.pk)
        .exclude(department_id=target.department_id)
        .filter(enrollment_no__gt='')
        .select_related('department__institute_semester')
    )
    matches: list[Student] = []
    for s in candidates:
        if normalize_enrollment(s.enrollment_no) != en_key:
            continue
        if not StudentSifRecord.objects.filter(student=s).exists():
            continue
        matches.append(s)
    if not matches:
        return None

    target_sem_id = target.department.institute_semester_id if target.department else None

    def diff_sem(s: Student) -> bool:
        sid = s.department.institute_semester_id if s.department_id else None
        return sid is not None and sid != target_sem_id

    prefer = [s for s in matches if diff_sem(s)]
    pool = prefer if prefer else matches
    pool.sort(key=lambda s: (_institute_semester_sort_key(s), s.pk))
    return pool[0]


@transaction.atomic
def migrate_sif_by_enrollment_to_new_student(target: Student) -> tuple[int, Student | None]:
    """
    Copy all StudentSifRecord rows from the best matching donor to ``target``,
    then delete donor SIF rows. Does nothing if no donor or donor has no SIF.

    Returns (number of section rows written on target, donor or None).
    """
    donor = find_sif_donor_by_enrollment(target)
    if not donor or donor.pk == target.pk:
        return 0, None

    records = list(StudentSifRecord.objects.filter(student=donor))
    if not records:
        return 0, None

    n = 0
    for rec in records:
        payload = dict(rec.payload) if isinstance(rec.payload, dict) else {}
        student_sif_record_update_or_create_retry(
            student=target,
            section_key=rec.section_key,
            defaults={
                'department': target.department,
                'section_label': rec.section_label,
                'payload': payload,
                'updated_by': None,
            },
        )
        n += 1

    student_sif_queryset_delete_retry(StudentSifRecord.objects.filter(student=donor))
    return n, donor
