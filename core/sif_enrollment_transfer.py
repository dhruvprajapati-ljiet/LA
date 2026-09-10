"""
Carry StudentSifRecord (and related mentor-call logs) when a student moves to a new
department / semester.

Identity rules:
- Before LJU enrollment exists → link by application / ACPC merit number.
- After enrollment is on the student (or in the promotion CSV) → enrollment is the
  unique carry key across semesters.
- Also matches when Sem-1 stored the application number in ``enrollment_no`` and
  Sem-2 CSV has real enrollment + the same merit/application number.
"""
from __future__ import annotations

from django.db import transaction

from core.models import RiskStudentMentorLog, Student, StudentSifRecord
from core.sif_d2d_excel_import import normalize_enrollment
from core.sqlite_retry import student_sif_queryset_delete_retry, student_sif_record_update_or_create_retry


def normalize_application_id(val) -> str:
    """Normalize merit / ACPC application number for matching (incl. scientific notation)."""
    s = normalize_enrollment(val)  # spaces, .0, scientific notation
    return s.casefold() if s else ''


def _institute_semester_sort_key(student: Student) -> tuple:
    sem = getattr(student.department, 'institute_semester', None) if student.department_id else None
    if not sem:
        return (0, 0)
    return (sem.sort_order, sem.pk)


def _student_identity_tokens(student: Student) -> tuple[str, str]:
    """Return (enrollment_key, application_key) for matching."""
    en = normalize_enrollment(getattr(student, 'enrollment_no', None) or '')
    merit = normalize_application_id(getattr(student, 'merit_number', None) or '')
    return en, merit


def _tokens_match(a_en: str, a_app: str, b_en: str, b_app: str) -> bool:
    """
    True if students are the same person for promotion carry.
    Prefer enrollment; also match application/merit, including app# stored as enrollment.
    """
    if a_en and b_en and a_en.casefold() == b_en.casefold():
        return True
    if a_app and b_app and a_app == b_app:
        return True
    # Sem-1 put application number into enrollment_no; Sem-2 has real enrollment + merit.
    if a_app and b_en and a_app == b_en.casefold():
        return True
    if b_app and a_en and b_app == a_en.casefold():
        return True
    return False


def find_sif_donor_for_student(target: Student) -> Student | None:
    """
    Pick another Student (different department) who is the same person and has SIF /
    mentor-call data from an *earlier* academic semester.

    Earlier-only prevents Sem-1 CSV re-upload from pulling SIF back from Sem-2+.
    """
    if not target.department_id:
        return None
    t_en, t_app = _student_identity_tokens(target)
    if not t_en and not t_app:
        return None

    target_key = _institute_semester_sort_key(target)
    candidates = (
        Student.objects.exclude(pk=target.pk)
        .exclude(department_id=target.department_id)
        .select_related('department__institute_semester')
    )
    matches: list[Student] = []
    for s in candidates:
        s_en, s_app = _student_identity_tokens(s)
        if not _tokens_match(t_en, t_app, s_en, s_app):
            continue
        # Only carry forward from an earlier semester (or unknown semester → allow).
        donor_key = _institute_semester_sort_key(s)
        if target_key != (0, 0) and donor_key != (0, 0) and donor_key >= target_key:
            continue
        if not StudentSifRecord.objects.filter(student=s).exists():
            if not RiskStudentMentorLog.objects.filter(student=s).exists():
                continue
        matches.append(s)
    if not matches:
        return None

    matches.sort(key=lambda s: (_institute_semester_sort_key(s), s.pk))
    return matches[0]


# Back-compat alias
find_sif_donor_by_enrollment = find_sif_donor_for_student


def _payload_has_data(payload) -> bool:
    if not isinstance(payload, dict):
        return False
    return any(str(v or '').strip() for v in payload.values())


def _transfer_risk_logs(donor: Student, target: Student) -> int:
    """Re-point mentor-call / risk logs to the new student row. Returns count moved."""
    qs = RiskStudentMentorLog.objects.filter(student=donor)
    n = qs.count()
    if not n:
        return 0
    # Avoid unique-constraint clashes if target already has overlapping rows.
    existing_keys = set(
        RiskStudentMentorLog.objects.filter(student=target).values_list(
            'kind', 'phase', 'week_index', 'subject_name'
        )
    )
    moved = 0
    for log in qs.iterator():
        key = (log.kind, log.phase, log.week_index, log.subject_name or '')
        # Normalize subject blank
        key_alt = (log.kind, log.phase, log.week_index, log.subject_name)
        if key in existing_keys or key_alt in existing_keys:
            continue
        log.student = target
        log.save(update_fields=['student'])
        moved += 1
    return moved


@transaction.atomic
def migrate_sif_by_enrollment_to_new_student(target: Student) -> tuple[int, Student | None]:
    """
    Copy SIF sections from the best matching prior-semester donor to ``target``,
    move risk/mentor-call logs, then remove donor SIF rows so the canonical SIF
    lives on the current department's student.

    Never overwrites a target section that already has saved data.

    Returns (number of SIF section rows written on target, donor or None).
    """
    donor = find_sif_donor_for_student(target)
    if not donor or donor.pk == target.pk:
        return 0, None

    records = list(StudentSifRecord.objects.filter(student=donor))
    n = 0
    for rec in records:
        existing = StudentSifRecord.objects.filter(
            student=target, section_key=rec.section_key
        ).first()
        if existing and _payload_has_data(existing.payload):
            continue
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

    _transfer_risk_logs(donor, target)

    # Propagate enrollment onto donor for audit trail if they only had application #.
    t_en = normalize_enrollment(target.enrollment_no or '')
    if t_en and not normalize_enrollment(donor.enrollment_no or ''):
        donor.enrollment_no = target.enrollment_no
        donor.save(update_fields=['enrollment_no'])

    # If target lacks merit but donor has application #, copy it for future matching.
    if not (target.merit_number or '').strip() and (donor.merit_number or '').strip():
        target.merit_number = donor.merit_number
        target.save(update_fields=['merit_number'])

    if records:
        student_sif_queryset_delete_retry(StudentSifRecord.objects.filter(student=donor))
    return n, donor
