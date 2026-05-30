"""Shared SIF page unlock password resolution (institute default + optional semester/department overrides)."""

from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from core.models import AdmissionSifDraft, AdmissionYear, Department


def institute_sif_unlock_password_hash() -> str:
    from core.models import InstituteSifUnlockSetting

    return (InstituteSifUnlockSetting.get_singleton().unlock_password_hash or '').strip()


def _semester_unlock_hash(sem) -> str:
    if not sem:
        return ''
    return (getattr(sem, 'sif_page_unlock_password_hash', None) or '').strip()


def effective_semester_unlock_password_hash(sem) -> str:
    """Semester override if set, otherwise institute-wide default."""
    h = _semester_unlock_hash(sem)
    if h:
        return h
    return institute_sif_unlock_password_hash()


def sif_unlock_password_hash_for_department(dept: Department | None) -> str:
    """Department override → semester override → institute default."""
    if not dept:
        return institute_sif_unlock_password_hash()
    h = (getattr(dept, 'sif_page_unlock_password_hash', None) or '').strip()
    if h:
        return h
    sem = getattr(dept, 'institute_semester', None)
    if sem is None and getattr(dept, 'institute_semester_id', None):
        from core.models import InstituteSemester

        sem = InstituteSemester.objects.filter(pk=dept.institute_semester_id).first()
    return effective_semester_unlock_password_hash(sem)


def sif_unlock_password_hash_for_admission_intake(admission_year: AdmissionYear | None) -> str:
    """Uses approved draft department/semester chain, else institute default."""
    if not admission_year:
        return institute_sif_unlock_password_hash()
    from core.models import AdmissionSifDraft

    d = (
        AdmissionSifDraft.objects.filter(admission_year=admission_year, is_approved=True)
        .select_related('department', 'department__institute_semester', 'institute_semester')
        .order_by('-approved_at', '-pk')
        .first()
    )
    if d:
        h = sif_unlock_password_hash_for_admission_draft(d)
        if h:
            return h
    return institute_sif_unlock_password_hash()


def sif_unlock_password_hash_for_admission_draft(
    draft: AdmissionSifDraft | None,
    *,
    skip_intake: bool = False,
) -> str:
    if not draft:
        return institute_sif_unlock_password_hash()
    if getattr(draft, 'department_id', None):
        return sif_unlock_password_hash_for_department(draft.department)
    if getattr(draft, 'institute_semester_id', None):
        sem = getattr(draft, 'institute_semester', None)
        if sem is None:
            from core.models import InstituteSemester

            sem = InstituteSemester.objects.filter(pk=draft.institute_semester_id).first()
        return effective_semester_unlock_password_hash(sem)
    return institute_sif_unlock_password_hash()
