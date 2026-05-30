"""Shared SIF page unlock password resolution (semester default + optional department override)."""

from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from core.models import AdmissionSifDraft, AdmissionYear, Department


def sif_unlock_password_hash_for_department(dept: Department | None) -> str:
    """Department-specific hash if set, otherwise the institute semester default."""
    if not dept:
        return ''
    h = (getattr(dept, 'sif_page_unlock_password_hash', None) or '').strip()
    if h:
        return h
    sem = getattr(dept, 'institute_semester', None)
    if sem is None and getattr(dept, 'institute_semester_id', None):
        from core.models import InstituteSemester

        sem = InstituteSemester.objects.filter(pk=dept.institute_semester_id).first()
    if sem:
        return (getattr(sem, 'sif_page_unlock_password_hash', None) or '').strip()
    return ''


def _semester_unlock_hash(sem) -> str:
    if not sem:
        return ''
    return (getattr(sem, 'sif_page_unlock_password_hash', None) or '').strip()


def sif_unlock_password_hash_for_admission_intake(admission_year: AdmissionYear | None) -> str:
    """
    Password for admission portal lock/unlock.
    Order: intake-only hash → intake.linked semester → latest approved draft’s dept/semester.
    """
    if not admission_year:
        return ''
    intake_hash = (getattr(admission_year, 'sif_page_unlock_password_hash', None) or '').strip()
    if intake_hash:
        return intake_hash
    sem = getattr(admission_year, 'institute_semester', None)
    if sem is None and getattr(admission_year, 'institute_semester_id', None):
        from core.models import InstituteSemester

        sem = InstituteSemester.objects.filter(pk=admission_year.institute_semester_id).first()
    h = _semester_unlock_hash(sem)
    if h:
        return h
    from core.models import AdmissionSifDraft

    d = (
        AdmissionSifDraft.objects.filter(admission_year=admission_year, is_approved=True)
        .exclude(institute_semester_id__isnull=True)
        .select_related('department', 'department__institute_semester', 'institute_semester')
        .order_by('-approved_at', '-pk')
        .first()
    )
    if d:
        return sif_unlock_password_hash_for_admission_draft(d, skip_intake=True)
    return ''


def sif_unlock_password_hash_for_admission_draft(
    draft: AdmissionSifDraft | None,
    *,
    skip_intake: bool = False,
) -> str:
    if not draft:
        return ''
    if getattr(draft, 'department_id', None):
        return sif_unlock_password_hash_for_department(draft.department)
    if getattr(draft, 'institute_semester_id', None):
        sem = getattr(draft, 'institute_semester', None)
        if sem is None:
            from core.models import InstituteSemester

            sem = InstituteSemester.objects.filter(pk=draft.institute_semester_id).first()
        h = _semester_unlock_hash(sem)
        if h:
            return h
    if not skip_intake and getattr(draft, 'admission_year_id', None):
        ay = getattr(draft, 'admission_year', None)
        if ay is None:
            from core.models import AdmissionYear

            ay = AdmissionYear.objects.filter(pk=draft.admission_year_id).first()
        if ay:
            intake_hash = (getattr(ay, 'sif_page_unlock_password_hash', None) or '').strip()
            if intake_hash:
                return intake_hash
            sem = getattr(ay, 'institute_semester', None)
            if sem is None and getattr(ay, 'institute_semester_id', None):
                from core.models import InstituteSemester

                sem = InstituteSemester.objects.filter(pk=ay.institute_semester_id).first()
            return _semester_unlock_hash(sem)
    return ''
