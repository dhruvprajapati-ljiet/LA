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


def sif_unlock_password_hash_for_admission_draft(draft: AdmissionSifDraft | None) -> str:
    if not draft:
        return ''
    if getattr(draft, 'department_id', None):
        return sif_unlock_password_hash_for_department(draft.department)
    if getattr(draft, 'institute_semester_id', None) and getattr(draft, 'institute_semester', None):
        return (draft.institute_semester.sif_page_unlock_password_hash or '').strip()
    return ''


def sif_unlock_password_hash_for_admission_intake(admission_year: AdmissionYear | None) -> str:
    """Uses the latest approved draft with a semester to resolve semester/dept unlock hash."""
    from core.models import AdmissionSifDraft

    if not admission_year:
        return ''
    d = (
        AdmissionSifDraft.objects.filter(admission_year=admission_year, is_approved=True)
        .exclude(institute_semester_id__isnull=True)
        .select_related('department', 'department__institute_semester', 'institute_semester')
        .order_by('-approved_at', '-pk')
        .first()
    )
    if not d:
        return ''
    return sif_unlock_password_hash_for_admission_draft(d)
