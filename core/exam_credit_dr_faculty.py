"""Exam Credit DR faculty identity helpers — re-export NT DR helpers."""
from core.nt_dr_faculty import (  # noqa: F401
    dedupe_faculties_by_short_name,
    faculty_ids_by_short_name,
    faculty_merge_key,
    pick_faculty_rep,
)

__all__ = [
    'dedupe_faculties_by_short_name',
    'faculty_ids_by_short_name',
    'faculty_merge_key',
    'pick_faculty_rep',
]
