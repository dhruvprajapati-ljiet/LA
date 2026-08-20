"""
Build admission-style Excel export rows from enrolled students' live SIF data.

Pages 1–4 come from ``StudentSifRecord`` (mentor/admin edits show immediately).
Page 6 (extra information) is merged from the linked ``AdmissionSifDraft`` when present
(admission page 6 is not stored on student SIF records).
"""
from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from datetime import datetime

from django.db.models import Max
from django.db.models.functions import Lower

from core.admission_extra_page6 import ADMISSION_EXTRA_PAGE6_KEY
from core.admission_sif_excel_export import ADMISSION_SIF_EXPORT_SECTION_KEYS
from core.models import AdmissionSifDraft, Student, StudentSifRecord


@dataclass
class StudentSifExportRow:
    """Duck-typed like AdmissionSifDraft for shared Excel builders."""

    merit_number: str
    student_name: str
    faculty_name: str
    created_at: datetime | None
    payloads: dict


def _mentor_display_name(student: Student) -> str:
    mentor = getattr(student, 'mentor', None)
    if not mentor:
        return ''
    return (
        str(getattr(mentor, 'full_name', None) or '').strip()
        or str(getattr(mentor, 'short_name', None) or '').strip()
    )


def _page6_from_draft_payloads(raw_pl) -> dict:
    if not isinstance(raw_pl, dict):
        return {}
    p6 = raw_pl.get(ADMISSION_EXTRA_PAGE6_KEY)
    return dict(p6) if isinstance(p6, dict) else {}


def _drafts_page6_by_student_id(students: Sequence[Student]) -> dict[int, dict]:
    """Map student id → page-6 payload (prefer linked draft, else merit match)."""
    if not students:
        return {}
    ids = [s.id for s in students]
    out: dict[int, dict] = {}

    linked = (
        AdmissionSifDraft.objects.filter(linked_student_id__in=ids)
        .order_by('-updated_at')
        .only('linked_student_id', 'payloads', 'updated_at')
    )
    for d in linked:
        sid = d.linked_student_id
        if sid and sid not in out:
            out[sid] = _page6_from_draft_payloads(d.payloads)

    missing = [s for s in students if s.id not in out]
    merit_keys = {
        (s.merit_number or '').strip().lower()
        for s in missing
        if (s.merit_number or '').strip()
    }
    if not merit_keys:
        return out

    by_merit: dict[str, dict] = {}
    for d in (
        AdmissionSifDraft.objects.annotate(merit_l=Lower('merit_number'))
        .filter(merit_l__in=list(merit_keys))
        .order_by('-updated_at')
        .only('merit_number', 'payloads', 'updated_at')
    ):
        key = (d.merit_number or '').strip().lower()
        if key and key not in by_merit:
            by_merit[key] = _page6_from_draft_payloads(d.payloads)

    for s in missing:
        key = (s.merit_number or '').strip().lower()
        if key and key in by_merit:
            out[s.id] = by_merit[key]
    return out


def build_student_sif_export_rows(students: Iterable[Student]) -> list[StudentSifExportRow]:
    """
    Assemble export rows in the same order as ``students``.

    Live pages 1–4 from StudentSifRecord; page 6 from admission draft when available.
    """
    students_list = list(students)
    if not students_list:
        return []

    ids = [s.id for s in students_list]
    section_payloads: dict[int, dict[str, dict]] = defaultdict(dict)
    latest_at: dict[int, datetime] = {}

    for rec in StudentSifRecord.objects.filter(
        student_id__in=ids,
        section_key__in=ADMISSION_SIF_EXPORT_SECTION_KEYS,
    ).only('student_id', 'section_key', 'payload', 'updated_at'):
        pl = rec.payload if isinstance(rec.payload, dict) else {}
        section_payloads[rec.student_id][rec.section_key] = dict(pl)
        prev = latest_at.get(rec.student_id)
        if prev is None or (rec.updated_at and rec.updated_at > prev):
            latest_at[rec.student_id] = rec.updated_at

    page6_by_id = _drafts_page6_by_student_id(students_list)

    rows: list[StudentSifExportRow] = []
    for stu in students_list:
        payloads: dict = {}
        for sk in ADMISSION_SIF_EXPORT_SECTION_KEYS:
            sec = section_payloads.get(stu.id, {}).get(sk)
            if isinstance(sec, dict) and sec:
                payloads[sk] = sec
        p6 = page6_by_id.get(stu.id)
        if p6:
            payloads[ADMISSION_EXTRA_PAGE6_KEY] = p6

        merit = (stu.merit_number or '').strip() or (stu.enrollment_no or '').strip()
        rows.append(
            StudentSifExportRow(
                merit_number=merit,
                student_name=(stu.name or '').strip(),
                faculty_name=_mentor_display_name(stu),
                created_at=latest_at.get(stu.id),
                payloads=payloads,
            )
        )
    return rows


def student_sif_export_cache_stamp(student_ids: Sequence[int]) -> int:
    """Unix timestamp of latest SIF / linked-draft update for cache invalidation."""
    if not student_ids:
        return 0
    sif_last = (
        StudentSifRecord.objects.filter(student_id__in=student_ids)
        .aggregate(last=Max('updated_at'))
        .get('last')
    )
    draft_last = (
        AdmissionSifDraft.objects.filter(linked_student_id__in=student_ids)
        .aggregate(last=Max('updated_at'))
        .get('last')
    )
    candidates = [t for t in (sif_last, draft_last) if t is not None]
    if not candidates:
        return 0
    return int(max(candidates).timestamp())
