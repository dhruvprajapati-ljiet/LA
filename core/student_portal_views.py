"""Student portal: read-only full SIF (page navigator) and mentorship details."""

from __future__ import annotations

import re

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse
from django.shortcuts import redirect, render
from django.utils.text import slugify

from core.admission_views import copy_admission_draft_to_student, find_admission_draft
from core.faculty_profile_views import _faculty_profile_photo_context
from core.models import Student, StudentSifRecord
from core.sif_pdf import build_sif_full_pdf_bytes
from core.views import (
    _sif_student_detail_workspace,
    _sif_student_full_web_view_response,
    faculty_sif_enabled_for_department,
    get_student_user,
    user_can_student,
)

student_login_required = login_required(login_url='accounts:login')


def _student_for_request(request) -> Student | None:
    student = get_student_user(request)
    if not student:
        return None
    return (
        Student.objects.select_related(
            'department',
            'department__institute_semester',
            'mentor',
            'batch',
        )
        .filter(pk=student.pk)
        .first()
    )


def _student_record_has_sif_payload(student: Student) -> bool:
    for rec in StudentSifRecord.objects.filter(student=student).only('section_key', 'payload'):
        payload = rec.payload if isinstance(rec.payload, dict) else {}
        if any(str(v or '').strip() for v in payload.values()):
            return True
    return False


def student_portal_sif_available(student: Student | None) -> bool:
    """True when the logged-in student may open the full read-only SIF workspace."""
    if not student:
        return False
    if not (student.enrollment_no or '').strip():
        return False
    dept = getattr(student, 'department', None)
    if not getattr(student, 'department_id', None):
        return False
    if faculty_sif_enabled_for_department(dept):
        return True
    if _student_record_has_sif_payload(student):
        return True
    draft = find_admission_draft(dept, student.merit_number or '')
    return bool(draft and draft.is_approved)


def _sync_student_sif_from_draft(student: Student) -> None:
    dept = student.department
    if not dept:
        return
    draft = find_admission_draft(dept, student.merit_number or '')
    if draft:
        copy_admission_draft_to_student(student, draft)


def _student_sif_guard(request):
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    student = _student_for_request(request)
    if not student:
        messages.error(request, 'No student profile linked to this login.')
        return redirect('accounts:role_redirect')
    if not student_portal_sif_available(student):
        messages.info(
            request,
            'Your Student Information Form is not available yet. It appears after enrollment is assigned.',
        )
        return redirect('core:student_dashboard')
    dept = student.department
    if not faculty_sif_enabled_for_department(dept):
        messages.error(request, 'SIF is not available for your department period.')
        return redirect('core:student_dashboard')
    _sync_student_sif_from_draft(student)
    return student


def _student_sif_routes() -> dict:
    return {
        'detail': 'core:student_sif_view',
        'list': 'core:student_dashboard',
        'pdf': 'core:student_sif_pdf',
        'view': 'core:student_sif_full_view',
        'no_pk': True,
        'back_label': 'Dashboard',
    }


@student_login_required
def student_sif_view(request):
    """Full SIF page navigator (read-only) — same UI as faculty mentorship SIF."""
    guarded = _student_sif_guard(request)
    if not isinstance(guarded, Student):
        return guarded
    student = guarded
    dept = student.department
    return _sif_student_detail_workspace(
        request,
        student,
        dept,
        save_updated_by=None,
        fetch_faculty=student.mentor,
        routes=_student_sif_routes(),
        read_only=True,
    )


@student_login_required
def student_sif_full_view(request):
    """Complete SIF in browser (read-only), opened from View button."""
    guarded = _student_sif_guard(request)
    if not isinstance(guarded, Student):
        return guarded
    student = guarded
    return _sif_student_full_web_view_response(
        request,
        student=student,
        dept=student.department,
        faculty_for_pdf_ctx=student.mentor,
        detail_route='core:student_sif_view',
        pdf_route='core:student_sif_pdf',
    )


@student_login_required
def student_sif_pdf(request):
    """Print preview only (inline PDF). Download is not offered to students."""
    guarded = _student_sif_guard(request)
    if not isinstance(guarded, Student):
        return guarded
    student = guarded
    inline = (request.GET.get('inline') or '').strip().lower() in ('1', 'true', 'yes', 'inline')
    if not inline:
        messages.info(request, 'Use Print preview to open your SIF for printing.')
        return redirect('core:student_sif_view')

    dept = student.department
    record_map = {
        r.section_key: r
        for r in StudentSifRecord.objects.filter(student=student).only('section_key', 'payload')
    }
    payload_by_key = {
        sk: (dict(rec.payload) if isinstance(rec.payload, dict) else {})
        for sk, rec in record_map.items()
    }
    pdf_bytes, warning = build_sif_full_pdf_bytes(
        student=student,
        dept=dept,
        payload_by_key=payload_by_key,
        faculty=student.mentor,
    )
    if warning:
        messages.warning(request, warning)
    if pdf_bytes is None:
        messages.error(
            request,
            'Could not generate the print preview. Try the View button or contact your department.',
        )
        return redirect('core:student_sif_view')

    roll = re.sub(r'[^\w\-.]+', '_', str(student.roll_no or '').strip() or 'roll')
    name_slug = slugify(student.name or '') or 'student'
    filename = f'SIF_{roll}_{name_slug}.pdf'
    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'inline; filename="{filename}"'
    return response


@student_login_required
def student_mentorship(request):
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    student = _student_for_request(request)
    if not student:
        messages.error(request, 'No student profile linked to this login.')
        return redirect('accounts:role_redirect')
    mentor = getattr(student, 'mentor', None)
    if not mentor:
        messages.info(request, 'No mentor has been assigned to you yet.')
        return redirect('core:student_dashboard')
    _, mentor_profile_photo_url = _faculty_profile_photo_context(mentor)
    return render(
        request,
        'core/student/mentorship.html',
        {
            'student': student,
            'mentor': mentor,
            'mentor_profile_photo_url': mentor_profile_photo_url,
        },
    )
