"""Student portal: read-only full SIF (page navigator) and mentorship details."""

from __future__ import annotations

import re

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse
from django.shortcuts import redirect, render
from django.urls import reverse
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
    if not getattr(dept, 'student_show_sif', False):
        return False
    if faculty_sif_enabled_for_department(dept):
        return True
    if _student_record_has_sif_payload(student):
        return True
    draft = find_admission_draft(dept, student.merit_number or '')
    return bool(draft and draft.is_approved)


def student_dept_flag(student: Student | None, attr: str, default: bool = False) -> bool:
    dept = getattr(student, 'department', None) if student else None
    if not dept:
        return False
    return bool(getattr(dept, attr, default))


def student_portal_nav_flags(student: Student | None) -> dict[str, bool]:
    """Sidebar / dashboard visibility for student portal tools."""
    dept = getattr(student, 'department', None) if student else None
    has_mentor = bool(student and getattr(student, 'mentor_id', None))
    return {
        'show_attendance_analytics': bool(
            dept and getattr(dept, 'student_show_attendance_analytics', False)
        ),
        'show_sif': student_portal_sif_available(student),
        'show_mentorship': bool(
            has_mentor and dept and getattr(dept, 'student_show_mentorship', False)
        ),
        'show_friends': bool(dept and getattr(dept, 'student_show_friends_details', False)),
        'show_hostel': bool(dept and getattr(dept, 'student_show_hostel_details', False)),
        'show_scholarship': bool(dept and getattr(dept, 'student_show_scholarship_details', False)),
        'show_cocurricular': bool(dept and getattr(dept, 'student_show_cocurricular_details', False)),
    }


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
    if not student_dept_flag(student, 'student_show_mentorship', False):
        messages.info(request, 'Mentorship is not enabled for your department.')
        return redirect('core:student_dashboard')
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


def _student_friends_details_allowed(student: Student) -> bool:
    return student_dept_flag(student, 'student_show_friends_details', False)


@student_login_required
def student_friends_details(request):
    """Semester-wise friends circle editor; saves into SIF page 40."""
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    student = _student_for_request(request)
    if not student:
        messages.error(request, 'No student profile linked to this login.')
        return redirect('accounts:role_redirect')
    if not _student_friends_details_allowed(student):
        messages.info(request, 'Friends Details is not enabled for your department.')
        return redirect('core:student_dashboard')

    from core.student_friends_details import (
        all_semesters_friends_form,
        load_friends_payload,
        lookup_friend_by_enrollment,
        save_friends_semester,
    )

    if request.method == 'POST':
        try:
            sem_num = int(request.POST.get('semester') or '0')
        except (TypeError, ValueError):
            sem_num = 0
        if sem_num < 1 or sem_num > 8:
            messages.error(request, 'Choose a valid semester (1–8).')
            return redirect('core:student_friends_details')

        def _friend_block(idx: int) -> dict:
            enroll = (request.POST.get(f'enroll{idx}') or '').strip()
            name = (request.POST.get(f'name{idx}') or '').strip()
            mob = (request.POST.get(f'mob{idx}') or '').strip()
            cpi = (request.POST.get(f'cpi{idx}') or '').strip()
            photo = (request.POST.get(f'photo{idx}') or '').strip()
            clear_photo = request.POST.get(f'clear_photo{idx}') == '1'
            # Auto-fill missing fields from enrollment when saving
            if enroll and (not name or not mob or (not photo and not clear_photo)):
                found = lookup_friend_by_enrollment(enroll, exclude_student_id=student.id)
                if found:
                    name = name or found.get('name') or ''
                    mob = mob or found.get('mobile') or ''
                    if not photo and not clear_photo:
                        photo = found.get('photo') or ''
            if clear_photo:
                photo = ''
            # Cap stored photo size
            if photo.startswith('data:image/') and len(photo) > 180_000:
                photo = ''
            return {
                f'enroll{idx}': enroll,
                f'name{idx}': name,
                f'mob{idx}': mob,
                f'cpi{idx}': cpi,
                f'photo{idx}': photo,
            }

        friends = {**_friend_block(1), **_friend_block(2)}
        save_friends_semester(student, sem_num, friends)
        messages.success(
            request,
            f'Semester {sem_num} friends details saved. They now appear on your SIF Friends’ Circle page.',
        )
        return redirect(f"{reverse('core:student_friends_details')}#sem-{sem_num}")

    payload = load_friends_payload(student)
    semesters = all_semesters_friends_form(payload)
    return render(
        request,
        'core/student/friends_details.html',
        {
            'student': student,
            'semesters': semesters,
            'lookup_url': reverse('core:student_friends_lookup'),
        },
    )


@student_login_required
def student_friends_lookup(request):
    """AJAX: enrollment → name, mobile, photo."""
    from django.http import JsonResponse

    from core.student_friends_details import lookup_friend_by_enrollment

    if not user_can_student(request):
        return JsonResponse({'ok': False, 'error': 'Access denied.'}, status=403)
    student = _student_for_request(request)
    if not student:
        return JsonResponse({'ok': False, 'error': 'No student profile.'}, status=403)
    if not _student_friends_details_allowed(student):
        return JsonResponse({'ok': False, 'error': 'Not enabled.'}, status=403)
    enroll = (request.GET.get('enrollment') or request.POST.get('enrollment') or '').strip()
    found = lookup_friend_by_enrollment(enroll, exclude_student_id=student.id)
    if not found:
        return JsonResponse({'ok': False, 'error': 'No student found for that enrollment number.'})
    return JsonResponse(found)


@student_login_required
def student_hostel_details(request):
    """Semester-wise hostel / PG editor; saves into SIF page 34."""
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    student = _student_for_request(request)
    if not student:
        messages.error(request, 'No student profile linked to this login.')
        return redirect('accounts:role_redirect')
    if not student_dept_flag(student, 'student_show_hostel_details', False):
        messages.info(request, 'Hostel Details is not enabled for your department.')
        return redirect('core:student_dashboard')

    from core.student_hostel_details import (
        HOSTEL_FIELD_KEYS,
        all_semesters_hostel_form,
        load_hostel_payload,
        save_hostel_semester,
    )

    if request.method == 'POST':
        try:
            sem_num = int(request.POST.get('semester') or '0')
        except (TypeError, ValueError):
            sem_num = 0
        if sem_num < 1 or sem_num > 8:
            messages.error(request, 'Choose a valid semester (1–8).')
            return redirect('core:student_hostel_details')
        hostel = {k: (request.POST.get(k) or '').strip() for k in HOSTEL_FIELD_KEYS}
        save_hostel_semester(student, sem_num, hostel)
        messages.success(
            request,
            f'Semester {sem_num} hostel / PG details saved. They now appear on SIF page 34 Hostel Data D.',
        )
        return redirect(f"{reverse('core:student_hostel_details')}#sem-{sem_num}")

    payload = load_hostel_payload(student)
    return render(
        request,
        'core/student/hostel_details.html',
        {
            'student': student,
            'semesters': all_semesters_hostel_form(payload),
        },
    )


@student_login_required
def student_scholarship_details(request):
    """Semester-wise scholarship editor; Sem 1–4 → SIF 36, Sem 5–8 → SIF 37."""
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    student = _student_for_request(request)
    if not student:
        messages.error(request, 'No student profile linked to this login.')
        return redirect('accounts:role_redirect')
    if not student_dept_flag(student, 'student_show_scholarship_details', False):
        messages.info(request, 'Scholarship Details is not enabled for your department.')
        return redirect('core:student_dashboard')

    from core.student_scholarship_details import (
        SCHOLARSHIP_FIELD_KEYS,
        all_semesters_scholarship_form,
        save_scholarship_semester,
    )

    if request.method == 'POST':
        try:
            sem_num = int(request.POST.get('semester') or '0')
        except (TypeError, ValueError):
            sem_num = 0
        if sem_num < 1 or sem_num > 8:
            messages.error(request, 'Choose a valid semester (1–8).')
            return redirect('core:student_scholarship_details')
        sch = {k: (request.POST.get(k) or '').strip() for k in SCHOLARSHIP_FIELD_KEYS}
        save_scholarship_semester(student, sem_num, sch)
        page = '36 SCHOLARSHIP L' if sem_num <= 4 else '37 SCHOLARSHIP R'
        messages.success(
            request,
            f'Semester {sem_num} scholarship details saved. They now appear on SIF {page}.',
        )
        return redirect(f"{reverse('core:student_scholarship_details')}#sem-{sem_num}")

    return render(
        request,
        'core/student/scholarship_details.html',
        {
            'student': student,
            'semesters': all_semesters_scholarship_form(student),
        },
    )


@student_login_required
def student_cocurricular_details(request):
    """Semester-wise co-curricular editor; saves into SIF page 35."""
    if not user_can_student(request):
        return redirect('accounts:role_redirect')
    student = _student_for_request(request)
    if not student:
        messages.error(request, 'No student profile linked to this login.')
        return redirect('accounts:role_redirect')
    if not student_dept_flag(student, 'student_show_cocurricular_details', False):
        messages.info(request, 'Co-curricular Activities is not enabled for your department.')
        return redirect('core:student_dashboard')

    from core.student_cocurricular_details import (
        COCURR_FIELD_KEYS,
        all_semesters_cocurricular_form,
        load_cocurricular_payload,
        save_cocurricular_semester,
    )

    if request.method == 'POST':
        try:
            sem_num = int(request.POST.get('semester') or '0')
        except (TypeError, ValueError):
            sem_num = 0
        if sem_num < 1 or sem_num > 8:
            messages.error(request, 'Choose a valid semester (1–8).')
            return redirect('core:student_cocurricular_details')
        cocurr = {k: (request.POST.get(k) or '').strip() for k in COCURR_FIELD_KEYS}
        save_cocurricular_semester(student, sem_num, cocurr)
        messages.success(
            request,
            f'Semester {sem_num} co-curricular details saved. They now appear on SIF page 35 CO-CURRICULAR R.',
        )
        return redirect(f"{reverse('core:student_cocurricular_details')}#sem-{sem_num}")

    payload = load_cocurricular_payload(student)
    return render(
        request,
        'core/student/cocurricular_details.html',
        {
            'student': student,
            'semesters': all_semesters_cocurricular_form(payload),
        },
    )
