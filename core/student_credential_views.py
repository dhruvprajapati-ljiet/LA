"""Admin + faculty views for student login credentials (enrollment username, 4-digit PIN)."""
from __future__ import annotations

import csv
import os
import re
from datetime import datetime

from django.conf import settings
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db.models import Q
from django.http import Http404
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.views.decorators.http import require_POST

from core.faculty_scope import faculty_ids_equivalent_for_portal, get_faculty_working_department
from core.models import Batch, Student
from core.student_credentials import (
    _ordered_students,
    credential_row,
    generate_for_students,
    has_enrollment,
    set_student_password,
    students_ready_to_generate,
)
from core.views import (
    _faculty_portal_guard_redirect,
    get_admin_department,
    get_faculty_user,
    user_can_admin,
    user_can_faculty,
)


def _write_cred_csv(dept_name: str, rows: list[dict]) -> str:
    cred_dir = os.path.join(settings.MEDIA_ROOT, 'credentials')
    os.makedirs(cred_dir, exist_ok=True)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    safe_dept = re.sub(r'[^\w\-]', '_', dept_name or 'dept')[:50]
    filename = f'student_credentials_{safe_dept}_{timestamp}.csv'
    filepath = os.path.join(cred_dir, filename)
    fields = [
        'department', 'batch', 'roll_no', 'enrollment_no', 'name',
        'username', 'password', 'email', 'status', 'note',
    ]
    with open(filepath, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction='ignore')
        w.writeheader()
        w.writerows(rows)
    return filename


def _admin_student_qs(dept, batch_id=None):
    qs = Student.objects.filter(department=dept)
    if batch_id:
        qs = qs.filter(batch_id=batch_id)
    return qs


def _faculty_mentee_qs(faculty, dept):
    m_ids = list(faculty_ids_equivalent_for_portal(faculty))
    return Student.objects.filter(mentor_id__in=m_ids, department=dept)


def _is_faculty_cred_page(request) -> bool:
    name = getattr(request.resolver_match, 'url_name', '') or ''
    return name.startswith('faculty_student_credentials')


def _list_redirect(request):
    if _is_faculty_cred_page(request) or (
        user_can_faculty(request) and not user_can_admin(request)
    ):
        return redirect('core:faculty_student_credentials')
    return redirect('core:admin_student_credentials')


@login_required
def student_generate_credentials(request):
    """Generate student logins for a selected batch or all batches. Skips no-enrollment."""
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')

    batches = list(Batch.objects.filter(department=dept).order_by('name'))
    selected_batch_id = (request.POST.get('batch_id') or request.GET.get('batch_id') or '').strip()
    selected_batch = None
    if selected_batch_id:
        selected_batch = next((b for b in batches if str(b.pk) == selected_batch_id), None)

    qs = _admin_student_qs(dept, selected_batch.pk if selected_batch else None)
    total = qs.count()
    no_enroll = qs.filter(Q(enrollment_no='') | Q(enrollment_no__isnull=True)).count()
    ready = students_ready_to_generate(qs)
    ready_count = len(ready)
    with_login = max(0, total - no_enroll - ready_count)

    if request.method == 'POST':
        action = (request.POST.get('action') or 'generate').strip()
        if action == 'generate_pending':
            targets = students_ready_to_generate(_admin_student_qs(dept))
            label = 'pending students (all batches)'
        else:
            targets = ready
            label = f'batch {selected_batch.name}' if selected_batch else 'all batches'
        if not targets:
            messages.warning(
                request,
                'No students ready to generate. Students without enrollment stay pending; others already have a login.',
            )
            url = reverse('core:student_generate_credentials')
            if selected_batch:
                url += f'?batch_id={selected_batch.pk}'
            return redirect(url)

        rows, skipped = generate_for_students(targets)
        extra = f' · {len(skipped)} skipped (no enrollment or username clash).' if skipped else ''
        if rows:
            filename = _write_cred_csv(dept.name, rows)
            request.session['credentials_filename'] = filename
            request.session['credentials_count'] = len(rows)
            request.session['credentials_type'] = 'student'
            messages.success(
                request,
                f'Credentials generated for {len(rows)} student(s) ({label}). '
                f'Username = enrollment number.{extra}',
            )
            return redirect('core:credentials_result')
        messages.warning(request, f'Nothing generated.{extra}')
        return redirect('core:student_generate_credentials')

    return render(
        request,
        'core/admin/student_generate_credentials.html',
        {
            'department': dept,
            'batches': batches,
            'selected_batch_id': str(selected_batch.pk) if selected_batch else '',
            'students_total': total,
            'students_pending_no_enroll': no_enroll,
            'students_ready': ready_count,
            'students_with_login': with_login,
        },
    )


def _scoped_student_or_404(request, pk: int) -> Student:
    student = get_object_or_404(
        Student.objects.select_related('user', 'batch', 'department', 'mentor'),
        pk=pk,
    )
    if _is_faculty_cred_page(request) or (user_can_faculty(request) and not user_can_admin(request)):
        faculty = get_faculty_user(request)
        dept = get_faculty_working_department(request) if faculty else None
        if not faculty or not dept or student.department_id != dept.id:
            raise Http404()
        m_ids = faculty_ids_equivalent_for_portal(faculty)
        if student.mentor_id not in m_ids:
            raise Http404()
        return student
    if user_can_admin(request):
        dept = get_admin_department(request)
        if dept and student.department_id == dept.id:
            return student
        raise Http404()
    raise Http404()


def _credentials_list_context(request, *, faculty_mode: bool):
    q = (request.GET.get('q') or '').strip()
    batch_id = (request.GET.get('batch') or '').strip()
    if faculty_mode:
        faculty = get_faculty_user(request)
        dept = get_faculty_working_department(request) if faculty else None
        qs = _faculty_mentee_qs(faculty, dept) if faculty and dept else Student.objects.none()
        batches = (
            Batch.objects.filter(
                department=dept,
                pk__in=qs.values_list('batch_id', flat=True).distinct(),
            ).order_by('name')
            if dept
            else []
        )
        back_url = reverse('core:faculty_dashboard')
        generate_url = reverse('core:faculty_student_credentials')
        change_url = reverse('core:faculty_student_credentials_change')
        gen_one_url = reverse('core:faculty_student_credentials_generate_one')
        list_url_name = 'faculty_student_credentials'
    else:
        faculty = None
        dept = get_admin_department(request)
        qs = _admin_student_qs(dept) if dept else Student.objects.none()
        batches = Batch.objects.filter(department=dept).order_by('name') if dept else []
        back_url = reverse('core:student_list')
        generate_url = reverse('core:student_generate_credentials')
        change_url = reverse('core:admin_student_credentials_change')
        gen_one_url = reverse('core:admin_student_credentials_generate_one')
        list_url_name = 'admin_student_credentials'

    if batch_id:
        qs = qs.filter(batch_id=batch_id)
    if q:
        qs = qs.filter(
            Q(name__icontains=q)
            | Q(roll_no__icontains=q)
            | Q(enrollment_no__icontains=q)
            | Q(user__username__icontains=q)
        )
    students = list(_ordered_students(qs))
    rows = [credential_row(s) for s in students]
    pending_ready = [r for r in rows if r['pending'] and has_enrollment(r['student'])]
    no_enroll = [r for r in rows if not has_enrollment(r['student'])]
    return {
        'department': dept,
        'faculty': faculty,
        'faculty_mode': faculty_mode,
        'batches': batches,
        'selected_batch_id': batch_id,
        'search_q': q,
        'rows': rows,
        'pending_ready_count': len(pending_ready),
        'pending_no_enroll_count': len(no_enroll),
        'back_url': back_url,
        'generate_url': generate_url,
        'change_url': change_url,
        'gen_one_url': gen_one_url,
        'list_url_name': list_url_name,
    }


@login_required
def admin_student_credentials(request):
    if not user_can_admin(request):
        return redirect('accounts:role_redirect')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first from Dashboard.')
        return redirect('core:admin_dashboard')
    ctx = _credentials_list_context(request, faculty_mode=False)
    if request.method == 'POST' and request.POST.get('action') == 'generate_pending':
        ready = [r['student'] for r in ctx['rows'] if r['pending'] and has_enrollment(r['student'])]
        rows, skipped = generate_for_students(ready)
        extra = f' · {len(skipped)} skipped.' if skipped else ''
        if rows:
            filename = _write_cred_csv(dept.name, rows)
            request.session['credentials_filename'] = filename
            request.session['credentials_count'] = len(rows)
            request.session['credentials_type'] = 'student'
            messages.success(request, f'Generated credentials for {len(rows)} pending student(s).{extra}')
            return redirect('core:credentials_result')
        messages.warning(request, 'No pending students with enrollment to generate.')
        return redirect('core:admin_student_credentials')
    return render(request, 'core/admin/student_credentials.html', ctx)


@login_required
def faculty_student_credentials(request):
    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    faculty = get_faculty_user(request)
    if not faculty:
        return redirect('accounts:logout')
    dept = get_faculty_working_department(request)
    if not dept:
        messages.error(request, 'No department context. Use the header switcher or contact admin.')
        return redirect('core:faculty_dashboard')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_student_credentials')
    if blocked:
        return blocked
    ctx = _credentials_list_context(request, faculty_mode=True)
    if request.method == 'POST' and request.POST.get('action') == 'generate_pending':
        ready = [r['student'] for r in ctx['rows'] if r['pending'] and has_enrollment(r['student'])]
        rows, skipped = generate_for_students(ready)
        extra = f' · {len(skipped)} skipped.' if skipped else ''
        if rows:
            messages.success(request, f'Generated credentials for {len(rows)} pending mentee(s).{extra}')
        else:
            messages.warning(request, 'No pending mentees with enrollment to generate.')
        return redirect('core:faculty_student_credentials')
    return render(request, 'core/admin/student_credentials.html', ctx)


@login_required
@require_POST
def student_credentials_change_password(request):
    if not (user_can_admin(request) or user_can_faculty(request)):
        return redirect('accounts:role_redirect')
    if _is_faculty_cred_page(request) or (user_can_faculty(request) and not user_can_admin(request)):
        blocked = _faculty_portal_guard_redirect(request, 'faculty_student_credentials')
        if blocked:
            return blocked
    pk = request.POST.get('student_id')
    pin = request.POST.get('new_password') or ''
    try:
        student = _scoped_student_or_404(request, int(pk))
        set_student_password(student, pin)
        messages.success(request, f'Password updated for {student.name} (roll {student.roll_no}).')
    except (TypeError, ValueError) as e:
        messages.error(request, str(e) if str(e) else 'Invalid request.')
    except Http404:
        messages.error(request, 'Student not found in your scope.')
    return _list_redirect(request)


@login_required
@require_POST
def student_credentials_generate_one(request):
    if not (user_can_admin(request) or user_can_faculty(request)):
        return redirect('accounts:role_redirect')
    if _is_faculty_cred_page(request) or (user_can_faculty(request) and not user_can_admin(request)):
        blocked = _faculty_portal_guard_redirect(request, 'faculty_student_credentials')
        if blocked:
            return blocked
    pk = request.POST.get('student_id')
    try:
        student = _scoped_student_or_404(request, int(pk))
        if not has_enrollment(student):
            messages.warning(request, f'{student.name} has no enrollment number yet (pending).')
            return _list_redirect(request)
        rows, skipped = generate_for_students([student])
        if rows:
            r = rows[0]
            messages.success(
                request,
                f'Login created for {student.name}: username {r["username"]}, password {r["password"]}.',
            )
        else:
            reason = skipped[0]['reason'] if skipped else 'already has login'
            messages.warning(request, f'Could not generate: {reason}.')
    except (TypeError, ValueError) as e:
        messages.error(request, str(e) if str(e) else 'Invalid request.')
    except Http404:
        messages.error(request, 'Student not found in your scope.')
    return _list_redirect(request)
