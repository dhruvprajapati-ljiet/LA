"""Faculty Leave Apply + HOD leave management."""
from __future__ import annotations

import json
from datetime import datetime
from decimal import Decimal, InvalidOperation

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.views.decorators.http import require_POST

from core.leave_apply import (
    HALF_CHOICES,
    LEAVE_TYPES,
    LOAD_CHOICES,
    create_leave_application,
    empty_balances,
    get_or_create_balance,
    normalize_balances,
    normalize_load_lines,
    build_leave_filename,
    update_pending_leave_application,
)
from core.leave_apply_pdf import leave_application_pdf_bytes, leave_application_xlsx_bytes
from core.models import Faculty, FacultyLeaveApplication, FacultyLeaveBalance


def _parse_date(raw):
    raw = (raw or '').strip()
    if not raw:
        return None
    try:
        return datetime.strptime(raw, '%Y-%m-%d').date()
    except ValueError:
        return None


def _parse_days(raw):
    try:
        d = Decimal(str(raw or '').strip() or '0')
    except (InvalidOperation, ValueError):
        return None
    if d <= 0:
        return None
    return d


def _parse_load_lines_from_post(post) -> list[dict]:
    """Read load_date_0 / load_subject_0 / … from POST (multiple +Add load rows)."""
    lines: list[dict] = []
    # Discover indices from any load_* key
    idxs: set[int] = set()
    for key in post.keys():
        for prefix in ('load_date_', 'load_subject_', 'load_semester_', 'load_time_', 'load_staff_'):
            if key.startswith(prefix):
                tail = key[len(prefix) :]
                if tail.isdigit():
                    idxs.add(int(tail))
    for i in sorted(idxs):
        lines.append(
            {
                'date': (post.get(f'load_date_{i}') or '').strip(),
                'subject': (post.get(f'load_subject_{i}') or '').strip(),
                'semester': (post.get(f'load_semester_{i}') or '').strip(),
                'time': (post.get(f'load_time_{i}') or '').strip(),
                'staff': (post.get(f'load_staff_{i}') or '').strip(),
            }
        )
    return lines


def leave_apply_enabled_for_department(dept) -> bool:
    return bool(dept and getattr(dept, 'faculty_show_leave_apply', False))


def can_access_hod_leave(request) -> bool:
    from core.views import get_admin_department, is_hod, is_super_admin, user_can_admin

    if not user_can_admin(request):
        return False
    if is_super_admin(request) or is_hod(request):
        dept = get_admin_department(request)
        return leave_apply_enabled_for_department(dept)
    return False


@login_required
def faculty_leave_apply(request):
    from core.views import (
        _faculty_portal_guard_redirect,
        get_faculty_user,
        get_faculty_working_department,
        user_can_faculty,
    )

    if not user_can_faculty(request):
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_leave_apply')
    if blocked:
        return blocked
    faculty = get_faculty_user(request)
    dept = get_faculty_working_department(request)
    if not faculty or not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:faculty_dashboard')
    if not leave_apply_enabled_for_department(dept):
        messages.error(request, 'Leave Apply is turned off for this department.')
        return redirect('core:faculty_dashboard')

    bal = get_or_create_balance(faculty, dept, user=request.user)
    edit_pk = request.GET.get('edit')
    edit_app = None
    if edit_pk and str(edit_pk).isdigit():
        edit_app = (
            FacultyLeaveApplication.objects.filter(
                pk=int(edit_pk),
                faculty=faculty,
                department=dept,
            )
            .exclude(status=FacultyLeaveApplication.STATUS_CANCELLED)
            .select_related('faculty', 'department')
            .first()
        )
        if not edit_app:
            messages.warning(request, 'That leave application cannot be edited.')
            return redirect('core:faculty_leave_apply')

    if request.method == 'POST':
        action = (request.POST.get('action') or 'apply').strip()
        if action == 'save_profile':
            position = (request.POST.get('position') or '').strip()[:200]
            balances = empty_balances()
            for t in LEAVE_TYPES:
                balances[t] = str(request.POST.get(f'bal_{t}', balances[t]) or '0').strip() or '0'
            bal.position = position
            bal.balances = normalize_balances(balances)
            bal.updated_by = request.user
            bal.save()
            messages.success(request, 'Leave profile (position & balances) saved.')
            return redirect('core:faculty_leave_apply')

        leave_type = (request.POST.get('leave_type') or '').strip()
        from_date = _parse_date(request.POST.get('from_date'))
        to_date = _parse_date(request.POST.get('to_date'))
        apply_date = _parse_date(request.POST.get('apply_date'))
        days = _parse_days(request.POST.get('days'))
        half_label = (request.POST.get('half_label') or '').strip()
        load_category = (request.POST.get('load_category') or 'NO_LOAD').strip()
        reason = (request.POST.get('reason') or '').strip()
        load_lines = _parse_load_lines_from_post(request.POST)
        if not from_date or not to_date or days is None:
            messages.error(request, 'Enter valid from/to dates and days.')
            return redirect('core:faculty_leave_apply')
        if not apply_date:
            messages.error(request, 'Select apply date.')
            return redirect('core:faculty_leave_apply')

        if action == 'update':
            pk_raw = (request.POST.get('edit_pk') or '').strip()
            app = get_object_or_404(
                FacultyLeaveApplication,
                pk=pk_raw,
                faculty=faculty,
                department=dept,
            )
            try:
                update_pending_leave_application(
                    app,
                    leave_type=leave_type,
                    from_date=from_date,
                    to_date=to_date,
                    days=days,
                    half_label=half_label,
                    load_category=load_category,
                    load_lines=load_lines,
                    reason=reason,
                    apply_date=apply_date,
                    user=request.user,
                )
            except ValueError as exc:
                messages.error(request, str(exc))
                return redirect(f"{reverse('core:faculty_leave_apply')}?edit={app.pk}")
            messages.success(
                request,
                f'Leave updated ({app.leave_type}, {app.days} day(s)). Use Download PDF when needed.',
            )
            return redirect('core:faculty_leave_apply')

        # apply leave (does NOT auto-download PDF; no HOD acceptance required)
        try:
            app = create_leave_application(
                faculty=faculty,
                department=dept,
                leave_type=leave_type,
                from_date=from_date,
                to_date=to_date,
                days=days,
                half_label=half_label,
                load_category=load_category,
                load_lines=load_lines,
                reason=reason,
                apply_date=apply_date,
                user=request.user,
            )
        except ValueError as exc:
            messages.error(request, str(exc))
            return redirect('core:faculty_leave_apply')
        messages.success(
            request,
            f'Leave applied ({app.leave_type}, {app.days} day(s)). Use Download PDF when needed.',
        )
        return redirect('core:faculty_leave_apply')

    apps = list(
        FacultyLeaveApplication.objects.filter(faculty=faculty, department=dept)
        .select_related('faculty', 'department')[:50]
    )
    bal_norm = normalize_balances(bal.balances)
    balance_rows = [(t, bal_norm.get(t, '0')) for t in LEAVE_TYPES]
    edit_load_lines = normalize_load_lines(edit_app.load_lines) if edit_app else []
    return render(
        request,
        'core/faculty/leave_apply.html',
        {
            'faculty': faculty,
            'department': dept,
            'balance': bal,
            'balance_rows': balance_rows,
            'leave_types': LEAVE_TYPES,
            'half_choices': HALF_CHOICES,
            'load_choices': LOAD_CHOICES,
            'applications': apps,
            'edit_app': edit_app,
            'edit_load_lines_json': json.dumps(edit_load_lines),
            'status_cancelled': FacultyLeaveApplication.STATUS_CANCELLED,
        },
    )


@login_required
def faculty_leave_apply_pdf(request, pk: int):
    from core.views import (
        _faculty_portal_guard_redirect,
        get_faculty_user,
        get_faculty_working_department,
        user_can_faculty,
        user_can_admin,
        get_admin_department,
        is_hod,
        is_super_admin,
    )

    app = get_object_or_404(
        FacultyLeaveApplication.objects.select_related('faculty', 'department'),
        pk=pk,
    )
    allowed = False
    if user_can_faculty(request):
        blocked = _faculty_portal_guard_redirect(request, 'faculty_leave_apply')
        if blocked:
            return blocked
        fac = get_faculty_user(request)
        if fac and app.faculty_id == fac.pk:
            allowed = True
    if not allowed and user_can_admin(request) and (is_hod(request) or is_super_admin(request)):
        dept = get_admin_department(request)
        if dept and app.department_id == dept.pk and leave_apply_enabled_for_department(dept):
            allowed = True
    if not allowed:
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')

    fmt = (request.GET.get('format') or 'pdf').strip().lower()
    if fmt == 'xlsx':
        data = leave_application_xlsx_bytes(app)
        if not data:
            messages.error(request, 'Could not build leave Excel form.')
            return redirect(
                'core:faculty_leave_apply' if user_can_faculty(request) else 'core:hod_leave_apply'
            )
        resp = HttpResponse(
            data,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        resp['Content-Disposition'] = f'attachment; filename="{build_leave_filename(app, ext="xlsx")}"'
        return resp

    pdf = leave_application_pdf_bytes(app)
    if not pdf:
        # Exact layout still available as Excel if PDF converter (Excel/LibreOffice) is missing.
        data = leave_application_xlsx_bytes(app)
        if data:
            messages.warning(
                request,
                'PDF converter unavailable on this server — downloaded the official Excel leave form instead (same layout).',
            )
            resp = HttpResponse(
                data,
                content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            )
            resp['Content-Disposition'] = f'attachment; filename="{build_leave_filename(app, ext="xlsx")}"'
            return resp
        messages.error(request, 'Could not build leave PDF/Excel. Contact support.')
        return redirect(
            'core:faculty_leave_apply' if user_can_faculty(request) else 'core:hod_leave_apply'
        )
    resp = HttpResponse(pdf, content_type='application/pdf')
    resp['Content-Disposition'] = f'attachment; filename="{build_leave_filename(app)}"'
    return resp


@login_required
def hod_leave_apply(request):
    from core.views import get_admin_department, user_can_admin

    if not user_can_admin(request) or not can_access_hod_leave(request):
        messages.error(request, 'Leave Apply is off for this department or access denied.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    if not dept:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')

    apps = list(
        FacultyLeaveApplication.objects.filter(department=dept)
        .select_related('faculty')[:200]
    )

    faculties = list(
        Faculty.objects.filter(department=dept).order_by('short_name', 'full_name')
    )
    bal_map = {
        b.faculty_id: b
        for b in FacultyLeaveBalance.objects.filter(department=dept, faculty_id__in=[f.pk for f in faculties])
    }
    faculty_rows = []
    for f in faculties:
        b = bal_map.get(f.pk)
        bal_norm = normalize_balances(b.balances if b else {})
        faculty_rows.append(
            {
                'faculty': f,
                'position': (b.position if b else f.designation) or '',
                'balance_rows': [(t, bal_norm.get(t, '0')) for t in LEAVE_TYPES],
                'balance_id': b.pk if b else None,
            }
        )

    return render(
        request,
        'core/admin/leave_apply.html',
        {
            'department': dept,
            'applications': apps,
            'faculty_rows': faculty_rows,
            'leave_types': LEAVE_TYPES,
        },
    )


@login_required
@require_POST
def hod_leave_apply_balance(request, faculty_id: int):
    from core.views import get_admin_department, user_can_admin

    if not user_can_admin(request) or not can_access_hod_leave(request):
        messages.error(request, 'Access denied.')
        return redirect('core:admin_dashboard')
    dept = get_admin_department(request)
    fac = get_object_or_404(Faculty, pk=faculty_id, department=dept)
    bal = get_or_create_balance(fac, dept, user=request.user)
    bal.position = (request.POST.get('position') or '').strip()[:200]
    balances = empty_balances()
    for t in LEAVE_TYPES:
        balances[t] = str(request.POST.get(f'bal_{t}', '0') or '0').strip() or '0'
    bal.balances = normalize_balances(balances)
    bal.updated_by = request.user
    bal.save()
    messages.success(request, f'Leave balances updated for {fac.short_name}.')
    return redirect('core:hod_leave_apply')
