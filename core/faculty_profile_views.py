"""Faculty profile page (self-service + HOD / admin browse) and colorful Excel export."""
from __future__ import annotations

import re
from datetime import datetime
from io import BytesIO

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db.models import Q
from django.http import HttpResponse, HttpResponseForbidden
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils.text import slugify
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.faculty_scope import (
    faculty_has_department_access,
    faculty_queryset_for_department_listing,
    portal_faculty_root,
)
from core.models import Department, Faculty
from core.semester_scope import (
    departments_for_admin_request,
    departments_for_institute_semester,
    get_active_institute_semester,
    get_managed_institute_semester,
    is_semester_super_admin,
)
from core.views import (
    get_admin_department,
    get_faculty_user,
    is_super_admin,
    user_can_admin,
    user_can_faculty,
)


def detect_short_name_from_username(username: str) -> str:
    """Derive initials from login (e.g. dvp121 → DVP)."""
    if not username:
        return ''
    u = username.strip()
    m = re.match(r'^([A-Za-z]+)', u)
    base = (m.group(1) if m else u).strip()
    return base.upper() if len(base) <= 6 else base[:6].upper()


def faculty_display_short_name(faculty: Faculty) -> str:
    stored = (faculty.short_name or '').strip()
    if stored:
        return stored
    if faculty.user_id and faculty.user:
        return detect_short_name_from_username(faculty.user.username)
    return ''


def _profile_role_mode(request) -> str:
    if user_can_faculty(request):
        return 'faculty'
    if user_can_admin(request):
        return 'admin'
    return ''


def _departments_for_profile_picker(request):
    if user_can_faculty(request):
        from core.faculty_scope import faculty_portal_member_departments_qs

        fac = get_faculty_user(request)
        if not fac:
            return Department.objects.none()
        return faculty_portal_member_departments_qs(fac).order_by('name')
    return departments_for_admin_request(request)


def _resolve_target_faculty(request, pk: int | None, department: Department | None) -> Faculty | None:
    mode = _profile_role_mode(request)
    if mode == 'faculty':
        own = get_faculty_user(request)
        if not own:
            return None
        root = portal_faculty_root(own)
        if pk is not None and int(pk) != root.pk:
            return None
        return root

    if not user_can_admin(request):
        return None

    if pk is not None:
        fac = get_object_or_404(Faculty, pk=pk)
        if department and not faculty_has_department_access(fac, department):
            return None
        if not department:
            dept = get_admin_department(request)
            if dept and not faculty_has_department_access(fac, dept):
                return None
            if not dept and not is_super_admin(request) and not is_semester_super_admin(request):
                return None
            if not dept:
                sem = get_managed_institute_semester(request) or get_active_institute_semester(request)
                if sem and fac.department.institute_semester_id != sem.pk:
                    return None
        return fac

    if department:
        return faculty_queryset_for_department_listing(department).first()
    dept = get_admin_department(request)
    if dept:
        return faculty_queryset_for_department_listing(dept).first()
    sem = get_managed_institute_semester(request) or get_active_institute_semester(request)
    depts = departments_for_institute_semester(sem)
    first_dept = depts.first()
    if first_dept:
        return faculty_queryset_for_department_listing(first_dept).first()
    return None


def _can_edit_profile(request, faculty: Faculty) -> bool:
    if not faculty:
        return False
    mode = _profile_role_mode(request)
    if mode == 'faculty':
        own = get_faculty_user(request)
        if not own:
            return False
        return portal_faculty_root(own).pk == portal_faculty_root(faculty).pk
    if mode == 'admin':
        dept = faculty.department
        admin_dept = get_admin_department(request)
        if admin_dept:
            return faculty_has_department_access(faculty, admin_dept)
        if is_super_admin(request) or is_semester_super_admin(request):
            sem = get_managed_institute_semester(request) or get_active_institute_semester(request)
            if sem and dept.institute_semester_id == sem.pk:
                return True
            return is_super_admin(request) and not sem
        return False
    return False


def _parse_profile_post(request, faculty: Faculty) -> dict:
    full_name = (request.POST.get('full_name') or '').strip()
    email = (request.POST.get('email') or '').strip()
    mobile_no = (request.POST.get('mobile_no') or '').strip()[
        : Faculty._meta.get_field('mobile_no').max_length
    ]
    designation = (request.POST.get('designation') or '').strip()[
        : Faculty._meta.get_field('designation').max_length
    ]
    qualification = (request.POST.get('qualification') or '').strip()[
        : Faculty._meta.get_field('qualification').max_length
    ]
    raw_doj = (request.POST.get('date_of_joining') or '').strip()
    date_of_joining = faculty.date_of_joining
    if raw_doj:
        try:
            date_of_joining = datetime.strptime(raw_doj, '%Y-%m-%d').date()
        except ValueError:
            date_of_joining = None
    else:
        date_of_joining = None

    short_name = faculty.short_name
    if user_can_admin(request) and not user_can_faculty(request):
        sn = (request.POST.get('short_name') or '').strip()
        if sn:
            short_name = sn[: Faculty._meta.get_field('short_name').max_length]
    elif not (faculty.short_name or '').strip() and faculty.user_id:
        detected = detect_short_name_from_username(faculty.user.username)
        if detected:
            short_name = detected[: Faculty._meta.get_field('short_name').max_length]

    return {
        'full_name': full_name or faculty.full_name,
        'short_name': short_name,
        'email': email,
        'mobile_no': mobile_no,
        'date_of_joining': date_of_joining,
        'designation': designation,
        'qualification': qualification,
    }


@login_required
def faculty_profile(request, pk=None):
    mode = _profile_role_mode(request)
    if not mode:
        return redirect('accounts:role_redirect')

    dept_picker_qs = _departments_for_profile_picker(request)
    raw_dept = (request.GET.get('department_id') or '').strip()
    department = None
    if raw_dept.isdigit():
        department = dept_picker_qs.filter(pk=int(raw_dept)).first()
    if not department and mode == 'admin':
        department = get_admin_department(request)
    if not department and mode == 'faculty':
        from core.faculty_scope import get_faculty_working_department

        department = get_faculty_working_department(request)

    faculty_pk = pk
    if faculty_pk is None:
        raw_f = (request.GET.get('faculty_id') or '').strip()
        if raw_f.isdigit():
            faculty_pk = int(raw_f)

    target = _resolve_target_faculty(request, faculty_pk, department)
    if not target:
        if mode == 'faculty':
            messages.error(request, 'No faculty profile is linked to your login.')
            return redirect('core:faculty_dashboard')
        messages.info(request, 'Select a department and faculty to view a profile.')
        return render(
            request,
            'core/faculty/profile.html',
            {
                'browse_mode': True,
                'profile_mode': mode,
                'departments': dept_picker_qs,
                'department': department,
                'faculty_choices': [],
                'target': None,
                'can_edit': False,
                'detected_short_name': '',
                'back_url': _profile_back_url(request),
            },
        )

    if request.method == 'POST' and (request.POST.get('action') or '').strip() == 'save_profile':
        if not _can_edit_profile(request, target):
            return HttpResponseForbidden('You cannot edit this profile.')
        data = _parse_profile_post(request, target)
        if not data['full_name']:
            messages.error(request, 'Full name is required.')
        else:
            target.full_name = data['full_name']
            target.short_name = data['short_name'] or target.short_name
            target.email = data['email']
            target.mobile_no = data['mobile_no']
            target.date_of_joining = data['date_of_joining']
            target.designation = data['designation']
            target.qualification = data['qualification']
            target.save(
                update_fields=[
                    'full_name',
                    'short_name',
                    'email',
                    'mobile_no',
                    'date_of_joining',
                    'designation',
                    'qualification',
                ]
            )
            messages.success(request, 'Profile saved successfully.')
        return redirect(_profile_redirect_url(request, target, department))

    faculty_choices = []
    if mode == 'admin' and department:
        faculty_choices = list(
            faculty_queryset_for_department_listing(department).select_related('user', 'department')
        )

    return render(
        request,
        'core/faculty/profile.html',
        {
            'browse_mode': mode == 'admin',
            'profile_mode': mode,
            'departments': dept_picker_qs,
            'department': department or target.department,
            'faculty_choices': faculty_choices,
            'target': target,
            'can_edit': _can_edit_profile(request, target),
            'detected_short_name': faculty_display_short_name(target),
            'short_name_readonly': mode == 'faculty',
            'login_username': target.user.username if target.user_id else '',
            'back_url': _profile_back_url(request),
            'excel_url': _profile_excel_url(request, department or target.department),
        },
    )


def _profile_back_url(request) -> str:
    if user_can_faculty(request):
        return reverse('core:faculty_dashboard')
    return reverse('core:faculty_list')


def _profile_redirect_url(request, faculty: Faculty, department: Department | None) -> str:
    if user_can_faculty(request):
        return reverse('core:faculty_profile')
    q = {'faculty_id': faculty.pk}
    if department:
        q['department_id'] = department.pk
    base = reverse('core:faculty_profile', kwargs={'pk': faculty.pk})
    from urllib.parse import urlencode

    return f'{base}?{urlencode(q)}'


def _profile_excel_url(request, department: Department | None) -> str:
    from urllib.parse import urlencode

    if not user_can_admin(request):
        return ''
    q = {}
    if department:
        q['department_id'] = department.pk
    url = reverse('core:admin_faculty_profile_excel')
    if q:
        return f'{url}?{urlencode(q)}'
    return url


def _faculties_for_excel_export(request, department: Department | None):
    mode = _profile_role_mode(request)
    if mode == 'faculty':
        fac = get_faculty_user(request)
        if not fac:
            return Faculty.objects.none()
        return Faculty.objects.filter(pk=portal_faculty_root(fac).pk)

    if not user_can_admin(request):
        return Faculty.objects.none()

    if department:
        return faculty_queryset_for_department_listing(department).select_related(
            'department', 'user'
        )

    if is_super_admin(request) or is_semester_super_admin(request):
        sem = get_managed_institute_semester(request) or get_active_institute_semester(request)
        dept_ids = list(departments_for_institute_semester(sem).values_list('pk', flat=True))
        if not dept_ids:
            return Faculty.objects.none()
        return (
            Faculty.objects.filter(
                Q(department_id__in=dept_ids) | Q(department_memberships__department_id__in=dept_ids)
            )
            .select_related('department', 'user')
            .distinct()
            .order_by('department__name', 'full_name')
        )

    dept = get_admin_department(request)
    if dept:
        return faculty_queryset_for_department_listing(dept).select_related('department', 'user')
    return Faculty.objects.none()


@login_required
def faculty_profile_excel(request):
    if not user_can_admin(request):
        return HttpResponseForbidden('Not allowed.')

    dept_picker_qs = departments_for_admin_request(request)
    raw_dept = (request.GET.get('department_id') or '').strip()
    department = None
    if raw_dept.isdigit():
        department = dept_picker_qs.filter(pk=int(raw_dept)).first()
    if not department:
        department = get_admin_department(request)

    qs = _faculties_for_excel_export(request, department)
    if not qs.exists():
        messages.warning(request, 'No faculty records to export.')
        return redirect(_profile_back_url(request))

    wb = Workbook()
    ws = wb.active
    ws.title = 'Faculty Profiles'

    headers = [
        'Sr.',
        'Full name',
        'Short name',
        'Email',
        'Mobile no.',
        'Date of joining',
        'Designation',
        'Qualification',
        'Department',
        'Login username',
    ]
    header_fill = PatternFill('solid', fgColor='1E3A8A')
    header_font = Font(bold=True, color='FFFFFF', size=11)
    alt_fill = PatternFill('solid', fgColor='EFF6FF')
    white_fill = PatternFill('solid', fgColor='FFFFFF')
    accent_fill = PatternFill('solid', fgColor='DBEAFE')
    thin = Side(style='thin', color='CBD5E1')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(vertical='top', wrap_text=True)
    center = Alignment(horizontal='center', vertical='center')

    for col, title in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col, value=title)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center
        c.border = border

    for idx, fac in enumerate(qs, start=1):
        row = idx + 1
        fill = alt_fill if idx % 2 == 0 else white_fill
        doj = fac.date_of_joining.strftime('%d-%b-%Y') if fac.date_of_joining else ''
        values = [
            idx,
            fac.full_name,
            faculty_display_short_name(fac),
            fac.email or '',
            fac.mobile_no or '',
            doj,
            fac.designation or '',
            fac.qualification or '',
            fac.department.name if fac.department_id else '',
            fac.user.username if fac.user_id else '',
        ]
        for col, val in enumerate(values, start=1):
            c = ws.cell(row=row, column=col, value=val)
            c.fill = fill
            c.border = border
            c.alignment = wrap if col > 1 else center

    ws.freeze_panes = 'A2'
    widths = [6, 28, 12, 32, 14, 14, 22, 24, 14, 16]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Title row styling on sheet — merge note row
    ws.insert_rows(1)
    dept_label = department.name if department else 'All departments in scope'
    title_cell = ws.cell(row=1, column=1, value=f'Faculty profiles — {dept_label}')
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title_cell.fill = PatternFill('solid', fgColor='2563EB')
    title_cell.font = Font(bold=True, color='FFFFFF', size=13)
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    slug = slugify(dept_label)[:40] or 'faculty'
    fname = f'Faculty_Profiles_{slug}.xlsx'
    resp = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp


def navbar_faculty_profile_url(request) -> str | None:
    """URL for navbar profile link (context processor)."""
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return None
    try:
        if user_can_faculty(request) and get_faculty_user(request):
            return reverse('core:faculty_profile')
        if user_can_admin(request):
            fac = get_faculty_user(request)
            if fac:
                return reverse('core:faculty_profile')
            return reverse('core:faculty_profile_browse')
    except Exception:
        return None
    return None
