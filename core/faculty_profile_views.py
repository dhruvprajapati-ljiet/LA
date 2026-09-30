"""Faculty profile page (self-service + HOD / admin browse) and colorful Excel export."""
from __future__ import annotations

import re
from datetime import datetime
from io import BytesIO

from django.conf import settings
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
from core.faculty_profile_excel_import import import_faculty_profiles_from_excel
from core.models import Department, Faculty, InstituteSemester
from core.semester_scope import (
    departments_for_admin_request,
    departments_for_institute_semester,
    get_active_institute_semester,
    get_managed_institute_semester,
    is_full_institute_super_admin,
    is_semester_super_admin,
)
from core.views import (
    get_admin_department,
    get_faculty_user,
    is_hod,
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


def _profile_browse_scope(request, get_params=None) -> dict | None:
    """
    Admin browse scope: super admin → semester (incl. all) + department (incl. all);
    semester admin → all departments in managed semester; HOD → fixed department.
    """
    if not user_can_admin(request) or user_can_faculty(request):
        return None
    getp = get_params if get_params is not None else request.GET

    try:
        rp = request.user.role_profile
        role_dept_id = rp.department_id if rp.role in ('admin', 'hod') else None
    except Exception:
        role_dept_id = None

    managed = get_managed_institute_semester(request)
    if role_dept_id and not managed:
        dept = (
            Department.objects.filter(pk=role_dept_id)
            .select_related('institute_semester')
            .first()
        )
        if not dept:
            return {
                'departments': [],
                'semester_choices': [],
                'selected_semester_id': '',
                'selected_department_id': '',
                'effective_department': None,
                'all_departments': False,
                'show_semester_dropdown': False,
                'show_department_dropdown': False,
                'show_all_semesters_option': False,
                'show_all_departments_option': False,
                'scope_label': '',
            }
        return {
            'departments': [dept],
            'semester_choices': [],
            'managed_semester': getattr(dept, 'institute_semester', None),
            'selected_semester_id': str(dept.institute_semester_id or ''),
            'selected_department_id': str(dept.pk),
            'effective_department': dept,
            'all_departments': False,
            'show_semester_dropdown': False,
            'show_department_dropdown': False,
            'show_all_semesters_option': False,
            'show_all_departments_option': False,
            'scope_label': dept.name,
        }

    full_super = is_full_institute_super_admin(request)
    semester_options: list[InstituteSemester] = []

    if full_super:
        semester_options = list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
        sem_raw = (getp.get('institute_semester_id') or '').strip()
        if sem_raw == 'all':
            departments = list(
                Department.objects.select_related('institute_semester').order_by(
                    '-institute_semester__sort_order', 'institute_semester_id', 'name'
                )
            )
            selected_semester_id = 'all'
        else:
            sel_sem = None
            if sem_raw.isdigit():
                sel_sem = InstituteSemester.objects.filter(pk=int(sem_raw)).first()
            if not sel_sem:
                sel_sem = get_active_institute_semester(request)
            selected_semester_id = str(sel_sem.pk) if sel_sem else ''
            departments = list(departments_for_institute_semester(sel_sem)) if sel_sem else []
    elif managed:
        semester_options = [managed]
        selected_semester_id = str(managed.pk)
        departments = list(departments_for_institute_semester(managed))
    else:
        sel_sem = get_active_institute_semester(request)
        semester_options = list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
        selected_semester_id = str(sel_sem.pk) if sel_sem else ''
        departments = list(departments_for_institute_semester(sel_sem)) if sel_sem else []

    dept_ids_scope = {d.pk for d in departments}
    dept_raw = (getp.get('department_id') or '').strip()
    all_depts = (
        dept_raw == 'all'
        and (full_super or managed is not None)
        and len(departments) > 0
    )

    effective = None
    selected_department_id = ''
    if all_depts:
        effective = sorted(departments, key=lambda x: x.name)[0]
        selected_department_id = 'all'
    elif dept_raw.isdigit():
        did = int(dept_raw)
        if did in dept_ids_scope:
            effective = next((d for d in departments if d.pk == did), None)
            selected_department_id = str(did)
    if not effective and departments and not all_depts:
        sid_sess = request.session.get('admin_department_id')
        effective = next((d for d in departments if str(d.pk) == str(sid_sess)), None)
    if not effective and departments and not all_depts:
        effective = departments[0]
    if effective and selected_department_id != 'all':
        selected_department_id = str(effective.pk)

    if all_depts:
        if selected_semester_id == 'all':
            scope_label = 'All semesters · all departments'
        elif managed:
            scope_label = f'{managed.label} · all departments'
        else:
            sem_obj = next(
                (s for s in semester_options if str(s.pk) == selected_semester_id),
                None,
            )
            scope_label = (
                f'{(sem_obj.label if sem_obj else "Semester")} · all departments'
            )
    elif effective:
        scope_label = effective.name
    else:
        scope_label = ''

    return {
        'departments': departments,
        'semester_choices': semester_options,
        'managed_semester': managed,
        'selected_semester_id': selected_semester_id,
        'selected_department_id': selected_department_id,
        'effective_department': effective,
        'all_departments': all_depts,
        'show_semester_dropdown': full_super,
        'show_department_dropdown': len(departments) > 1 or all_depts,
        'show_all_semesters_option': full_super,
        'show_all_departments_option': bool(full_super or managed) and len(departments) > 1,
        'scope_label': scope_label,
    }


def _profile_scope_query(scope: dict | None) -> dict:
    if not scope:
        return {}
    q: dict = {}
    if scope.get('show_semester_dropdown') and scope.get('selected_semester_id'):
        q['institute_semester_id'] = scope['selected_semester_id']
    if scope.get('selected_department_id'):
        q['department_id'] = scope['selected_department_id']
    return q


def _faculty_queryset_for_scope(scope: dict | None):
    if not scope:
        return Faculty.objects.none()
    if scope.get('all_departments'):
        dept_ids = [d.pk for d in scope.get('departments', [])]
        if not dept_ids:
            return Faculty.objects.none()
        return (
            Faculty.objects.filter(
                Q(department_id__in=dept_ids)
                | Q(department_memberships__department_id__in=dept_ids)
            )
            .select_related('department', 'user')
            .distinct()
            .order_by('department__name', 'full_name')
        )
    dept = scope.get('effective_department')
    if dept:
        return faculty_queryset_for_department_listing(dept).select_related(
            'department', 'user'
        )
    return Faculty.objects.none()


def _resolve_target_faculty(
    request,
    pk: int | None,
    department: Department | None,
    scope: dict | None = None,
) -> Faculty | None:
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
        if scope:
            in_scope = _faculty_queryset_for_scope(scope).filter(
                pk=portal_faculty_root(fac).pk
            ).exists()
            if not in_scope:
                return None
            return portal_faculty_root(fac)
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
        return portal_faculty_root(fac)

    if scope and scope.get('all_departments'):
        return None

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


FACULTY_PROFILE_PHOTO_MAX_BYTES = 200 * 1024
FACULTY_PROFILE_PHOTO_ACCEPT = ('image/jpeg', 'image/png', 'image/webp', 'image/gif')

FACULTY_PROFILE_SAVE_FIELDS = (
    'full_name',
    'short_name',
    'email',
    'mobile_no',
    'date_of_joining',
    'date_of_birth',
    'designation',
    'qualification',
    'pan_no',
    'biometric_no',
    'employee_code',
    'qualification_degree',
    'qualification_university',
    'qualification_attained_date',
    'designation_norms',
    'date_designated_professor',
    'profile_department_code',
    'department_as_per_qualification',
    'ljiet_role',
    'current_hod_name',
    'specialization',
    'research_paper_publication',
    'research_papers',
    'phd_guidance',
    'faculty_receiving_phd',
)

RESEARCH_PAPER_KEYS = (
    'title',
    'journal',
    'issn_isbn',
    'publication_link',
    'year',
    'h_index',
    'i_index',
)


def normalize_research_papers(raw) -> list[dict]:
    """Return a clean list of research-paper dicts."""
    if not isinstance(raw, list):
        return []
    out: list[dict] = []
    for item in raw:
        if not isinstance(item, dict):
            continue
        paper = {
            'title': str(item.get('title') or '').strip()[:300],
            'journal': str(item.get('journal') or '').strip()[:300],
            'issn_isbn': str(item.get('issn_isbn') or '').strip()[:80],
            'publication_link': str(item.get('publication_link') or '').strip()[:500],
            'year': str(item.get('year') or '').strip()[:20],
            'h_index': str(item.get('h_index') or '').strip()[:40],
            'i_index': str(item.get('i_index') or '').strip()[:40],
        }
        if not any(paper[k] for k in RESEARCH_PAPER_KEYS):
            continue
        out.append(paper)
    return out


def research_papers_for_faculty(faculty: Faculty) -> list[dict]:
    """Papers for UI; fall back to legacy single text field."""
    papers = normalize_research_papers(getattr(faculty, 'research_papers', None))
    if papers:
        return papers
    legacy = (getattr(faculty, 'research_paper_publication', None) or '').strip()
    if legacy and legacy.upper() not in ('NA', 'N/A', '-', 'NIL', 'NONE'):
        return [
            {
                'title': legacy[:300],
                'journal': '',
                'issn_isbn': '',
                'publication_link': '',
                'year': '',
                'h_index': '',
                'i_index': '',
            }
        ]
    return []


def research_papers_summary(papers: list[dict], max_len: int = 300) -> str:
    titles = [p['title'] for p in papers if p.get('title')]
    if not titles:
        return ''
    text = '; '.join(titles)
    return text[:max_len]


def format_research_papers_for_excel(papers: list[dict]) -> str:
    lines: list[str] = []
    for i, p in enumerate(papers, start=1):
        parts = []
        if p.get('title'):
            parts.append(f"Title: {p['title']}")
        if p.get('journal'):
            parts.append(f"Journal/Source: {p['journal']}")
        if p.get('issn_isbn'):
            parts.append(f"ISSN/ISBN: {p['issn_isbn']}")
        if p.get('publication_link'):
            parts.append(f"Link: {p['publication_link']}")
        if p.get('year'):
            parts.append(f"Year: {p['year']}")
        if p.get('h_index'):
            parts.append(f"H-index: {p['h_index']}")
        if p.get('i_index'):
            parts.append(f"I-index: {p['i_index']}")
        if parts:
            lines.append(f"{i}. " + ' | '.join(parts))
    return '\n'.join(lines)


def _parse_research_papers_from_post(request) -> list[dict]:
    titles = request.POST.getlist('research_paper_title')
    journals = request.POST.getlist('research_paper_journal')
    issns = request.POST.getlist('research_paper_issn')
    links = request.POST.getlist('research_paper_link')
    years = request.POST.getlist('research_paper_year')
    h_indexes = request.POST.getlist('research_paper_h_index')
    i_indexes = request.POST.getlist('research_paper_i_index')
    n = max(
        len(titles),
        len(journals),
        len(issns),
        len(links),
        len(years),
        len(h_indexes),
        len(i_indexes),
        0,
    )
    raw: list[dict] = []
    for i in range(n):
        raw.append(
            {
                'title': titles[i] if i < len(titles) else '',
                'journal': journals[i] if i < len(journals) else '',
                'issn_isbn': issns[i] if i < len(issns) else '',
                'publication_link': links[i] if i < len(links) else '',
                'year': years[i] if i < len(years) else '',
                'h_index': h_indexes[i] if i < len(h_indexes) else '',
                'i_index': i_indexes[i] if i < len(i_indexes) else '',
            }
        )
    return normalize_research_papers(raw)


def _can_upload_profile_excel(request) -> bool:
    """Institute super admin, semester super admin, or HOD — not departmental admin."""
    if not user_can_admin(request) or user_can_faculty(request):
        return False
    return is_super_admin(request) or is_semester_super_admin(request) or is_hod(request)


def _profile_photo_storage_faculty(faculty: Faculty) -> Faculty:
    return portal_faculty_root(faculty)


def _faculty_profile_photo_context(faculty: Faculty) -> tuple[Faculty, str]:
    """Fresh DB row for the login-owning faculty + absolute-safe photo URL for templates."""
    root = _profile_photo_storage_faculty(faculty)
    if not root:
        return faculty, ''
    fresh = Faculty.objects.only('id', 'profile_photo', 'full_name', 'short_name').get(pk=root.pk)
    url = ''
    if fresh.profile_photo and fresh.profile_photo.name:
        url = fresh.profile_photo.url
    return fresh, url


def validate_faculty_profile_photo(uploaded_file) -> str | None:
    """Return error message or None if OK."""
    if not uploaded_file:
        return 'Choose a photo file to upload.'
    size = int(getattr(uploaded_file, 'size', 0) or 0)
    if size > FACULTY_PROFILE_PHOTO_MAX_BYTES:
        return 'Photo must be 200 KB or smaller.'
    if size < 1:
        return 'Photo file is empty.'
    content_type = (getattr(uploaded_file, 'content_type', None) or '').strip().lower()
    if content_type and content_type not in FACULTY_PROFILE_PHOTO_ACCEPT:
        return 'Upload a JPEG, PNG, or WebP image.'
    name = (getattr(uploaded_file, 'name', '') or '').lower()
    if name and not name.endswith(('.jpg', '.jpeg', '.png', '.webp', '.gif')):
        return 'Upload a JPEG, PNG, or WebP image.'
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

    raw_dob = (request.POST.get('date_of_birth') or '').strip()
    date_of_birth = faculty.date_of_birth
    if raw_dob:
        try:
            date_of_birth = datetime.strptime(raw_dob, '%Y-%m-%d').date()
        except ValueError:
            date_of_birth = None
    else:
        date_of_birth = None

    short_name = faculty.short_name
    if user_can_admin(request) and not user_can_faculty(request):
        sn = (request.POST.get('short_name') or '').strip()
        if sn:
            short_name = sn[: Faculty._meta.get_field('short_name').max_length]
    elif not (faculty.short_name or '').strip() and faculty.user_id:
        detected = detect_short_name_from_username(faculty.user.username)
        if detected:
            short_name = detected[: Faculty._meta.get_field('short_name').max_length]

    def clip(field_name: str, post_key: str | None = None) -> str:
        key = post_key or field_name
        lim = Faculty._meta.get_field(field_name).max_length
        return (request.POST.get(key) or '').strip()[:lim]

    raw_dprof = (request.POST.get('date_designated_professor') or '').strip()
    date_designated_professor = faculty.date_designated_professor
    if raw_dprof:
        try:
            date_designated_professor = datetime.strptime(raw_dprof, '%Y-%m-%d').date()
        except ValueError:
            date_designated_professor = None
    else:
        date_designated_professor = None

    qual_degree = clip('qualification_degree')
    qual_uni = clip('qualification_university')
    qual_date = clip('qualification_attained_date')
    if not qualification and (qual_degree or qual_uni or qual_date):
        qualification = ', '.join(p for p in (qual_degree, qual_uni, qual_date) if p)[:300]

    papers = _parse_research_papers_from_post(request)

    return {
        'full_name': full_name or faculty.full_name,
        'short_name': short_name,
        'email': email,
        'mobile_no': mobile_no,
        'date_of_joining': date_of_joining,
        'date_of_birth': date_of_birth,
        'designation': designation,
        'qualification': qualification,
        'pan_no': clip('pan_no'),
        'biometric_no': clip('biometric_no'),
        'employee_code': clip('employee_code'),
        'qualification_degree': qual_degree,
        'qualification_university': qual_uni,
        'qualification_attained_date': qual_date,
        'designation_norms': clip('designation_norms'),
        'date_designated_professor': date_designated_professor,
        'profile_department_code': clip('profile_department_code'),
        'department_as_per_qualification': clip('department_as_per_qualification'),
        'ljiet_role': clip('ljiet_role'),
        'current_hod_name': clip('current_hod_name'),
        'specialization': clip('specialization'),
        'research_papers': papers,
        'research_paper_publication': research_papers_summary(papers),
        'phd_guidance': clip('phd_guidance'),
        'faculty_receiving_phd': clip('faculty_receiving_phd'),
    }


def _merged_scope_params(request):
    """GET query with POST overrides for semester/department (Excel upload)."""
    q = request.GET.copy()
    for key in ('institute_semester_id', 'department_id'):
        if request.POST.get(key):
            q[key] = request.POST[key]
    return q


@login_required
def faculty_profile(request, pk=None):
    mode = _profile_role_mode(request)
    if not mode:
        return redirect('accounts:role_redirect')

    profile_scope = _profile_browse_scope(request) if mode == 'admin' else None
    dept_picker_qs = _departments_for_profile_picker(request)
    department = None
    if profile_scope:
        department = profile_scope.get('effective_department')
    else:
        raw_dept = (request.GET.get('department_id') or '').strip()
        if raw_dept.isdigit():
            department = dept_picker_qs.filter(pk=int(raw_dept)).first()
        if not department and mode == 'faculty':
            from core.faculty_scope import get_faculty_working_department

            department = get_faculty_working_department(request)

    faculty_pk = pk
    if faculty_pk is None:
        raw_f = (request.GET.get('faculty_id') or '').strip()
        if raw_f.isdigit():
            faculty_pk = int(raw_f)

    target = _resolve_target_faculty(request, faculty_pk, department, profile_scope)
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
                'departments': profile_scope['departments'] if profile_scope else dept_picker_qs,
                'department': department,
                'profile_scope': profile_scope,
                'faculty_choices': [],
                'target': None,
                'can_edit': False,
                'detected_short_name': '',
                'back_url': _profile_back_url(request),
                'can_upload_profile_excel': _can_upload_profile_excel(request),
                'profile_excel_template_url': reverse('core:faculty_profile_excel_template'),
                'profile_excel_upload_url': _profile_excel_upload_url(request, profile_scope),
                'excel_url': _profile_excel_url(request, profile_scope),
            },
        )

    if request.method == 'POST':
        action = (request.POST.get('action') or '').strip()
        if action == 'save_profile':
            if not _can_edit_profile(request, target):
                return HttpResponseForbidden('You cannot edit this profile.')
            data = _parse_profile_post(request, target)
            if not data['full_name']:
                messages.error(request, 'Full name is required.')
            else:
                for field in FACULTY_PROFILE_SAVE_FIELDS:
                    setattr(target, field, data[field])
                target.short_name = data['short_name'] or target.short_name
                target.save(update_fields=list(FACULTY_PROFILE_SAVE_FIELDS))
                messages.success(request, 'Profile saved successfully.')
            return redirect(_profile_redirect_url(request, target, profile_scope))
        if action == 'upload_profile_photo':
            if not _can_edit_profile(request, target):
                return HttpResponseForbidden('You cannot edit this profile.')
            store = _profile_photo_storage_faculty(target)
            uploaded = request.FILES.get('profile_photo')
            err = validate_faculty_profile_photo(uploaded)
            if err:
                messages.error(request, err)
            else:
                if store.profile_photo:
                    store.profile_photo.delete(save=False)
                store.profile_photo = uploaded
                store.save(update_fields=['profile_photo'])
                store.refresh_from_db(fields=['profile_photo'])
                messages.success(request, 'Profile photo updated.')
            return redirect(_profile_redirect_url(request, target, profile_scope))
        if action == 'remove_profile_photo':
            if not _can_edit_profile(request, target):
                return HttpResponseForbidden('You cannot edit this profile.')
            store = _profile_photo_storage_faculty(target)
            if store.profile_photo:
                store.profile_photo.delete(save=True)
                messages.success(request, 'Profile photo removed.')
            else:
                messages.info(request, 'No profile photo to remove.')
            return redirect(_profile_redirect_url(request, target, profile_scope))

    faculty_choices = []
    if mode == 'admin' and profile_scope:
        faculty_choices = list(_faculty_queryset_for_scope(profile_scope))

    display_department = department or target.department
    if profile_scope and profile_scope.get('all_departments'):
        display_department = None

    photo_faculty, profile_photo_url = _faculty_profile_photo_context(target)

    return render(
        request,
        'core/faculty/profile.html',
        {
            'browse_mode': mode == 'admin',
            'profile_mode': mode,
            'departments': profile_scope['departments'] if profile_scope else dept_picker_qs,
            'department': display_department,
            'profile_scope': profile_scope,
            'faculty_choices': faculty_choices,
            'target': target,
            'can_edit': _can_edit_profile(request, target),
            'detected_short_name': faculty_display_short_name(target),
            'short_name_readonly': mode == 'faculty',
            'login_username': target.user.username if target.user_id else '',
            'back_url': _profile_back_url(request),
            'excel_url': _profile_excel_url(request, profile_scope),
            'can_upload_profile_excel': _can_upload_profile_excel(request),
            'profile_excel_template_url': reverse('core:faculty_profile_excel_template'),
            'profile_excel_upload_url': _profile_excel_upload_url(request, profile_scope),
            'profile_photo_faculty': photo_faculty,
            'profile_photo_url': profile_photo_url,
            'profile_photo_max_kb': FACULTY_PROFILE_PHOTO_MAX_BYTES // 1024,
            'research_papers': research_papers_for_faculty(target),
        },
    )


def _profile_back_url(request) -> str:
    if user_can_faculty(request):
        return reverse('core:faculty_dashboard')
    return reverse('core:faculty_list')


def _profile_redirect_url(
    request, faculty: Faculty, scope: dict | None = None
) -> str:
    if user_can_faculty(request):
        return reverse('core:faculty_profile')
    from urllib.parse import urlencode

    q = {'faculty_id': faculty.pk}
    q.update(_profile_scope_query(scope))
    base = reverse('core:faculty_profile', kwargs={'pk': faculty.pk})
    return f'{base}?{urlencode(q)}'


def _profile_excel_upload_url(request, scope: dict | None) -> str:
    from urllib.parse import urlencode

    if not _can_upload_profile_excel(request):
        return ''
    q = _profile_scope_query(scope)
    url = reverse('core:faculty_profile_excel_upload')
    if q:
        return f'{url}?{urlencode(q)}'
    return url


def _profile_excel_url(request, scope: dict | None) -> str:
    from urllib.parse import urlencode

    if not user_can_admin(request):
        return ''
    q = _profile_scope_query(scope)
    url = reverse('core:admin_faculty_profile_excel')
    if q:
        return f'{url}?{urlencode(q)}'
    return url


def _faculties_for_excel_export(request, scope: dict | None = None):
    mode = _profile_role_mode(request)
    if mode == 'faculty':
        fac = get_faculty_user(request)
        if not fac:
            return Faculty.objects.none()
        return Faculty.objects.filter(pk=portal_faculty_root(fac).pk)

    if not user_can_admin(request):
        return Faculty.objects.none()

    if scope:
        return _faculty_queryset_for_scope(scope)

    dept = get_admin_department(request)
    if dept:
        return faculty_queryset_for_department_listing(dept).select_related('department', 'user')
    sem = get_managed_institute_semester(request) or get_active_institute_semester(request)
    dept_ids = list(departments_for_institute_semester(sem).values_list('pk', flat=True))
    if not dept_ids:
        return Faculty.objects.none()
    return (
        Faculty.objects.filter(
            Q(department_id__in=dept_ids)
            | Q(department_memberships__department_id__in=dept_ids)
        )
        .select_related('department', 'user')
        .distinct()
        .order_by('department__name', 'full_name')
    )


@login_required
def faculty_profile_excel(request):
    if not user_can_admin(request):
        return HttpResponseForbidden('Not allowed.')

    scope = _profile_browse_scope(request)
    qs = _faculties_for_excel_export(request, scope)
    if not qs.exists():
        messages.warning(request, 'No faculty records to export.')
        return redirect(_profile_back_url(request))

    wb = Workbook()
    ws = wb.active
    ws.title = 'Faculty Profiles'

    headers = [
        'Sr.',
        'Name of the Faculty',
        'Initial',
        'Pan No.',
        'Biometric No.',
        'Employee Code',
        'Degree (highest)',
        'University',
        'Qualification date',
        'Designation (Institution)',
        'Designation (Norms)',
        'Date designated Prof./AP',
        'Date of joining',
        'Dept. (our system)',
        'Dept. (qualification)',
        'HOD/Faculty/Admin',
        'Current HOD',
        'Specialization',
        'Research papers',
        'Ph.D. guidance',
        'Receiving Ph.D.',
        'Mobile',
        'Email',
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
        dprof = (
            fac.date_designated_professor.strftime('%d-%b-%Y')
            if fac.date_designated_professor
            else ''
        )
        values = [
            idx,
            fac.full_name,
            faculty_display_short_name(fac),
            fac.pan_no or '',
            fac.biometric_no or '',
            fac.employee_code or '',
            fac.qualification_degree or '',
            fac.qualification_university or '',
            fac.qualification_attained_date or '',
            fac.designation or '',
            fac.designation_norms or '',
            dprof,
            doj,
            fac.profile_department_code or '',
            fac.department_as_per_qualification or '',
            fac.ljiet_role or '',
            fac.current_hod_name or '',
            fac.specialization or '',
            format_research_papers_for_excel(research_papers_for_faculty(fac))
            or (fac.research_paper_publication or ''),
            fac.phd_guidance or '',
            fac.faculty_receiving_phd or '',
            fac.mobile_no or '',
            fac.email or '',
            fac.department.name if fac.department_id else '',
            fac.user.username if fac.user_id else '',
        ]
        for col, val in enumerate(values, start=1):
            c = ws.cell(row=row, column=col, value=val)
            c.fill = fill
            c.border = border
            c.alignment = wrap if col > 1 else center

    ws.freeze_panes = 'A2'
    widths = [5, 26, 8, 14, 12, 14, 14, 22, 14, 22, 20, 14, 14, 10, 10, 14, 10, 18, 16, 10, 12, 12, 28, 14, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Title row styling on sheet — merge note row
    ws.insert_rows(1)
    dept_label = (scope or {}).get('scope_label') or 'Faculty profiles'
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


@login_required
def faculty_profile_excel_template(request):
    """Download fac.xlsx layout for bulk profile import."""
    if not _can_upload_profile_excel(request):
        return HttpResponseForbidden('Not allowed.')
    path = settings.BASE_DIR / 'fac.xlsx'
    if not path.is_file():
        messages.error(request, 'Template file fac.xlsx is missing on the server.')
        return redirect(_profile_back_url(request))
    data = path.read_bytes()
    resp = HttpResponse(
        data,
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = 'attachment; filename="faculty_profile_template.xlsx"'
    return resp


@login_required
def faculty_profile_excel_upload(request):
    if not _can_upload_profile_excel(request):
        return HttpResponseForbidden('Not allowed.')
    if request.method != 'POST':
        return redirect(reverse('core:faculty_profile_browse'))

    scope = _profile_browse_scope(request, get_params=_merged_scope_params(request))

    uploaded = request.FILES.get('profile_excel')
    if not uploaded:
        messages.error(request, 'Choose an Excel file (.xlsx) to upload.')
        return redirect(_profile_upload_redirect(request, scope))

    qs = _faculties_for_excel_export(request, scope)
    result = import_faculty_profiles_from_excel(uploaded, qs)

    for err in result.errors:
        messages.error(request, err)
    if result.updated:
        messages.success(
            request,
            f'Updated {len(result.updated)} profile(s) matched by Initial (short name).',
        )
    if result.not_found:
        sample = ', '.join(result.not_found[:8])
        extra = f' (+{len(result.not_found) - 8} more)' if len(result.not_found) > 8 else ''
        messages.warning(
            request,
            f'No matching faculty for Initial: {sample}{extra}. '
            'Ensure Initial matches short name in the system (e.g. DVP, AAP).',
        )
    if result.skipped and not result.updated:
        messages.info(request, f'{len(result.skipped)} row(s) skipped (no changes or missing Initial).')

    scope_label = (scope or {}).get('scope_label') or 'selected scope'
    messages.info(request, f'Import applied to: {scope_label}.')

    return redirect(_profile_upload_redirect(request, scope))


def _profile_upload_redirect(request, scope: dict | None) -> str:
    from urllib.parse import urlencode

    q = _profile_scope_query(scope)
    url = reverse('core:faculty_profile_browse')
    if q:
        return f'{url}?{urlencode(q)}'
    return url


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
