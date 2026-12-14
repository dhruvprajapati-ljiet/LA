"""Exam Credit Daily Report: faculty entry (section drill-down), HOD management, Excel."""
from __future__ import annotations

import zoneinfo
from datetime import datetime, timedelta
from decimal import Decimal

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.shortcuts import redirect, render
from django.utils import timezone
from django.views.decorators.http import require_http_methods, require_POST

from core.credit_display import format_credit
from core.exam_credit_dr_credits import (
    RULES,
    apply_credits,
    breakdown_from_values,
    hod_field_credit,
    values_from_entry,
)
from core.exam_credit_dr_excel import (
    build_exam_credit_dr_multi_week_workbook,
    build_exam_credit_dr_workbook,
    iso_weeks_in_range,
    workbook_response,
)
from core.exam_credit_dr_faculty import (
    dedupe_faculties_by_short_name,
    faculty_ids_by_short_name,
    faculty_merge_key,
)
from core.exam_credit_dr_hod import (
    active_semester_attributed_hod_choices,
    assigned_hod_merge_keys_for_departments,
    attributed_hod_allowed_ids,
    build_hod_attribution_for_date,
    build_hod_attribution_for_faculty_range,
    default_hod_faculty,
    department_hod_faculty_choices,
    faculty_is_assigned_hod,
    sort_faculties_hods_first,
)
from core.models import Department, ExamCreditDrEntry, ExamCreditDrPeriod, InstituteSemester

IST = zoneinfo.ZoneInfo('Asia/Kolkata')

SECTIONS = frozenset({'theory', 'practical', 'ewh'})
THEORY_SUBS = frozenset(
    {'supervision', 'coordination', 'qp_setting', 'qp_solution', 'evaluation', 'showing', 'verified'}
)

FACULTY_INT_FIELDS = (
    'assigned_supervision_count',
    'supervision_t1_t3_count',
    'supervision_t4_count',
    'supervision_rem_count',
    'verified_t1_t3_count',
    'verified_t4_count',
)
FACULTY_DEC_FIELDS = (
    'coord_blocks_t1_t3_rem',
    'coord_blocks_t4',
    'paper_showing_coord_credit',
    'paper_verification_coord_credit',
    'qp_setting_t1_t3_credit',
    'qp_setting_t4_credit',
    'qp_setting_rem_credit',
    'qp_solution_t1_t3_credit',
    'qp_solution_t4_credit',
    'qp_solution_rem_credit',
    'eval_t1_t3_credit',
    'eval_t4_credit',
    'eval_rem_credit',
    'answerbook_showing_credit',
    'ipe_eval_credit',
    'ipe_coord_credit',
    'ewh_hours',
    'defined_stayback_hours',
)
FACULTY_TEXT_FIELDS = (
    'supervision_description',
    'session',
    'block_no',
    'room_no',
    'duty_type',
    'proxy_swap_faculty',
    'coordination_description',
    'qp_setting_description',
    'qp_solution_description',
    'evaluation_description',
    'answerbook_showing_description',
    'verified_description',
    'practical_description',
    'ipe_eval_description',
    'ipe_coord_description',
    'ewh_description',
    'defined_stayback_description',
)
# Fields to update only when posting a given section/sub (partial save)
SECTION_FIELDS: dict[str, tuple[str, ...]] = {
    # theory:supervision handled specially via supervision_lines JSON
    'theory:coordination': (
        'coordination_description',
        'coord_blocks_t1_t3_rem',
        'coord_blocks_t4',
        'paper_showing_coord_credit',
        'paper_verification_coord_credit',
    ),
    'theory:qp_setting': (
        'qp_setting_description',
        'qp_setting_t1_t3_credit',
        'qp_setting_t4_credit',
        'qp_setting_rem_credit',
    ),
    'theory:qp_solution': (
        'qp_solution_description',
        'qp_solution_t1_t3_credit',
        'qp_solution_t4_credit',
        'qp_solution_rem_credit',
    ),
    'theory:evaluation': (
        'evaluation_description',
        'eval_t1_t3_credit',
        'eval_t4_credit',
        'eval_rem_credit',
    ),
    'theory:showing': (
        'answerbook_showing_description',
        'answerbook_showing_credit',
    ),
    'theory:verified': (
        'verified_description',
        'verified_t1_t3_count',
        'verified_t4_count',
    ),
    'practical': (
        'practical_description',
        'ipe_eval_description',
        'ipe_eval_credit',
        'ipe_coord_description',
        'ipe_coord_credit',
    ),
    'ewh': (
        'ewh_description',
        'ewh_hours',
        'defined_stayback_description',
        'defined_stayback_hours',
    ),
}

HOD_DEC_FIELDS = (
    'hod_leave_credit',
    'hod_error_credit',
    'hod_delay_credit',
    'hod_comment_credit',
    'hod_extra_credit',
    'hod_refusal_credit',
    'hod_argument_credit',
    'hod_other_minus',
    'hod_other_plus',
)
HOD_TEXT_FIELDS = (
    'hod_leave_taken',
    'hod_error_desc',
    'hod_delay_desc',
    'hod_comment_desc',
    'hod_extra_desc',
    'hod_refusal_desc',
    'hod_other_hod_initials',
)


def exam_credit_dr_enabled_for_department(dept) -> bool:
    """Semester master switch: Exam Credit DR visible only when super admin turns it on."""
    if not dept:
        return False
    sem = getattr(dept, 'institute_semester', None)
    return bool(getattr(sem, 'faculty_exam_credit_dr_enabled', False))


def can_access_exam_credit_dr_admin(request) -> bool:
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return False
    from core.semester_scope import is_full_institute_super_admin, is_semester_super_admin

    # Super admin always: they manage the semester on/off and can open the hub anytime.
    if request.user.is_superuser or request.user.is_staff:
        return True
    if is_semester_super_admin(request) or is_full_institute_super_admin(request):
        return True
    try:
        rp = request.user.role_profile
    except Exception:
        return False
    if rp.role == 'admin' and not rp.department_id:
        return True
    if rp.role == 'hod':
        # HOD only when Exam Credit DR is ON for their department's academic semester.
        from core.views import get_admin_department

        dept = get_admin_department(request)
        return exam_credit_dr_enabled_for_department(dept)
    return False


def _admin_ok(request):
    return can_access_exam_credit_dr_admin(request)


def _ec_scope(request) -> dict:
    from core.semester_scope import (
        departments_for_institute_semester,
        get_active_institute_semester,
        get_managed_institute_semester,
        is_full_institute_super_admin,
    )

    getp = request.GET
    postp = request.POST

    def _param(key: str) -> str:
        return (getp.get(key) or postp.get(key) or '').strip()

    try:
        rp = request.user.role_profile
        role_dept_id = rp.department_id if rp.role == 'hod' else None
    except Exception:
        role_dept_id = None

    if role_dept_id:
        # Exam Credit DR only: HOD sees every department in their academic semester
        # (NT DR stays department-scoped). Faculty listed once per short_name.
        dept = Department.objects.filter(pk=role_dept_id).select_related('institute_semester').first()
        if not dept:
            return _empty_ec_scope()
        sem = getattr(dept, 'institute_semester', None)
        departments = list(departments_for_institute_semester(sem)) if sem else [dept]
        if not departments:
            departments = [dept]
        return {
            'kind': 'hod_semester',
            'departments': departments,
            'semester_choices': [],
            'managed_semester': sem,
            'selected_semester_id': str(sem.pk) if sem else str(dept.institute_semester_id or ''),
            'selected_department_id': 'all',
            'effective_department': dept,
            'home_department': dept,
            'all_departments': True,
            'hod_semester_wide': True,
            'show_semester_dropdown': False,
            'show_department_dropdown': False,
            'show_all_departments_option': False,
        }

    managed = get_managed_institute_semester(request)
    full_super = is_full_institute_super_admin(request)
    semester_options: list[InstituteSemester] = []

    if full_super:
        semester_options = list(InstituteSemester.objects.order_by('-sort_order', '-pk'))
        sem_raw = _param('institute_semester_id')
        if sem_raw.isdigit():
            sel_sem = InstituteSemester.objects.filter(pk=int(sem_raw)).first()
        else:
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
    dept_raw = _param('department_id')
    all_depts = dept_raw == 'all' and len(departments) > 1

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
    if not effective and departments:
        sid_sess = request.session.get('admin_department_id')
        effective = next((d for d in departments if str(d.pk) == str(sid_sess)), None)
    if not effective and departments:
        effective = departments[0]
    if effective and selected_department_id != 'all':
        selected_department_id = str(effective.pk)
        request.session['admin_department_id'] = effective.pk

    return {
        'kind': 'selectable',
        'departments': departments,
        'semester_choices': semester_options,
        'managed_semester': managed,
        'selected_semester_id': selected_semester_id,
        'selected_department_id': selected_department_id,
        'effective_department': effective,
        'home_department': effective,
        'all_departments': all_depts,
        'hod_semester_wide': False,
        'show_semester_dropdown': full_super,
        'show_department_dropdown': len(departments) > 1,
        'show_all_departments_option': len(departments) > 1 and (full_super or managed is not None),
    }


def _empty_ec_scope() -> dict:
    return {
        'kind': 'department_fixed',
        'departments': [],
        'semester_choices': [],
        'managed_semester': None,
        'selected_semester_id': '',
        'selected_department_id': '',
        'effective_department': None,
        'home_department': None,
        'all_departments': False,
        'hod_semester_wide': False,
        'show_semester_dropdown': False,
        'show_department_dropdown': False,
        'show_all_departments_option': False,
    }


def _scope_query_suffix(scope: dict) -> str:
    parts = []
    if scope.get('selected_semester_id') and (
        scope.get('show_semester_dropdown') or scope.get('managed_semester')
    ):
        parts.append(f'institute_semester_id={scope["selected_semester_id"]}')
    if scope.get('selected_department_id') == 'all':
        parts.append('department_id=all')
    elif scope.get('selected_department_id'):
        parts.append(f'department_id={scope["selected_department_id"]}')
    return ('?' + '&'.join(parts)) if parts else ''


def _redirect_ec(view_name: str, scope: dict | None = None, extra_query: str = ''):
    from django.urls import reverse

    suffix = _scope_query_suffix(scope or {})
    extra_query = (extra_query or '').lstrip('?&')
    if extra_query:
        suffix = suffix + ('&' if suffix else '?') + extra_query
    return redirect(reverse(view_name) + suffix)


def _resolve_admin_dept(request, scope: dict | None = None):
    scope = scope or _ec_scope(request)
    dept = scope.get('effective_department')
    if dept:
        return dept, scope
    messages.error(request, 'Select a department first.')
    return None, scope


def _faculty_user(request):
    from core.views import get_faculty_user

    return get_faculty_user(request)


def _faculty_dept(request, fac):
    from core.faculty_scope import get_faculty_working_department

    return get_faculty_working_department(request) or (fac.department if fac else None)


def _parse_date(raw: str | None):
    raw = (raw or '').strip()
    if not raw:
        return None
    try:
        return datetime.strptime(raw, '%Y-%m-%d').date()
    except ValueError:
        return None


def _dec(raw) -> Decimal:
    try:
        return Decimal(str(raw or '0').strip() or '0')
    except Exception:
        return Decimal('0')


def _int(raw) -> int:
    try:
        return max(0, int(str(raw or '0').strip() or 0))
    except (TypeError, ValueError):
        return 0


def get_or_create_period(dept) -> ExamCreditDrPeriod:
    period, _ = ExamCreditDrPeriod.objects.get_or_create(
        department=dept,
        defaults={'lock_hour': 14, 'lock_minute': 45, 'lock_enabled': True},
    )
    return period


def period_dates(period: ExamCreditDrPeriod) -> list:
    if not period.start_date or not period.end_date:
        return []
    out = []
    d = period.start_date
    while d <= period.end_date:
        out.append(d)
        d += timedelta(days=1)
    return out


def is_exam_credit_dr_locked(period: ExamCreditDrPeriod, target_date, *, is_hod: bool = False) -> bool:
    if not period.start_date or not period.end_date:
        return True
    if target_date < period.start_date or target_date > period.end_date:
        return True
    if is_hod:
        return False
    if not period.lock_enabled:
        return False
    now_ist = timezone.now().astimezone(IST)
    today = now_ist.date()
    if target_date < today:
        return True
    if target_date > today:
        return False
    lock_m = period.lock_hour * 60 + period.lock_minute
    now_m = now_ist.hour * 60 + now_ist.minute
    return now_m >= lock_m


def lock_label(period: ExamCreditDrPeriod) -> str:
    if not period.lock_enabled:
        return 'Lock disabled'
    return f'{period.lock_hour:02d}:{period.lock_minute:02d} IST'


def _dept_faculties(dept):
    from core.faculty_scope import faculty_queryset_for_department_listing

    return faculty_queryset_for_department_listing(dept)


def _dept_faculty_list(dept) -> list:
    return dedupe_faculties_by_short_name(list(_dept_faculties(dept)))


def _scope_is_semester_wide(scope: dict | None) -> bool:
    scope = scope or {}
    return bool(scope.get('all_departments') or scope.get('hod_semester_wide'))


def _scope_departments(scope: dict | None, fallback_dept=None) -> list:
    scope = scope or {}
    depts = list(scope.get('departments') or [])
    if depts:
        return depts
    return [fallback_dept] if fallback_dept else []


def _faculties_raw_for_scope(scope: dict | None, dept) -> list:
    if _scope_is_semester_wide(scope):
        out = []
        for d in _scope_departments(scope, dept):
            out.extend(list(_dept_faculties(d)))
        return out
    return list(_dept_faculties(dept)) if dept else []


def _faculty_list_for_scope(scope: dict | None, dept) -> list:
    return dedupe_faculties_by_short_name(_faculties_raw_for_scope(scope, dept))


def _entry_department_ids(scope: dict | None, dept) -> list[int]:
    if _scope_is_semester_wide(scope):
        return [d.pk for d in _scope_departments(scope, dept)]
    return [dept.pk] if dept else []


def _export_scope_label(scope: dict | None, dept) -> str:
    """Filename / workbook banner label: semester name when HOD/admin sees all depts."""
    scope = scope or {}
    if _scope_is_semester_wide(scope):
        sem = scope.get('managed_semester')
        if sem is None and dept is not None:
            sem = getattr(dept, 'institute_semester', None)
        label = (getattr(sem, 'label', None) or '').strip()
        if label:
            return label
        return 'All_Departments'
    return (dept.name if dept else 'ExamCreditDR')


def _faculty_in_dept(dept, faculty_id):
    try:
        fid = int(faculty_id)
    except (TypeError, ValueError):
        return None
    return _dept_faculties(dept).filter(pk=fid).first()


def _resolve_faculty_in_scope(scope: dict | None, home_dept, faculty_id):
    """
    Find faculty in scope departments (semester-wide for HOD Exam DR).
    Returns (faculty, entry_department) — entry_department is always a department in scope
    (never a legacy twin division outside the open semester).
    """
    from core.models import Faculty

    try:
        fid = int(faculty_id)
    except (TypeError, ValueError):
        return None, None

    depts = (
        _scope_departments(scope, home_dept)
        if _scope_is_semester_wide(scope)
        else ([home_dept] if home_dept else [])
    )
    dept_ids = {d.pk for d in depts if d}

    def _entry_dept_for(fac, preferred_dept):
        if fac and getattr(fac, 'department_id', None) in dept_ids:
            return fac.department
        return preferred_dept

    for d in depts:
        fac = _faculty_in_dept(d, fid)
        if fac:
            return fac, _entry_dept_for(fac, d)

    fac = Faculty.objects.filter(pk=fid).select_related('department', 'department__institute_semester').first()
    if not fac:
        return None, None
    if fac.department_id in dept_ids:
        return fac, fac.department

    # Same short_name twin in a semester department
    key = faculty_merge_key(fac)
    if key:
        for d in depts:
            for twin in _dept_faculties(d):
                if faculty_merge_key(twin) == key:
                    return twin, _entry_dept_for(twin, d)
    return None, None


def _find_entry_in_scope(scope, home_dept, fac, report_date):
    """Locate an Exam Credit DR entry for this person (any twin / semester dept)."""
    if not fac or not report_date:
        return None
    dept_ids = _entry_department_ids(scope, home_dept)
    if not dept_ids:
        return None
    raw = _faculties_raw_for_scope(scope, home_dept)
    ids_by_sn = faculty_ids_by_short_name(raw)
    twin_ids = ids_by_sn.get(faculty_merge_key(fac), {fac.pk}) or {fac.pk}
    twin_ids = set(twin_ids) | {fac.pk}
    hit = (
        ExamCreditDrEntry.objects.filter(
            faculty_id__in=twin_ids,
            department_id__in=dept_ids,
            report_date=report_date,
        )
        .select_related('faculty', 'department', 'attributed_hod')
        .order_by('pk')
        .first()
    )
    if hit:
        return hit
    # Exact unique-key fallback (scope listing can miss a twin / dept edge case).
    home_id = getattr(home_dept, 'pk', None) or getattr(getattr(fac, 'department', None), 'pk', None)
    if home_id:
        hit = (
            ExamCreditDrEntry.objects.filter(
                faculty_id=fac.pk,
                department_id=home_id,
                report_date=report_date,
            )
            .select_related('faculty', 'department', 'attributed_hod')
            .first()
        )
        if hit:
            return hit
    return (
        ExamCreditDrEntry.objects.filter(
            faculty_id=fac.pk,
            report_date=report_date,
        )
        .select_related('faculty', 'department', 'attributed_hod')
        .order_by('pk')
        .first()
    )


def _ensure_exam_credit_entry(fac, entry_dept, report_date):
    """Load or create the unique (faculty, department, date) row — never double-insert."""
    entry = ExamCreditDrEntry.objects.filter(
        faculty=fac,
        department=entry_dept,
        report_date=report_date,
    ).select_related('faculty', 'department', 'attributed_hod').first()
    if entry:
        return entry
    entry, _created = ExamCreditDrEntry.objects.get_or_create(
        faculty=fac,
        department=entry_dept,
        report_date=report_date,
    )
    return entry


def _copy_exam_credit_hod_fields(src, dest) -> None:
    """Copy HOD-section fields (+ attribution) from a legacy twin entry onto the in-scope row."""
    if not src or not dest or src.pk == dest.pk:
        return
    for f in HOD_DEC_FIELDS + HOD_TEXT_FIELDS:
        setattr(dest, f, getattr(src, f, None))
    dest.hod_leave_count = getattr(src, 'hod_leave_count', None)
    dest.hod_delay_days = getattr(src, 'hod_delay_days', None)
    dest.hod_on_leave = getattr(src, 'hod_on_leave', False)
    dest.attributed_hod_id = getattr(src, 'attributed_hod_id', None)
    dest.attributed_hod_ids = list(getattr(src, 'attributed_hod_ids', None) or [])
    dest.hod_updated_by = getattr(src, 'hod_updated_by', None)
    dest.hod_updated_at = getattr(src, 'hod_updated_at', None)
    for f in FACULTY_INT_FIELDS + FACULTY_DEC_FIELDS + FACULTY_TEXT_FIELDS:
        if hasattr(dest, f) and hasattr(src, f):
            cur = getattr(dest, f, None)
            empty = cur in (None, '', 0, Decimal('0'))
            if empty:
                setattr(dest, f, getattr(src, f, None))


class _EntryFacultyKeyProxy:
    """Read-only view of an entry keyed under a representative faculty_id (Excel twin match)."""

    __slots__ = ('_entry', 'faculty_id')

    def __init__(self, entry, faculty_id: int):
        self._entry = entry
        self.faculty_id = faculty_id

    def __getattr__(self, name):
        return getattr(self._entry, name)


def _align_entries_to_faculty_reps(faculties, faculties_raw, entries) -> list:
    """One entry per (representative faculty, date) so Excel twin lookup works."""
    ids_by_sn = faculty_ids_by_short_name(faculties_raw)
    twin_to_rep: dict[int, object] = {}
    for fac in faculties:
        for tid in ids_by_sn.get(faculty_merge_key(fac), {fac.pk}):
            twin_to_rep[tid] = fac

    by_key: dict[tuple, object] = {}
    for e in entries:
        rep = twin_to_rep.get(e.faculty_id)
        if rep is None:
            continue
        key = (rep.pk, e.report_date)
        if key in by_key:
            continue
        if e.faculty_id == rep.pk:
            by_key[key] = e
        else:
            by_key[key] = _EntryFacultyKeyProxy(e, rep.pk)
    return list(by_key.values())


def _apply_fields(entry, post, field_names: tuple[str, ...]):
    int_set = set(FACULTY_INT_FIELDS)
    dec_set = set(FACULTY_DEC_FIELDS)
    text_set = set(FACULTY_TEXT_FIELDS)
    for f in field_names:
        if f in int_set:
            setattr(entry, f, _int(post.get(f)))
        elif f in dec_set:
            setattr(entry, f, _dec(post.get(f)))
        elif f in text_set:
            setattr(entry, f, (post.get(f) or '').strip())


def _apply_supervision_from_post(entry, post):
    from core.exam_credit_dr_supervision import apply_supervision_lines_to_entry, normalize_supervision_lines

    apply_supervision_lines_to_entry(
        entry, normalize_supervision_lines(post.get('supervision_lines_json'))
    )


def _supervision_initial_for_template(entry) -> list:
    from core.exam_credit_dr_supervision import empty_line, lines_from_entry

    lines = lines_from_entry(entry)
    return lines if lines else [empty_line()]


def _apply_faculty_post(entry, post, section: str = '', sub: str = ''):
    """Apply all faculty fields, or only the active section/sub on drill-down save."""
    if section == 'theory' and sub == 'supervision':
        _apply_supervision_from_post(entry, post)
        return
    if section == 'theory' and sub:
        key = f'theory:{sub}'
        fields = SECTION_FIELDS.get(key)
        if fields:
            _apply_fields(entry, post, fields)
            return
    if section and section in SECTION_FIELDS:
        _apply_fields(entry, post, SECTION_FIELDS[section])
        return
    # Full form (HOD edit faculty) — supervision blocks + remaining scalars
    if 'supervision_lines_json' in post:
        _apply_supervision_from_post(entry, post)
        skip = {
            'supervision_description',
            'assigned_supervision_count',
            'session',
            'block_no',
            'room_no',
            'duty_type',
            'proxy_swap_faculty',
            'supervision_t1_t3_count',
            'supervision_t4_count',
            'supervision_rem_count',
        }
        fields = tuple(
            f
            for f in (FACULTY_INT_FIELDS + FACULTY_DEC_FIELDS + FACULTY_TEXT_FIELDS)
            if f not in skip
        )
        _apply_fields(entry, post, fields)
        return
    _apply_fields(entry, post, FACULTY_INT_FIELDS + FACULTY_DEC_FIELDS + FACULTY_TEXT_FIELDS)


def _apply_hod_post(entry, post, user, period: ExamCreditDrPeriod | None = None, *, scope: dict | None = None):
    from core.models import Faculty

    entry.hod_leave_count = max(Decimal('0'), _dec(post.get('hod_leave_count')))
    entry.hod_delay_days = _int(post.get('hod_delay_days'))
    for f in HOD_DEC_FIELDS:
        setattr(entry, f, _dec(post.get(f)))
    for f in HOD_TEXT_FIELDS:
        setattr(entry, f, (post.get(f) or '').strip())
    entry.hod_on_leave = bool(
        entry.hod_leave_count
        or (entry.hod_leave_taken or '').strip()
        or entry.hod_leave_credit
    )
    allowed_ids = attributed_hod_allowed_ids(scope or {})
    # Multi-select: attributed_hod_ids[]; keep single attributed_hod_id as fallback.
    raw_list = []
    if hasattr(post, 'getlist'):
        raw_list = list(post.getlist('attributed_hod_ids') or [])
    if not raw_list:
        single = (post.get('attributed_hod_id') or '').strip()
        if single:
            raw_list = [single]
    selected_ids: list[int] = []
    seen: set[int] = set()
    for raw in raw_list:
        raw = (raw or '').strip()
        if not raw.isdigit():
            continue
        fid = int(raw)
        if fid in allowed_ids and fid not in seen:
            seen.add(fid)
            selected_ids.append(fid)
    default = default_hod_faculty(entry.department, period)
    if not selected_ids and default:
        selected_ids = [default.pk]
    entry.attributed_hod_ids = selected_ids
    if selected_ids:
        entry.attributed_hod = Faculty.objects.filter(pk=selected_ids[0]).first()
    else:
        entry.attributed_hod = default
    entry.hod_updated_by = user
    entry.hod_updated_at = timezone.now()


def _hod_attribution_map(dept, report_date, period: ExamCreditDrPeriod) -> dict[int, Decimal]:
    totals, _sources = build_hod_attribution_for_date(dept, report_date, period)
    return totals


def _hod_attribution_sources_map(dept, report_date, period: ExamCreditDrPeriod) -> dict[int, list]:
    _totals, sources = build_hod_attribution_for_date(dept, report_date, period)
    return sources


def _hod_attribution_for_faculty_by_date(fac, dept, period, start, end) -> dict:
    return build_hod_attribution_for_faculty_range(fac, start=start, end=end, home_dept=dept)


def _attribution_plus_for_faculty_ids(attr_map: dict[int, Decimal], twin_ids: set[int]) -> Decimal:
    for oid in twin_ids:
        amt = attr_map.get(oid)
        if amt:
            return amt
    return Decimal('0')


def build_faculty_cumulative_credit_history(fac, dept, period: ExamCreditDrPeriod, today) -> dict:
    empty = {
        'cumulative_total': Decimal('0'),
        'cumulative_faculty': Decimal('0'),
        'cumulative_hod': Decimal('0'),
        'credit_days': [],
        'through_date': today,
        'from_date': period.start_date,
        'day_count': 0,
    }
    if not period.start_date:
        return empty
    end = min(today, period.end_date or today)
    start = period.start_date
    if end < start:
        return empty

    entries_by_date = {
        e.report_date: e
        for e in ExamCreditDrEntry.objects.filter(
            faculty=fac,
            department=dept,
            report_date__gte=start,
            report_date__lte=end,
        ).select_related('attributed_hod')
    }
    attr_by_date = _hod_attribution_for_faculty_by_date(fac, dept, period, start, end)
    all_dates = set(entries_by_date.keys()) | {d for d, v in attr_by_date.items() if v}

    credit_days: list[dict] = []
    cum_total = cum_fac = cum_hod = Decimal('0')
    zero = Decimal('0')
    for d in sorted(all_dates, reverse=True):
        entry = entries_by_date.get(d)
        bd = breakdown_from_values(values_from_entry(entry) if entry else {})
        plus = attr_by_date.get(d, zero) or zero
        fac_part = bd.get('faculty_credit', zero) or zero
        hod_part = (bd.get('hod_credit', zero) or zero) + plus
        total = (bd.get('total', zero) or zero) + plus
        if fac_part == zero and hod_part == zero and total == zero:
            continue
        cum_total += total
        cum_fac += fac_part
        cum_hod += hod_part
        credit_days.append(
            {
                'date': d,
                'entry': entry,
                'bd': bd,
                'hod_attributed_plus': plus,
                'total_with_hod': total,
            }
        )

    return {
        'cumulative_total': cum_total,
        'cumulative_faculty': cum_fac,
        'cumulative_hod': cum_hod,
        'credit_days': credit_days,
        'through_date': end,
        'from_date': start,
        'day_count': len(credit_days),
    }


def _has_detail_value(val) -> bool:
    if val is None:
        return False
    if isinstance(val, str):
        return bool(val.strip())
    try:
        return Decimal(str(val)) != 0
    except Exception:
        return bool(val)


def _fmt_detail_credit(val) -> str:
    if val is None or val == '':
        return ''
    try:
        n = Decimal(str(val))
    except Exception:
        return str(val)
    if n == 0:
        return ''
    return format_credit(n)


def _detail_sections_for_row(
    entry,
    bd,
    *,
    hod_attributed_plus: Decimal = Decimal('0'),
    hod_attribution_sources: list | None = None,
) -> list[dict]:
    """Expand panel: every field faculty filled, grouped by main → sub-section."""
    e = entry
    get = lambda name, default='': getattr(e, name, default) if e else default
    sections: list[dict] = []

    def add_section(title: str, section_credit, rows: list[tuple], theme: str = 'theory'):
        filtered = []
        for label, val, cr in rows:
            if not _has_detail_value(val) and not _has_detail_value(cr):
                continue
            filtered.append(
                (label, str(val).strip() if val not in (None, '') else '—', _fmt_detail_credit(cr))
            )
        cr = section_credit if section_credit and section_credit != 0 else None
        if filtered or cr:
            sections.append({'title': title, 'credit': cr, 'rows': filtered, 'theme': theme})

    # Theory — Supervision: one detail block per duty line faculty filled
    from core.exam_credit_dr_supervision import lines_from_entry, supervision_line_credit

    sup_lines = lines_from_entry(e)
    if len(sup_lines) <= 1:
        line0 = sup_lines[0] if sup_lines else {}
        add_section(
            'Theory — Supervision',
            bd.get('supervision'),
            [
                ('Description', line0.get('description') or get('supervision_description'), ''),
                ('Assigned supervision count', line0.get('assigned_count', get('assigned_supervision_count', 0)), ''),
                ('Session', line0.get('session') or get('session'), ''),
                ('Block no.', line0.get('block_no') or get('block_no'), ''),
                ('Room no.', line0.get('room_no') or get('room_no'), ''),
                ('Duty type', line0.get('duty_type') or get('duty_type'), ''),
                ('Proxy / swap faculty', line0.get('proxy_swap_faculty') or get('proxy_swap_faculty'), ''),
                ('T1–T3 count (×1)', line0.get('t1_t3_count', get('supervision_t1_t3_count', 0)), ''),
                ('T4 count (×1.5)', line0.get('t4_count', get('supervision_t4_count', 0)), ''),
                ('Remedial count (×2)', line0.get('rem_count', get('supervision_rem_count', 0)), ''),
                ('Supervision credit', '', bd.get('supervision')),
            ],
            'theory',
        )
    else:
        for i, line in enumerate(sup_lines, start=1):
            line_cr = supervision_line_credit(line)
            add_section(
                f'Theory — Supervision #{i}',
                line_cr,
                [
                    ('Description', line.get('description'), ''),
                    ('Assigned supervision count', line.get('assigned_count', 0), ''),
                    ('Session', line.get('session'), ''),
                    ('Block no.', line.get('block_no'), ''),
                    ('Room no.', line.get('room_no'), ''),
                    ('Duty type', line.get('duty_type'), ''),
                    ('Proxy / swap faculty', line.get('proxy_swap_faculty'), ''),
                    ('T1–T3 count (×1)', line.get('t1_t3_count', 0), ''),
                    ('T4 count (×1.5)', line.get('t4_count', 0), ''),
                    ('Remedial count (×2)', line.get('rem_count', 0), ''),
                    ('Supervision credit', '', line_cr),
                ],
                'theory',
            )
    add_section(
        'Theory — Exam Coordination',
        bd.get('coordination'),
        [
            ('Description', get('coordination_description'), ''),
            ('Blocks T1–T3 / Rem (×0.25)', get('coord_blocks_t1_t3_rem', 0), ''),
            ('Blocks T4 (×0.4)', get('coord_blocks_t4', 0), ''),
            ('Paper showing coordination credit', get('paper_showing_coord_credit', 0), get('paper_showing_coord_credit', 0)),
            (
                'Paper verification coordination credit',
                get('paper_verification_coord_credit', 0),
                get('paper_verification_coord_credit', 0),
            ),
            ('Exam Coordination credit', '', bd.get('coordination')),
        ],
        'theory',
    )
    add_section(
        'Theory — QP Setting',
        bd.get('qp_setting'),
        [
            ('Description', get('qp_setting_description'), ''),
            ('QP setting T1–T3 credit', get('qp_setting_t1_t3_credit', 0), get('qp_setting_t1_t3_credit', 0)),
            ('QP setting T4 credit', get('qp_setting_t4_credit', 0), get('qp_setting_t4_credit', 0)),
            ('QP setting Remedial credit', get('qp_setting_rem_credit', 0), get('qp_setting_rem_credit', 0)),
            ('QP setting credit', '', bd.get('qp_setting')),
        ],
        'theory',
    )
    add_section(
        'Theory — QP Solution',
        bd.get('qp_solution'),
        [
            ('Description', get('qp_solution_description'), ''),
            ('QP solution T1–T3 credit', get('qp_solution_t1_t3_credit', 0), get('qp_solution_t1_t3_credit', 0)),
            ('QP solution T4 credit', get('qp_solution_t4_credit', 0), get('qp_solution_t4_credit', 0)),
            ('QP solution Remedial credit', get('qp_solution_rem_credit', 0), get('qp_solution_rem_credit', 0)),
            ('QP solution credit', '', bd.get('qp_solution')),
        ],
        'theory',
    )
    add_section(
        'Theory — Evaluation',
        bd.get('evaluation'),
        [
            ('Description', get('evaluation_description'), ''),
            ('Evaluation T1–T3 credit', get('eval_t1_t3_credit', 0), get('eval_t1_t3_credit', 0)),
            ('Evaluation T4 credit', get('eval_t4_credit', 0), get('eval_t4_credit', 0)),
            ('Evaluation Remedial credit', get('eval_rem_credit', 0), get('eval_rem_credit', 0)),
            ('Evaluation credit', '', bd.get('evaluation')),
        ],
        'theory',
    )
    add_section(
        'Theory — Paper showing',
        bd.get('showing'),
        [
            ('Description', get('answerbook_showing_description'), ''),
            ('Paper showing credit', get('answerbook_showing_credit', 0), bd.get('showing')),
        ],
        'theory',
    )
    add_section(
        'Theory — Verified paper',
        bd.get('verified'),
        [
            ('Description', get('verified_description'), ''),
            ('Verified paper T1–T3 count (÷100)', get('verified_t1_t3_count', 0), ''),
            ('Verified paper T4 count (×1.5 ÷100)', get('verified_t4_count', 0), ''),
            ('Verified paper credit', '', bd.get('verified')),
        ],
        'theory',
    )
    # Roll-up Theory total when any theory sub has credit but we still want overall visible
    theory_cr = bd.get('theory')
    if theory_cr and theory_cr != 0 and not any(
        s['title'].startswith('Theory —') for s in sections
    ):
        add_section('Theory', theory_cr, [('Theory credit', '', theory_cr)], 'theory')

    add_section(
        'Practical (EPE)',
        bd.get('practical'),
        [
            ('Practical description', get('practical_description'), ''),
            ('EPE evaluation description', get('ipe_eval_description'), ''),
            ('EPE evaluation credit', get('ipe_eval_credit', 0), get('ipe_eval_credit', 0)),
            ('EPE coordination description', get('ipe_coord_description'), ''),
            ('EPE coordination credit', get('ipe_coord_credit', 0), get('ipe_coord_credit', 0)),
        ],
        'practical',
    )
    add_section(
        'Stay back',
        bd.get('stayback_total'),
        [
            ('Stay back description', get('ewh_description'), ''),
            ('Stay back hours', get('ewh_hours', 0), ''),
            ('Stay back credit (hours ÷ 5)', '', bd.get('ewh')),
            ('Defined Stay back description', get('defined_stayback_description'), ''),
            ('Defined Stay back hours', get('defined_stayback_hours', 0), ''),
            ('Defined Stay back credit (hours ÷ 3)', '', bd.get('defined_stayback')),
        ],
        'ewh',
    )

    if e:
        hod_rows = []
        if get('hod_leave_count') or get('hod_leave_taken') or _has_detail_value(get('hod_leave_credit', 0)):
            lc = hod_field_credit('hod_leave_credit', get('hod_leave_credit', 0))
            leave_label = get('hod_leave_count', 0)
            if get('hod_leave_taken'):
                leave_label = f'{leave_label} — {get("hod_leave_taken")}' if leave_label else get('hod_leave_taken')
            hod_rows.append(('Leave taken', leave_label or '—', lc))
        for label, desc_f, cr_f in (
            ('Error in work', 'hod_error_desc', 'hod_error_credit'),
            ('Delay in work', 'hod_delay_desc', 'hod_delay_credit'),
            ('HOD comment', 'hod_comment_desc', 'hod_comment_credit'),
            ('Extra work', 'hod_extra_desc', 'hod_extra_credit'),
            ('Refusal', 'hod_refusal_desc', 'hod_refusal_credit'),
        ):
            if get(desc_f) or _has_detail_value(get(cr_f, 0)):
                hod_rows.append((label, get(desc_f) or '—', hod_field_credit(cr_f, get(cr_f, 0))))
        if _has_detail_value(get('hod_argument_credit', 0)):
            hod_rows.append(
                ('Argument', '—', hod_field_credit('hod_argument_credit', get('hod_argument_credit', 0)))
            )
        if get('hod_other_hod_initials') or _has_detail_value(get('hod_other_minus', 0)) or _has_detail_value(
            get('hod_other_plus', 0)
        ):
            note = get('hod_other_hod_initials') or '—'
            hod_rows.append(
                ('Other HOD minus', note, hod_field_credit('hod_other_minus', get('hod_other_minus', 0)))
            )
            if _has_detail_value(get('hod_other_plus', 0)):
                hod_rows.append(
                    ('Other HOD plus', note, hod_field_credit('hod_other_plus', get('hod_other_plus', 0)))
                )
        from core.exam_credit_dr_hod import entry_attributed_hod_ids

        attr_ids = entry_attributed_hod_ids(e)
        if attr_ids:
            from core.models import Faculty as _Fac

            labels = []
            by_id = {
                f.pk: f
                for f in _Fac.objects.filter(pk__in=attr_ids).only('pk', 'short_name', 'full_name')
            }
            for hid in attr_ids:
                f = by_id.get(hid)
                if f:
                    labels.append((f.short_name or f.full_name or str(hid)).strip())
                else:
                    labels.append(str(hid))
            hod_rows.append(
                (
                    'Attributed to HOD' + ('s' if len(labels) > 1 else ''),
                    ', '.join(labels),
                    '',
                )
            )
        add_section('HOD section', bd.get('hod_credit'), hod_rows, 'hod')

    if hod_attributed_plus and hod_attributed_plus > 0:
        src_rows = []
        for src in hod_attribution_sources or []:
            who = src.get('faculty_short') or src.get('faculty_name') or 'Faculty'
            dept_nm = src.get('department_name') or ''
            reason = src.get('reason') or 'Faculty minus -> HOD plus'
            label = f'{who} ({dept_nm})' if dept_nm else who
            src_rows.append((label, reason, f'+{format_credit(src.get("minus") or 0)}'))
        if not src_rows:
            src_rows = [
                (
                    'From faculty minus credits',
                    'Credited to this HOD name',
                    f'+{format_credit(hod_attributed_plus)}',
                )
            ]
        sections.append(
            {
                'title': 'HOD name credit (plus from attributed minus)',
                'credit': hod_attributed_plus,
                'theme': 'total',
                'rows': src_rows,
            }
        )
    return sections


def _entry_redirect_qs(selected, section='', sub=''):
    parts = [f'date={selected.isoformat()}']
    if section:
        parts.append(f'section={section}')
    if sub:
        parts.append(f'sub={sub}')
    return '?' + '&'.join(parts)


@login_required
def faculty_exam_credit_dr_entry(request):
    from core.views import _faculty_portal_guard_redirect, user_can_faculty

    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_exam_credit_dr_entry')
    if blocked:
        return blocked
    fac = _faculty_user(request)
    if not fac:
        return redirect('accounts:role_redirect')
    dept = _faculty_dept(request, fac)
    if not dept:
        messages.error(request, 'No working division selected.')
        return redirect('core:faculty_dashboard')
    period = get_or_create_period(dept)
    dates = period_dates(period)
    selected = _parse_date(request.GET.get('date') or request.POST.get('report_date'))
    section = (request.GET.get('section') or request.POST.get('section') or '').strip().lower()
    sub = (request.GET.get('sub') or request.POST.get('sub') or '').strip().lower()
    if section == 'defined_ewh':
        section = 'ewh'
    if section and section not in SECTIONS:
        section = ''
    if section != 'theory' or sub not in THEORY_SUBS:
        if section != 'theory':
            sub = ''
        elif sub not in THEORY_SUBS:
            sub = ''

    today = timezone.now().astimezone(IST).date()
    if selected is None:
        if today in dates:
            selected = today
        elif dates:
            selected = min(dates, key=lambda d: abs((d - today).days))
    locked = True
    in_range = bool(selected and dates and period.start_date <= selected <= period.end_date)
    if in_range:
        locked = is_exam_credit_dr_locked(period, selected)

    entry = None
    if selected and in_range:
        entry = ExamCreditDrEntry.objects.filter(
            faculty=fac, department=dept, report_date=selected
        ).first()

    if request.method == 'POST' and selected and in_range:
        if locked:
            messages.error(
                request,
                f'Entry is locked for {selected.strftime("%d %b %Y")}. Lock time is {lock_label(period)}.',
            )
            return redirect(request.path + _entry_redirect_qs(selected, section, sub))
        if entry is None:
            entry = _ensure_exam_credit_entry(fac, dept, selected)
        _apply_faculty_post(entry, request.POST, section=section, sub=sub)
        apply_credits(entry)
        entry.save()
        messages.success(
            request,
            f'Exam Credit DR saved for {selected.strftime("%d %b %Y")}. '
            f'Total: {format_credit(entry.total_exam_credit)}',
        )
        return redirect(request.path + _entry_redirect_qs(selected, section, sub))

    bd = breakdown_from_values(values_from_entry(entry) if entry else {})
    cumulative = build_faculty_cumulative_credit_history(fac, dept, period, today)
    day_hod_plus = Decimal('0')
    if selected and in_range:
        day_hod_plus = (
            _hod_attribution_for_faculty_by_date(fac, dept, period, selected, selected).get(
                selected, Decimal('0')
            )
            or Decimal('0')
        )
    day_total = (bd.get('total') or Decimal('0')) + day_hod_plus
    day_hod_part = (bd.get('hod_credit') or Decimal('0')) + day_hod_plus

    view_mode = 'landing'
    if section == 'theory' and not sub:
        view_mode = 'theory_subs'
    elif section == 'theory' and sub:
        view_mode = 'form'
    elif section in ('practical', 'ewh'):
        view_mode = 'form'

    return render(
        request,
        'core/exam_credit_dr/faculty_entry.html',
        {
            'faculty': fac,
            'department': dept,
            'period': period,
            'dates': dates,
            'selected_date': selected,
            'locked': locked,
            'in_range': in_range,
            'lock_label': lock_label(period),
            'entry': entry or ExamCreditDrEntry(),
            'bd': bd,
            'day_hod_plus': day_hod_plus,
            'day_hod_part': day_hod_part,
            'day_total': day_total,
            'cumulative': cumulative,
            'rules': RULES,
            'section': section,
            'sub': sub,
            'view_mode': view_mode,
            'supervision_initial': _supervision_initial_for_template(entry),
        },
    )


def _faculty_semester_scope(dept) -> dict:
    """Faculty Department table: all departments under the working division's semester."""
    from core.semester_scope import departments_for_institute_semester

    sem = getattr(dept, 'institute_semester', None)
    departments = list(departments_for_institute_semester(sem)) if sem else [dept]
    if not departments:
        departments = [dept]
    return {
        'kind': 'faculty_semester',
        'departments': departments,
        'semester_choices': [],
        'managed_semester': sem,
        'selected_semester_id': str(sem.pk) if sem else str(getattr(dept, 'institute_semester_id', '') or ''),
        'selected_department_id': 'all',
        'effective_department': dept,
        'home_department': dept,
        'all_departments': True,
        'hod_semester_wide': True,
        'show_semester_dropdown': False,
        'show_department_dropdown': False,
        'show_all_departments_option': False,
    }


@login_required
def faculty_exam_credit_dr_department(request):
    from core.views import _faculty_portal_guard_redirect, user_can_faculty

    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_exam_credit_dr_department')
    if blocked:
        return blocked
    fac = _faculty_user(request)
    if not fac:
        return redirect('accounts:role_redirect')
    dept = _faculty_dept(request, fac)
    if not dept:
        messages.error(request, 'No working division selected.')
        return redirect('core:faculty_dashboard')
    # Same idea as HOD Exam Credit DR: one list for every department in this semester
    scope = _faculty_semester_scope(dept)
    return _details_page(
        request,
        dept,
        template='core/exam_credit_dr/faculty_department.html',
        is_hod=False,
        scope=scope,
    )


@login_required
def hod_exam_credit_dr_hub(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    weeks = (
        iso_weeks_in_range(period.start_date, period.end_date)
        if period.start_date and period.end_date
        else []
    )
    n_fac = len(_faculty_list_for_scope(scope, dept))
    dept_ids = _entry_department_ids(scope, dept)
    n_rows = (
        ExamCreditDrEntry.objects.filter(department_id__in=dept_ids).count()
        if dept_ids
        else 0
    )
    scope_label = _export_scope_label(scope, dept)
    from core.exam_credit_dr_leaderboard import can_access_exam_credit_dr_leaderboard
    from core.semester_scope import is_full_institute_super_admin

    return render(
        request,
        'core/exam_credit_dr/hod_hub.html',
        {
            'department': dept,
            'period': period,
            'lock_label': lock_label(period),
            'weeks': weeks,
            'n_fac': n_fac,
            'n_rows': n_rows,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'scope_label': scope_label,
            'semester_wide': _scope_is_semester_wide(scope),
            'show_leaderboard': can_access_exam_credit_dr_leaderboard(request),
            'show_dummy_fill': is_full_institute_super_admin(request),
        },
    )


@login_required
def hod_exam_credit_dr_management(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    hod_choices = department_hod_faculty_choices(dept)
    if request.method == 'POST':
        start = _parse_date(request.POST.get('start_date'))
        end = _parse_date(request.POST.get('end_date'))
        if start and end and end < start:
            messages.error(request, 'End date cannot be before start date.')
            return _redirect_ec('core:hod_exam_credit_dr_management', scope)
        period.start_date = start
        period.end_date = end
        period.lock_enabled = request.POST.get('lock_enabled') == 'on'
        try:
            period.lock_hour = max(0, min(23, int(request.POST.get('lock_hour', 14))))
            period.lock_minute = max(0, min(59, int(request.POST.get('lock_minute', 45))))
        except (TypeError, ValueError):
            pass
        raw_hod = (request.POST.get('assigned_hod_id') or '').strip()
        allowed_hod_ids = {h.pk for h in hod_choices}
        if raw_hod.isdigit() and int(raw_hod) in allowed_hod_ids:
            period.assigned_hod_id = int(raw_hod)
        else:
            period.assigned_hod = None
        period.updated_by = request.user
        period.save()
        messages.success(request, 'Exam Credit DR period, lock time, and department HOD saved.')
        return _redirect_ec('core:hod_exam_credit_dr_management', scope)
    minute_options = list(range(0, 60, 5))
    hour_options = list(range(0, 24))
    weeks = (
        iso_weeks_in_range(period.start_date, period.end_date)
        if period.start_date and period.end_date
        else []
    )
    from core.semester_scope import is_full_institute_super_admin

    return render(
        request,
        'core/exam_credit_dr/hod_management.html',
        {
            'department': dept,
            'period': period,
            'minute_options': minute_options,
            'hour_options': hour_options,
            'weeks': weeks,
            'lock_label': lock_label(period),
            'hod_choices': hod_choices,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'show_dummy_fill': is_full_institute_super_admin(request),
        },
    )


@login_required
@require_POST
def hod_exam_credit_dr_fill_dummy(request):
    """Main super admin only: auto-set 10-day dates + fill section credits for all faculty."""
    from core.semester_scope import (
        get_active_institute_semester,
        is_full_institute_super_admin,
    )

    if not is_full_institute_super_admin(request):
        messages.error(request, 'Dummy data fill is available only to the main super admin.')
        return redirect('accounts:role_redirect')
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')

    scope = _ec_scope(request)
    sem = None
    sid = (scope.get('selected_semester_id') or '').strip()
    if sid.isdigit():
        sem = InstituteSemester.objects.filter(pk=int(sid)).first()
    if sem is None:
        sem = scope.get('managed_semester')
    if sem is None:
        sem = get_active_institute_semester(request)
    if sem is None:
        messages.error(request, 'Select an active academic semester first.')
        return _redirect_ec('core:hod_exam_credit_dr_management', scope)

    from core.exam_credit_dr_dummy import fill_exam_credit_dr_dummy_for_semester

    stats = fill_exam_credit_dr_dummy_for_semester(sem, user=request.user)
    messages.success(
        request,
        (
            f'Dummy Exam Credit DR filled for “{sem.label}”: '
            f'{stats["departments"]} department(s), {stats["faculties"]} faculty, '
            f'{stats["days"]} day(s) ({stats["start"]} → {stats["end"]}), '
            f'{stats["created"]} created, {stats["updated"]} updated. '
            f'Each section has up to ~10 days of dummy credit.'
        ),
    )
    return _redirect_ec('core:hod_exam_credit_dr_management', scope)


def _details_page(request, dept, *, template: str, is_hod: bool, scope: dict | None = None):
    scope = scope or {}
    period = get_or_create_period(dept)
    dates = period_dates(period)
    selected = _parse_date(request.GET.get('date'))
    today = timezone.now().astimezone(IST).date()
    if selected is None and dates:
        selected = today if today in dates else dates[-1]
    faculties_raw = _faculties_raw_for_scope(scope, dept)
    faculties = dedupe_faculties_by_short_name(faculties_raw)
    ids_by_sn = faculty_ids_by_short_name(faculties_raw)
    dept_ids = _entry_department_ids(scope, dept)
    hod_keys = assigned_hod_merge_keys_for_departments(dept_ids)
    entries = {}
    if selected and dept_ids:
        # First pk wins when same person has rows in multiple depts that day
        for e in (
            ExamCreditDrEntry.objects.filter(department_id__in=dept_ids, report_date=selected)
            .select_related('faculty', 'attributed_hod', 'department')
            .order_by('pk')
        ):
            if e.faculty_id not in entries:
                entries[e.faculty_id] = e
    attr_map = _hod_attribution_map(dept, selected, period) if selected else {}
    sources_map = _hod_attribution_sources_map(dept, selected, period) if selected else {}
    rows = []
    for f in faculties:
        twin_ids = ids_by_sn.get(faculty_merge_key(f), {f.pk})
        e = entries.get(f.pk)
        if e is None:
            for oid in twin_ids:
                if oid in entries:
                    e = entries[oid]
                    break
        bd = breakdown_from_values(values_from_entry(e) if e else {})
        attributed_plus = _attribution_plus_for_faculty_ids(attr_map, twin_ids)
        attr_sources = []
        seen = set()
        for oid in twin_ids:
            for src in sources_map.get(oid) or []:
                key = (src.get('department_id'), src.get('faculty_short'), str(src.get('minus')))
                if key in seen:
                    continue
                seen.add(key)
                attr_sources.append(src)
        rows.append(
            {
                'faculty': f,
                'entry': e,
                'bd': bd,
                'is_assigned_hod': faculty_is_assigned_hod(f, hod_keys),
                'detail_sections': _detail_sections_for_row(
                    e,
                    bd,
                    hod_attributed_plus=attributed_plus,
                    hod_attribution_sources=attr_sources,
                ),
                'hod_attributed_plus': attributed_plus,
                'total_with_hod': bd['total'] + attributed_plus,
            }
        )
    # HODs first → highest total credit → short name → full name
    rows.sort(
        key=lambda r: (
            0 if r.get('is_assigned_hod') else 1,
            -(r.get('total_with_hod') or Decimal('0')),
            (getattr(r.get('faculty'), 'short_name', None) or '').upper(),
            (getattr(r.get('faculty'), 'full_name', None) or '').lower(),
            getattr(r.get('faculty'), 'pk', 0) or 0,
        )
    )
    scope_label = _export_scope_label(scope, dept) if _scope_is_semester_wide(scope) else dept.name
    return render(
        request,
        template,
        {
            'department': dept,
            'period': period,
            'dates': dates,
            'selected_date': selected,
            'rows': rows,
            'is_hod': is_hod,
            'lock_label': lock_label(period),
            'assigned_hod': period.assigned_hod,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'scope_label': scope_label,
            'semester_wide': _scope_is_semester_wide(scope),
        },
    )


@login_required
def hod_exam_credit_dr_details(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    return _details_page(
        request, dept, template='core/exam_credit_dr/hod_details.html', is_hod=True, scope=scope
    )


@login_required
def hod_exam_credit_dr_hod_section(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    fac, entry_dept = _resolve_faculty_in_scope(
        scope, dept, request.GET.get('faculty_id') or request.POST.get('faculty_id') or 0
    )
    if not fac or not entry_dept:
        messages.error(request, 'Faculty not found in this semester.')
        return _redirect_ec('core:hod_exam_credit_dr_details', scope)
    selected = _parse_date(request.GET.get('date') or request.POST.get('report_date'))
    if not selected or not period.start_date or not (period.start_date <= selected <= period.end_date):
        messages.error(request, 'Pick a date inside the Exam Credit DR period.')
        return _redirect_ec('core:hod_exam_credit_dr_details', scope)
    scope_dept_ids = {d.pk for d in _scope_departments(scope, dept)}
    entry = _find_entry_in_scope(scope, dept, fac, selected)
    # Prefer writing under the in-scope division (e.g. SY_3 ODD), not a legacy twin.
    if entry and entry.department_id not in scope_dept_ids and entry_dept:
        scoped = _ensure_exam_credit_entry(fac, entry_dept, selected)
        if scoped.pk != entry.pk:
            _copy_exam_credit_hod_fields(entry, scoped)
            apply_credits(scoped)
            scoped.save()
            entry = scoped
        entry_dept = entry.department
    elif entry:
        fac = entry.faculty
        if entry.department_id in scope_dept_ids:
            entry_dept = entry.department
    entry_period = get_or_create_period(entry_dept)
    hod_choices = active_semester_attributed_hod_choices(scope)
    default_hod = default_hod_faculty(entry_dept, entry_period)
    if request.method == 'POST':
        if entry is None:
            entry = _ensure_exam_credit_entry(fac, entry_dept, selected)
            fac = entry.faculty
            entry_dept = entry.department
            entry_period = get_or_create_period(entry_dept)
        elif entry.department_id not in scope_dept_ids:
            entry = _ensure_exam_credit_entry(fac, entry_dept, selected)
            fac = entry.faculty
            entry_dept = entry.department
            entry_period = get_or_create_period(entry_dept)
        _apply_hod_post(entry, request.POST, request.user, entry_period, scope=scope)
        apply_credits(entry)
        entry.save()
        messages.success(
            request,
            f'HOD section saved for {fac.short_name} on {selected.strftime("%d %b %Y")}. '
            f'Total: {format_credit(entry.total_exam_credit)}',
        )
        qs = _scope_query_suffix(scope)
        join = '&' if qs else '?'
        return redirect(
            f'{request.path}{qs}{join}faculty_id={fac.pk}&date={selected.isoformat()}'
        )
    if entry:
        from core.exam_credit_dr_credits import normalize_hod_credits_on_entry

        normalize_hod_credits_on_entry(entry)
    bd = breakdown_from_values(values_from_entry(entry) if entry else {})
    from core.exam_credit_dr_hod import entry_attributed_hod_ids

    display_entry = entry or ExamCreditDrEntry()
    selected_attr_ids = entry_attributed_hod_ids(
        display_entry,
        default_hod_id=default_hod.pk if default_hod else None,
    )
    return render(
        request,
        'core/exam_credit_dr/hod_section.html',
        {
            'department': entry_dept,
            'period': period,
            'faculty': fac,
            'selected_date': selected,
            'entry': display_entry,
            'bd': bd,
            'hod_choices': hod_choices,
            'default_hod': default_hod,
            'selected_attributed_hod_ids': selected_attr_ids,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
        },
    )


@login_required
def hod_exam_credit_dr_edit_faculty(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    fac, entry_dept = _resolve_faculty_in_scope(
        scope, dept, request.GET.get('faculty_id') or request.POST.get('faculty_id') or 0
    )
    if not fac or not entry_dept:
        messages.error(request, 'Faculty not found.')
        return _redirect_ec('core:hod_exam_credit_dr_details', scope)
    selected = _parse_date(request.GET.get('date') or request.POST.get('report_date'))
    if not selected or not period.start_date or not (period.start_date <= selected <= period.end_date):
        messages.error(request, 'Pick a date inside the period.')
        return _redirect_ec('core:hod_exam_credit_dr_details', scope)
    entry = _find_entry_in_scope(scope, dept, fac, selected)
    if entry:
        fac = entry.faculty
        entry_dept = entry.department
    if request.method == 'POST':
        if entry is None:
            entry = _ensure_exam_credit_entry(fac, entry_dept, selected)
            fac = entry.faculty
            entry_dept = entry.department
        _apply_faculty_post(entry, request.POST)
        apply_credits(entry)
        entry.save()
        messages.success(
            request,
            f'Faculty Exam Credit DR updated for {fac.short_name} on {selected.strftime("%d %b %Y")}.',
        )
        qs = _scope_query_suffix(scope)
        join = '&' if qs else '?'
        return redirect(
            f'{request.path}{qs}{join}faculty_id={fac.pk}&date={selected.isoformat()}'
        )
    bd = breakdown_from_values(values_from_entry(entry) if entry else {})
    return render(
        request,
        'core/exam_credit_dr/hod_edit_faculty.html',
        {
            'department': entry_dept,
            'period': period,
            'faculty': fac,
            'selected_date': selected,
            'entry': entry or ExamCreditDrEntry(),
            'bd': bd,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'supervision_initial': _supervision_initial_for_template(entry),
        },
    )


@login_required
@require_POST
def hod_exam_credit_dr_delete_entry(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    fac, _entry_dept = _resolve_faculty_in_scope(scope, dept, request.POST.get('faculty_id') or 0)
    selected = _parse_date(request.POST.get('report_date'))
    if fac and selected:
        entry = _find_entry_in_scope(scope, dept, fac, selected)
        if entry:
            sn = fac.short_name
            entry.delete()
            messages.success(
                request,
                f'Deleted Exam Credit DR row for {sn} on {selected.strftime("%d %b %Y")}.',
            )
    date_q = f'&date={selected.isoformat()}' if selected else ''
    return _redirect_ec('core:hod_exam_credit_dr_details', scope, date_q)


@login_required
def hod_exam_credit_dr_reports(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    weeks = (
        iso_weeks_in_range(period.start_date, period.end_date)
        if period.start_date and period.end_date
        else []
    )
    sel_week = None
    yw = (request.GET.get('week') or '').strip()
    if yw and '-' in yw:
        try:
            y, w = yw.split('-', 1)
            y, w = int(y), int(w)
            sel_week = next((x for x in weeks if x['year'] == y and x['week'] == w), None)
        except ValueError:
            sel_week = None
    if sel_week is None and weeks:
        sel_week = weeks[0]
    return render(
        request,
        'core/exam_credit_dr/hod_reports.html',
        {
            'department': dept,
            'period': period,
            'weeks': weeks,
            'sel_week': sel_week,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'scope_label': _export_scope_label(scope, dept),
            'semester_wide': _scope_is_semester_wide(scope),
        },
    )


@login_required
@require_http_methods(['GET'])
def hod_exam_credit_dr_excel(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return _redirect_ec('core:hod_exam_credit_dr_reports', scope)
    period = get_or_create_period(dept)
    if not period.start_date or not period.end_date:
        messages.error(request, 'Set start and end date in Exam Credit DR management first.')
        return _redirect_ec('core:hod_exam_credit_dr_management', scope)
    weeks = iso_weeks_in_range(period.start_date, period.end_date)
    yw = (request.GET.get('week') or '').strip()
    sel_week = None
    if yw and '-' in yw:
        try:
            y, w = yw.split('-', 1)
            sel_week = next((x for x in weeks if x['year'] == int(y) and x['week'] == int(w)), None)
        except ValueError:
            sel_week = None
    if sel_week is None:
        messages.error(request, 'Select a calendar week.')
        return _redirect_ec('core:hod_exam_credit_dr_reports', scope)

    scope_kind = (request.GET.get('scope') or 'week').strip()
    one_date = _parse_date(request.GET.get('date'))
    label = _export_scope_label(scope, dept).replace(' ', '_')
    if scope_kind == 'date' and one_date:
        if one_date not in sel_week['days']:
            messages.error(request, 'That date is not in the selected week.')
            return _redirect_ec('core:hod_exam_credit_dr_reports', scope)
        days = [one_date]
        week_meta = None
        fname = f'ExamCreditDR_{label}_{one_date.strftime("%d-%m-%Y")}.xlsx'
    else:
        days = list(sel_week['days'])
        week_meta = sel_week
        fname = (
            f'ExamCreditDR_{label}_WK{sel_week["week"]}_'
            f'{sel_week["monday"].strftime("%d-%m-%Y")}.xlsx'
        )

    faculties_raw = _faculties_raw_for_scope(scope, dept)
    faculties = dedupe_faculties_by_short_name(faculties_raw)
    dept_ids = _entry_department_ids(scope, dept)
    hod_keys = assigned_hod_merge_keys_for_departments(dept_ids)
    faculties = sort_faculties_hods_first(faculties, hod_keys)
    entries = list(
        ExamCreditDrEntry.objects.filter(
            department_id__in=dept_ids, report_date__in=days
        )
        .select_related('faculty', 'attributed_hod')
        .order_by('pk')
    )
    entries = _align_entries_to_faculty_reps(faculties, faculties_raw, entries)
    banner = _export_scope_label(scope, dept) if _scope_is_semester_wide(scope) else None
    wb = build_exam_credit_dr_workbook(
        dept,
        faculties,
        entries,
        days,
        week=week_meta,
        scope_label=banner,
        hod_keys=hod_keys,
    )
    return workbook_response(wb, fname)


@login_required
def hod_exam_credit_dr_compile(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    weeks = (
        iso_weeks_in_range(period.start_date, period.end_date)
        if period.start_date and period.end_date
        else []
    )
    return render(
        request,
        'core/exam_credit_dr/hod_compile_weeks.html',
        {
            'department': dept,
            'period': period,
            'weeks': weeks,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'scope_label': _export_scope_label(scope, dept),
            'semester_wide': _scope_is_semester_wide(scope),
        },
    )


@login_required
@require_http_methods(['GET'])
def hod_exam_credit_dr_multi_week_excel(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _ec_scope(request)
    raw_weeks = request.GET.getlist('week')
    if not raw_weeks:
        messages.error(request, 'Select at least one week.')
        return _redirect_ec('core:hod_exam_credit_dr_compile', scope)

    wanted = []
    for raw in raw_weeks:
        raw = (raw or '').strip()
        if '-' not in raw:
            continue
        try:
            y, w = raw.split('-', 1)
            wanted.append((int(y), int(w)))
        except ValueError:
            continue
    if not wanted:
        messages.error(request, 'Select at least one valid week.')
        return _redirect_ec('core:hod_exam_credit_dr_compile', scope)

    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return _redirect_ec('core:hod_exam_credit_dr_compile', scope)
    period = get_or_create_period(dept)
    if not period.start_date or not period.end_date:
        messages.error(request, 'Set start and end date in Exam Credit DR management first.')
        return _redirect_ec('core:hod_exam_credit_dr_management', scope)

    weeks_all = iso_weeks_in_range(period.start_date, period.end_date)
    sel = [w for w in weeks_all if (w['year'], w['week']) in set(wanted)]
    if not sel:
        messages.error(request, 'Selected weeks are outside this department period.')
        return _redirect_ec('core:hod_exam_credit_dr_compile', scope)

    days = []
    seen = set()
    for w in sel:
        for d in w['days']:
            if d not in seen:
                seen.add(d)
                days.append(d)

    faculties_raw = _faculties_raw_for_scope(scope, dept)
    faculties = dedupe_faculties_by_short_name(faculties_raw)
    dept_ids = _entry_department_ids(scope, dept)
    hod_keys = assigned_hod_merge_keys_for_departments(dept_ids)
    faculties = sort_faculties_hods_first(faculties, hod_keys)
    entries = list(
        ExamCreditDrEntry.objects.filter(
            department_id__in=dept_ids, report_date__in=days
        )
        .select_related('faculty', 'attributed_hod')
        .order_by('pk')
    )
    entries = _align_entries_to_faculty_reps(faculties, faculties_raw, entries)
    banner = _export_scope_label(scope, dept) if _scope_is_semester_wide(scope) else None
    wb = build_exam_credit_dr_multi_week_workbook(
        dept, faculties, entries, sel, scope_label=banner, hod_keys=hod_keys
    )
    wks = '_'.join(f'W{w["week"]}' for w in sel[:8])
    label = _export_scope_label(scope, dept).replace(' ', '_')
    fname = f'ExamCreditDR_Compile_{label}_{wks}_{timezone.now().strftime("%Y%m%d")}.xlsx'
    return workbook_response(wb, fname)


@login_required
def hod_exam_credit_dr_leaderboard(request):
    """Super admin only: cumulative Exam Credit DR leaderboard (deduped, highest first)."""
    from django.urls import reverse

    from core.exam_credit_dr_leaderboard import (
        active_leaderboard_semesters,
        build_exam_credit_dr_leaderboard,
        can_access_exam_credit_dr_leaderboard,
        departments_for_leaderboard,
        faculties_raw_for_departments,
    )
    from core.models import InstituteSemester

    if not can_access_exam_credit_dr_leaderboard(request):
        messages.error(request, 'Access denied. Leaderboard is for super admin only.')
        return redirect('core:hod_exam_credit_dr_hub')

    semesters = active_leaderboard_semesters()
    sem_raw = (request.GET.get('institute_semester_id') or '').strip()
    dept_raw = (request.GET.get('department_id') or '').strip()

    selected_semester = None
    if sem_raw.isdigit():
        selected_semester = next((s for s in semesters if s.pk == int(sem_raw)), None)
        if selected_semester is None:
            selected_semester = InstituteSemester.objects.filter(pk=int(sem_raw)).first()

    selected_department_id = int(dept_raw) if dept_raw.isdigit() else None
    departments = departments_for_leaderboard(
        semester=selected_semester,
        department_id=selected_department_id,
    )
    # Department filter dropdown: depts in selected semester (or all active)
    filter_departments = departments_for_leaderboard(semester=selected_semester)

    faculties_raw = faculties_raw_for_departments(departments)
    data = build_exam_credit_dr_leaderboard(
        departments=departments,
        faculties_raw=faculties_raw,
    )

    scope_label = (
        selected_semester.label
        if selected_semester
        else 'All active semesters'
    )
    if selected_department_id and departments:
        scope_label = f'{scope_label} · {departments[0].name}'

    return render(
        request,
        'core/exam_credit_dr/leaderboard.html',
        {
            'semesters': semesters,
            'filter_departments': filter_departments,
            'selected_semester_id': str(selected_semester.pk) if selected_semester else '',
            'selected_department_id': str(selected_department_id) if selected_department_id else '',
            'scope_label': scope_label,
            'departments': departments,
            'product_title': 'Exam Credit DR Leaderboard',
            'total_label': 'Total Exam',
            'hub_url': reverse('core:hod_exam_credit_dr_hub'),
            'leaderboard_url': reverse('core:hod_exam_credit_dr_leaderboard'),
            'hero_gradient': 'linear-gradient(125deg,#0b1220 0%,#312e81 45%,#7c3aed 100%)',
            **data,
        },
    )
