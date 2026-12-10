"""Non-Teaching Daily Report: faculty entry, HOD management, details, Excel."""
from __future__ import annotations

import io
import zipfile
import zoneinfo
from datetime import datetime, timedelta
from decimal import Decimal

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse
from django.shortcuts import redirect, render
from django.utils import timezone
from django.views.decorators.http import require_http_methods, require_POST

from core.credit_display import format_credit
from core.models import Department, InstituteSemester, NonTeachingDrEntry, NonTeachingDrPeriod
from core.nt_dr_analytics import build_nt_dr_analytics, resolve_range
from core.nt_dr_credits import (
    RULES,
    apply_credits,
    breakdown_from_values,
    hod_attributed_minus,
    values_from_entry,
    _d as _credit_d,
    _q as _credit_q,
)
from core.nt_dr_extra_activity import catalog_for_json
from core.nt_dr_excel import (
    build_nt_dr_combined_workbook,
    build_nt_dr_compiled_range_workbook,
    build_nt_dr_faculty_own_workbook,
    build_nt_dr_multi_week_combined_workbook,
    build_nt_dr_multi_week_workbook,
    build_nt_dr_workbook,
    iso_weeks_in_range,
    workbook_response,
)
from core.nt_dr_faculty import (
    dedupe_faculties_by_short_name,
    faculty_ids_by_short_name,
    faculty_merge_key,
    pick_faculty_rep,
)
from core.nt_dr_hod import (
    active_semester_attributed_hod_choices,
    assigned_hod_merge_keys_for_departments,
    attributed_hod_allowed_ids,
    build_hod_attribution_for_date,
    build_hod_attribution_for_faculty_range,
    default_hod_faculty,
    default_hod_faculty_id,
    department_hod_faculty_choices,
    faculty_is_assigned_hod,
    sort_faculties_hods_first,
)

IST = zoneinfo.ZoneInfo('Asia/Kolkata')

FACULTY_INT_FIELDS = (
    'fu_la_received',
    'fu_la_not_received',
    'fu_other_received',
    'fu_other_not_received',
    'fu_sms_count',
    'fu_pr_received',
    'fu_pr_not_received',
    'fu_pr_sms_count',
    'eos_indiv_projects_count',
    'eos_group_projects_count',
    'eos_gtu_marks_count',
    'eos_weekly_attendance_weeks',
    'eos_daily_absent_report_days',
)
FACULTY_DEC_FIELDS = (
    'load_adj_hours',
    'load_adj_portal_hours',
    'home_visit_mother_count',
    'home_visit_father_count',
    'home_visit_mother_father_expired_count',
    'ptm_count',
    'sif_counseling_credit',
    'sif_hardcopy_credit',
    'sif_softcopy_credit',
    'ewh_hours',
    'aoa_defined_credit',
    'aoa_undefined_hours',
    'bos_practice_book_credit',
    'bos_timetable_prep_credit',
    'eos_softcopy_attendance_load',
    'eos_daily_absent_entry',
    'eos_phd_btech_credit',
)
FACULTY_TEXT_FIELDS = (
    'pi_roll_nos',
    'pi_student_names',
    'pi_contacts',
    'home_visit_details',
    'fu_la_description',
    'fu_pr_description',
    'ewh_description',
    'aoa_defined_desc',
    'aoa_undefined_desc',
)
HOD_DEC_FIELDS = (
    'hod_leave_credit',
    'hod_error_credit',
    'hod_delay_credit',
    'hod_comment_credit',
    'hod_extra_credit',
    'hod_other_minus',
    'hod_other_plus',
)
HOD_TEXT_FIELDS = (
    'hod_leave_taken',
    'hod_error_desc',
    'hod_delay_desc',
    'hod_comment_desc',
    'hod_extra_desc',
    'hod_other_hod_initials',
)


def can_access_nt_dr_compiled_export(request) -> bool:
    """Compiled multi-scope NT DR Excel: semester admin or full institute super admin only (not HOD)."""
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return False
    if request.user.is_superuser or request.user.is_staff:
        return True
    from core.semester_scope import is_full_institute_super_admin, is_semester_super_admin

    return is_semester_super_admin(request) or is_full_institute_super_admin(request)


def _admin_ok(request):
    return can_access_nt_dr_admin(request)


def can_access_nt_dr_admin(request) -> bool:
    """
    HOD, semester super admin, or institute super admin may open NT DR admin pages.
    Departmental admin (role=admin with a fixed department) is excluded.
    """
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return False
    if request.user.is_superuser or request.user.is_staff:
        return True
    try:
        rp = request.user.role_profile
    except Exception:
        return False
    if rp.role == 'hod':
        return True
    from core.semester_scope import is_full_institute_super_admin, is_semester_super_admin

    if is_semester_super_admin(request) or is_full_institute_super_admin(request):
        return True
    # Institute-level portal admin (no assigned department)
    if rp.role == 'admin' and not rp.department_id:
        return True
    return False


def _nt_dr_scope(request) -> dict:
    """
    Scope for NT DR admin pages (mirrors DR weekly load picker):
    - HOD: fixed department
    - Semester super admin: all departments in managed semester
    - Institute super admin: semester + department pickers
    (Departmental admin cannot access NT DR.)
    """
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
        dept = Department.objects.filter(pk=role_dept_id).select_related('institute_semester').first()
        if not dept:
            return _empty_nt_dr_scope()
        return {
            'kind': 'department_fixed',
            'departments': [dept],
            'semester_choices': [],
            'managed_semester': getattr(dept, 'institute_semester', None),
            'selected_semester_id': str(dept.institute_semester_id or ''),
            'selected_department_id': str(dept.pk),
            'effective_department': dept,
            'all_departments': False,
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
        'all_departments': all_depts,
        'show_semester_dropdown': full_super,
        'show_department_dropdown': len(departments) > 1,
        'show_all_departments_option': len(departments) > 1 and (full_super or managed is not None),
    }


def _empty_nt_dr_scope() -> dict:
    return {
        'kind': 'department_fixed',
        'departments': [],
        'semester_choices': [],
        'managed_semester': None,
        'selected_semester_id': '',
        'selected_department_id': '',
        'effective_department': None,
        'all_departments': False,
        'show_semester_dropdown': False,
        'show_department_dropdown': False,
        'show_all_departments_option': False,
    }


def _scope_query_suffix(scope: dict) -> str:
    """Preserve semester / department GET params in links."""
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


def _redirect_nt(view_name: str, scope: dict | None = None, extra_query: str = ''):
    from django.urls import reverse

    suffix = _scope_query_suffix(scope or {})
    extra_query = (extra_query or '').lstrip('?&')
    if extra_query:
        suffix = suffix + ('&' if suffix else '?') + extra_query
    return redirect(reverse(view_name) + suffix)


def _resolve_admin_dept(request, scope: dict | None = None):
    scope = scope or _nt_dr_scope(request)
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


def get_or_create_period(dept) -> NonTeachingDrPeriod:
    period, _ = NonTeachingDrPeriod.objects.get_or_create(
        department=dept,
        defaults={'lock_hour': 14, 'lock_minute': 45, 'lock_enabled': True},
    )
    return period


def period_dates(period: NonTeachingDrPeriod) -> list:
    if not period.start_date or not period.end_date:
        return []
    out = []
    d = period.start_date
    while d <= period.end_date:
        out.append(d)
        d += timedelta(days=1)
    return out


def is_nt_dr_locked(period: NonTeachingDrPeriod, target_date, *, is_hod: bool = False) -> bool:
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


def lock_label(period: NonTeachingDrPeriod) -> str:
    if not period.lock_enabled:
        return 'Lock disabled'
    return f'{period.lock_hour:02d}:{period.lock_minute:02d} IST'


def _dept_faculties(dept):
    from core.faculty_scope import faculty_queryset_for_department_listing

    return faculty_queryset_for_department_listing(dept)


def _dept_faculty_list(dept) -> list:
    """Department faculty for NT DR UI/exports — one row per short_name (HODs first)."""
    faculties = dedupe_faculties_by_short_name(list(_dept_faculties(dept)))
    hod_keys = assigned_hod_merge_keys_for_departments([getattr(dept, 'pk', None)])
    return sort_faculties_hods_first(faculties, hod_keys)


def _nt_dr_combined_faculty_groups(departments) -> list[dict]:
    """Merge faculty across departments by short name (same person → one row in combined export)."""
    groups_by_key: dict[str, dict] = {}
    for dept in departments:
        sem = getattr(dept, 'institute_semester', None)
        sem_label = (sem.label if sem else '') or ''
        for fac in _dept_faculties(dept):
            key = faculty_merge_key(fac)
            if key not in groups_by_key:
                groups_by_key[key] = {
                    'key': key,
                    'faculties': [],
                    'faculty_ids': set(),
                    'dept_ids': set(),
                    'dept_names': [],
                    'semester_labels': [],
                    '_sem_seen': set(),
                    'by_dept': {},
                }
            g = groups_by_key[key]
            if fac.pk not in g['faculty_ids']:
                g['faculties'].append(fac)
                g['faculty_ids'].add(fac.pk)
            if dept.pk not in g['dept_ids']:
                g['dept_ids'].add(dept.pk)
                g['dept_names'].append(dept.name)
            if sem_label and sem_label not in g['_sem_seen']:
                g['_sem_seen'].add(sem_label)
                g['semester_labels'].append(sem_label)
            bd = g['by_dept'].setdefault(
                dept.pk,
                {
                    'dept_id': dept.pk,
                    'dept_name': dept.name,
                    'semester_label': sem_label,
                    'faculty_ids': set(),
                },
            )
            bd['faculty_ids'].add(fac.pk)
    out = []
    for g in groups_by_key.values():
        g['dept_names'] = sorted(g['dept_names'])
        g['semester_labels'] = sorted(g['semester_labels'])
        g.pop('_sem_seen', None)
        g['rep'] = pick_faculty_rep(g['faculties'])
        out.append(g)
    hod_keys = assigned_hod_merge_keys_for_departments(
        [getattr(d, 'pk', None) for d in (departments or [])]
    )
    return sorted(
        out,
        key=lambda g: (
            0 if faculty_is_assigned_hod(g['rep'], hod_keys) else 1,
            (g['rep'].short_name or '').upper(),
            (g['rep'].full_name or '').lower(),
            g['key'],
        ),
    )


def _resolve_nt_dr_week(scope: dict, request) -> tuple[dict | None, list]:
    """Resolve selected ISO week and its days for all-departments NT DR export."""
    departments = scope.get('departments') or []
    if not departments:
        return None, []
    period = get_or_create_period(sorted(departments, key=lambda d: d.name)[0])
    if not period.start_date or not period.end_date:
        return None, []
    weeks = iso_weeks_in_range(period.start_date, period.end_date)
    yw = (request.GET.get('week') or '').strip()
    sel_week = None
    if yw and '-' in yw:
        try:
            y, w = yw.split('-', 1)
            sel_week = next((x for x in weeks if x['year'] == int(y) and x['week'] == int(w)), None)
        except ValueError:
            sel_week = None
    if sel_week is None and weeks:
        sel_week = weeks[0]
    return sel_week, weeks


def _faculty_in_dept(dept, faculty_id):
    try:
        fid = int(faculty_id)
    except (TypeError, ValueError):
        return None
    return _dept_faculties(dept).filter(pk=fid).first()


def _apply_faculty_post(entry, post):
    from core.nt_dr_extra_activity import normalize_lines

    for f in FACULTY_INT_FIELDS:
        setattr(entry, f, _int(post.get(f)))
    for f in FACULTY_DEC_FIELDS:
        setattr(entry, f, _dec(post.get(f)))
    for f in FACULTY_TEXT_FIELDS:
        setattr(entry, f, (post.get(f) or '').strip())
    entry.extra_activity_lines = normalize_lines(post.get('extra_activity_lines_json'))


def _apply_hod_post(
    entry,
    post,
    user,
    period: NonTeachingDrPeriod | None = None,
    *,
    scope: dict | None = None,
):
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
    raw_hod = (post.get('attributed_hod_id') or '').strip()
    allowed_ids = attributed_hod_allowed_ids(scope or {})
    attributed = None
    if raw_hod.isdigit():
        fid = int(raw_hod)
        if fid in allowed_ids:
            attributed = Faculty.objects.filter(pk=fid).first()
    if attributed:
        entry.attributed_hod = attributed
    else:
        entry.attributed_hod = default_hod_faculty(entry.department, period)
    entry.hod_updated_by = user
    entry.hod_updated_at = timezone.now()


def _hod_attribution_map(dept, report_date, period: NonTeachingDrPeriod) -> dict[int, Decimal]:
    """Plus credits earned by each HOD (includes cross-department attributions)."""
    totals, _sources = build_hod_attribution_for_date(dept, report_date, period)
    return totals


def _hod_attribution_sources_map(dept, report_date, period: NonTeachingDrPeriod) -> dict[int, list]:
    _totals, sources = build_hod_attribution_for_date(dept, report_date, period)
    return sources


def _hod_attribution_for_faculty_by_date(
    fac,
    dept,
    period: NonTeachingDrPeriod,
    start,
    end,
) -> dict:
    """Plus credits this faculty earned as HOD from minus on other rows (any active dept)."""
    return build_hod_attribution_for_faculty_range(fac, start=start, end=end, home_dept=dept)


def _attribution_plus_for_faculty_ids(attr_map: dict[int, Decimal], twin_ids: set[int]) -> Decimal:
    """Pick the attributed amount once for a short-name group (no double-count)."""
    for oid in twin_ids:
        amt = attr_map.get(oid)
        if amt:
            return amt
    return Decimal('0')


def _attribution_source_rows_for_faculty_ids(sources_map: dict[int, list], twin_ids: set[int]) -> list:
    rows = []
    seen = set()
    for oid in twin_ids:
        for src in sources_map.get(oid) or []:
            key = (
                src.get('department_id'),
                src.get('faculty_short'),
                str(src.get('minus')),
                src.get('reason'),
            )
            if key in seen:
                continue
            seen.add(key)
            rows.append(src)
    return rows


def build_faculty_cumulative_credit_history(fac, dept, period: NonTeachingDrPeriod, today) -> dict:
    """
    Cumulative NT credit from period start through today (inclusive), with per-date breakdown.

    Includes every day with faculty work, HOD adjustments (including minus), or HOD-name
    attributed plus — even when the day net is zero or negative — so HOD deductions
    always reduce the running total shown on the faculty NT DR page.
    """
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
        for e in NonTeachingDrEntry.objects.filter(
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
        # Skip completely empty days only (no faculty, no HOD net, no attributed plus).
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
                'detail_sections': _detail_sections_for_row(
                    entry, bd, hod_attributed_plus=plus
                ),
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
    """Grouped sections with only entered data — labels match DR form / Excel columns."""
    e = entry
    get = lambda name, default='': getattr(e, name, default) if e else default
    sections: list[dict] = []

    def add_section(title: str, section_credit, rows: list[tuple[str, object, object]], theme: str = 'parent'):
        filtered = []
        for label, val, cr in rows:
            if not _has_detail_value(val) and not _has_detail_value(cr):
                continue
            filtered.append((label, str(val).strip() if val not in (None, '') else '—', _fmt_detail_credit(cr)))
        cr = section_credit if section_credit and section_credit != 0 else None
        if filtered or cr:
            sections.append({'title': title, 'credit': cr, 'rows': filtered, 'theme': theme})

    load_hours_cr = _credit_q(_credit_d(get('load_adj_hours', 0)) * Decimal('0.1'))
    load_portal_cr = _credit_q(_credit_d(get('load_adj_portal_hours', 0)) * Decimal('0.01'))
    add_section(
        'Load adjustment done',
        bd.get('load'),
        [
            (
                'No. of lecture adjustment (load adjustment) (0.1 / unit)',
                get('load_adj_hours', 0),
                load_hours_cr,
            ),
            (
                'No. of lecture adjustment (on portal) (0.01 / unit)',
                get('load_adj_portal_hours', 0),
                load_portal_cr,
            ),
        ],
        'load',
    )

    add_section(
        'Parent interaction',
        bd.get('parent'),
        [
            ('Division / Roll No. of student (Home visit / PTM)', get('pi_roll_nos'), ''),
            ('Name of student', get('pi_student_names'), ''),
            ('Contact No.', get('pi_contacts'), ''),
            ('Home visit details', get('home_visit_details'), ''),
            ('Home visit · met Mother (credit)', get('home_visit_mother_count', 0), get('home_visit_mother_count', 0)),
            ('Home visit · met Father (credit)', get('home_visit_father_count', 0), get('home_visit_father_count', 0)),
            ('Mother + Father expired (credit)', get('home_visit_mother_father_expired_count', 0), get('home_visit_mother_father_expired_count', 0)),
            ('Personal discussion in institute (credit)', get('ptm_count', 0), get('ptm_count', 0)),
        ],
        'parent',
    )

    add_section(
        'Less attendance — Follow up / any other reason',
        bd.get('followup'),
        [
            ('Phone call description', get('fu_la_description'), ''),
            ('Less attendance · received calls', get('fu_la_received', 0), ''),
            ('Less attendance · not received / switch-off', get('fu_la_not_received', 0), ''),
            ('Any other reason · received', get('fu_other_received', 0), ''),
            ('Any other reason · not received', get('fu_other_not_received', 0), ''),
            ('No. of SMS sent', get('fu_sms_count', 0), bd.get('sms')),
        ],
        'follow',
    )

    add_section(
        'Exam related Follow up — Poor result / any other reason',
        bd.get('followup_pr'),
        [
            ('Phone call description (Poor result)', get('fu_pr_description'), ''),
            ('No. of phone calls received (Poor result)', get('fu_pr_received', 0), bd.get('pr_recv')),
            ('No. of phone calls not received (Poor result)', get('fu_pr_not_received', 0), bd.get('pr_not')),
            ('No. of SMS done (Poor result)', get('fu_pr_sms_count', 0), bd.get('pr_sms')),
        ],
        'follow',
    )

    add_section(
        'SIF credit',
        bd.get('sif'),
        [
            ('Counseling new admission (credit)', get('sif_counseling_credit', 0), get('sif_counseling_credit', 0)),
            ('Hardcopy SIF filling (credit)', get('sif_hardcopy_credit', 0), get('sif_hardcopy_credit', 0)),
            ('Softcopy SIF filling (credit)', get('sif_softcopy_credit', 0), get('sif_softcopy_credit', 0)),
        ],
        'sif',
    )

    add_section(
        'Stay back hours',
        bd.get('ewh'),
        [
            ('Description', get('ewh_description'), ''),
            ('Hours (credit = hours ÷ 5)', get('ewh_hours', 0), bd.get('ewh')),
        ],
        'ewh',
    )

    add_section(
        'Any other activity',
        bd.get('aoa'),
        [
            ('Defined (LJU rules) description', get('aoa_defined_desc'), get('aoa_defined_credit', 0)),
            ('Not defined description', get('aoa_undefined_desc'), ''),
            ('Not-defined hours (1 = 3 hrs)', get('aoa_undefined_hours', 0), ''),
        ],
        'aoa',
    )

    add_section(
        'Once in semester NT DR',
        bd.get('once_sem'),
        [
            ('Submission of practice book credit', get('bos_practice_book_credit', 0), get('bos_practice_book_credit', 0)),
            (
                'Timetable preparation credit as per LJU rule',
                get('bos_timetable_prep_credit', 0),
                get('bos_timetable_prep_credit', 0),
            ),
            ('No. of individual projects (0.025 each)', get('eos_indiv_projects_count', 0), bd.get('eos_indiv')),
            ('No. of group projects (0.025 each)', get('eos_group_projects_count', 0), bd.get('eos_group')),
            (
                'Softcopy attendance · effective teaching load (× 0.02)',
                get('eos_softcopy_attendance_load', 0),
                bd.get('eos_softcopy'),
            ),
            (
                'Daily absent number entry(manual) (÷ 75)',
                get('eos_daily_absent_entry', 0),
                bd.get('eos_daily_absent'),
            ),
            (
                'Weekly attendance compilation · no. of weeks (15 min/week; hours ÷ 3)',
                get('eos_weekly_attendance_weeks', 0),
                bd.get('eos_weekly_att'),
            ),
            (
                'Daily absent report · no. of teaching days (10 min/day; hours ÷ 3)',
                get('eos_daily_absent_report_days', 0),
                bd.get('eos_daily_report'),
            ),
            (
                'PhD completed / pursuing, BE/BTech credit',
                get('eos_phd_btech_credit', 0),
                bd.get('eos_phd'),
            ),
            ('No. of marks entry in GTU portal', get('eos_gtu_marks_count', 0), ''),
        ],
        'once-sem',
    )

    from core.nt_dr_extra_activity import OTHERS, normalize_lines, display_main, display_sub

    ea_lines = normalize_lines(get('extra_activity_lines'))
    ea_rows = []
    for i, line in enumerate(ea_lines, start=1):
        main = display_main(line)
        sub = display_sub(line)
        role = 'Others' if line.get('role') == OTHERS else line.get('role')
        detail = f"{main} → {sub} → {role}"
        desc = (line.get('description') or '').strip()
        if desc and desc not in (main, sub):
            detail += f" | Remarks: {desc}"
        if line.get('mode') == 'hours':
            detail += f" | Hours {line.get('hours')} ({line.get('rule_label')})"
        elif line.get('mode') == 'count':
            detail += f" | Count {line.get('count')} {line.get('count_unit') or ''} ({line.get('rule_label')})"
        else:
            detail += ' | Direct credit'
        ea_rows.append((f'Activity {i}', detail, line.get('credit', 0)))
    if not ea_rows:
        ea_rows = [('No extra activity entered', '', '')]
    add_section(
        'Extra Activity NT DR',
        bd.get('extra_activity'),
        ea_rows,
        'extra-act',
    )

    if e:
        from core.nt_dr_credits import hod_field_credit

        hod_rows = []
        if get('hod_leave_count') or get('hod_leave_taken') or _has_detail_value(get('hod_leave_credit', 0)):
            lc = hod_field_credit('hod_leave_credit', get('hod_leave_credit', 0))
            leave_label = get('hod_leave_count', 0)
            if get('hod_leave_taken'):
                leave_label = f'{leave_label} — {get("hod_leave_taken")}' if leave_label else get('hod_leave_taken')
            hod_rows.append(('Leave taken', leave_label or '—', lc))
        if get('hod_error_desc') or _has_detail_value(get('hod_error_credit', 0)):
            ec = hod_field_credit('hod_error_credit', get('hod_error_credit', 0))
            hod_rows.append(('Error in work description', get('hod_error_desc') or '—', ec))
        if get('hod_delay_desc') or get('hod_delay_days') or _has_detail_value(get('hod_delay_credit', 0)):
            dc = hod_field_credit('hod_delay_credit', get('hod_delay_credit', 0))
            delay_val = get('hod_delay_desc') or ''
            days = get('hod_delay_days', 0)
            if _has_detail_value(days):
                delay_val = f'{delay_val} ({days} days)'.strip() if delay_val else f'{days} days'
            hod_rows.append(('Delay in work', delay_val or '—', dc))
        if get('hod_comment_desc') or _has_detail_value(get('hod_comment_credit', 0)):
            cc = hod_field_credit('hod_comment_credit', get('hod_comment_credit', 0))
            hod_rows.append(('Any other HOD comment', get('hod_comment_desc') or '—', cc))
        if get('hod_extra_desc') or _has_detail_value(get('hod_extra_credit', 0)):
            xc = hod_field_credit('hod_extra_credit', get('hod_extra_credit', 0))
            hod_rows.append(('Extra work assigned by HOD', get('hod_extra_desc') or '—', xc))
        if get('hod_other_hod_initials') or _has_detail_value(get('hod_other_minus', 0)) or _has_detail_value(get('hod_other_plus', 0)):
            om = hod_field_credit('hod_other_minus', get('hod_other_minus', 0))
            op = hod_field_credit('hod_other_plus', get('hod_other_plus', 0))
            note = get('hod_other_hod_initials') or '—'
            hod_rows.append(('Other HOD minus', note, om))
            if _has_detail_value(op):
                hod_rows.append(('Other HOD plus', note, op))
        if e.attributed_hod_id:
            hod_rows.append(('Attributed to HOD', e.attributed_hod.short_name, ''))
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
            src_rows = [('From faculty minus credits', 'Credited to this HOD name', f'+{format_credit(hod_attributed_plus)}')]
        sections.append(
            {
                'title': 'HOD name credit (plus from attributed minus)',
                'credit': hod_attributed_plus,
                'theme': 'total',
                'rows': src_rows,
            }
        )

    return sections


@login_required
def faculty_nt_dr_entry(request):
    from core.views import _faculty_portal_guard_redirect, user_can_faculty

    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_nt_dr_entry')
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
    today = timezone.now().astimezone(IST).date()
    if selected is None:
        if today in dates:
            selected = today
        elif dates:
            selected = min(dates, key=lambda d: abs((d - today).days))
    locked = True
    in_range = bool(selected and dates and period.start_date <= selected <= period.end_date)
    if in_range:
        locked = is_nt_dr_locked(period, selected)

    entry = None
    if selected and in_range:
        entry = NonTeachingDrEntry.objects.filter(
            faculty=fac, department=dept, report_date=selected
        ).first()

    if request.method == 'POST' and selected and in_range:
        if locked:
            messages.error(
                request,
                f'Entry is locked for {selected.strftime("%d %b %Y")}. Lock time is {lock_label(period)}.',
            )
            return redirect(f'{request.path}?date={selected.isoformat()}')
        if entry is None:
            entry = NonTeachingDrEntry(faculty=fac, department=dept, report_date=selected)
        _apply_faculty_post(entry, request.POST)
        apply_credits(entry)
        entry.save()
        messages.success(
            request,
            f'Non-teaching DR saved for {selected.strftime("%d %b %Y")}. Total NT credit: {format_credit(entry.total_nt_credit)}',
        )
        return redirect(f'{request.path}?date={selected.isoformat()}')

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
    return render(
        request,
        'core/nt_dr/faculty_entry.html',
        {
            'faculty': fac,
            'department': dept,
            'period': period,
            'dates': dates,
            'selected_date': selected,
            'locked': locked,
            'in_range': in_range,
            'lock_label': lock_label(period),
            'entry': entry,
            'bd': bd,
            'day_hod_plus': day_hod_plus,
            'day_hod_part': day_hod_part,
            'day_total': day_total,
            'cumulative': cumulative,
            'rules': RULES,
            'extra_activity_catalog': catalog_for_json(),
            'extra_activity_initial': (entry.extra_activity_lines if entry and entry.extra_activity_lines else []),
        },
    )


@login_required
def faculty_nt_dr_excel(request):
    """Faculty downloads own NT DR Excel: only dates with entries, last tab COMPILE."""
    from core.views import _faculty_portal_guard_redirect, user_can_faculty

    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_nt_dr_excel')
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
    if not period.start_date:
        messages.error(request, 'HOD has not set the Non-teaching DR period yet.')
        return redirect('core:faculty_nt_dr_entry')

    today = timezone.now().astimezone(IST).date()
    end = min(today, period.end_date or today)
    start = period.start_date
    if end < start:
        messages.error(request, 'No dates available in the Non-teaching DR period yet.')
        return redirect('core:faculty_nt_dr_entry')

    entries = list(
        NonTeachingDrEntry.objects.filter(
            faculty=fac,
            department=dept,
            report_date__gte=start,
            report_date__lte=end,
        )
        .select_related('faculty', 'attributed_hod')
        .order_by('report_date')
    )
    entries_by_date = {e.report_date: e for e in entries}
    attr_by_date = _hod_attribution_for_faculty_by_date(fac, dept, period, start, end)
    all_dates = set(entries_by_date.keys()) | {d for d, v in attr_by_date.items() if v}

    zero = Decimal('0')
    days: list = []
    for d in sorted(all_dates):
        entry = entries_by_date.get(d)
        bd = breakdown_from_values(values_from_entry(entry) if entry else {})
        plus = attr_by_date.get(d, zero) or zero
        fac_part = bd.get('faculty_credit', zero) or zero
        hod_part = (bd.get('hod_credit', zero) or zero) + plus
        total = (bd.get('total', zero) or zero) + plus
        if fac_part == zero and hod_part == zero and total == zero:
            continue
        days.append(d)

    if not days:
        messages.warning(request, 'No Non-teaching DR dates with entries to download yet.')
        return redirect('core:faculty_nt_dr_entry')

    wb = build_nt_dr_faculty_own_workbook(
        dept,
        fac,
        entries,
        days,
        attr_by_date=attr_by_date,
    )
    sn = (fac.short_name or 'FAC').strip().replace(' ', '_')
    fname = (
        f'NT_DR_{sn}_{dept.name}_{days[0].strftime("%d-%m-%Y")}_to_'
        f'{days[-1].strftime("%d-%m-%Y")}.xlsx'
    ).replace(' ', '_')
    return workbook_response(wb, fname)


@login_required
def faculty_nt_dr_department(request):
    from core.views import _faculty_portal_guard_redirect, user_can_faculty

    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_nt_dr_department')
    if blocked:
        return blocked
    fac = _faculty_user(request)
    if not fac:
        return redirect('accounts:role_redirect')
    dept = _faculty_dept(request, fac)
    if not dept:
        messages.error(request, 'No working division selected.')
        return redirect('core:faculty_dashboard')
    return _details_page(request, dept, template='core/nt_dr/faculty_department.html', is_hod=False)


@login_required
def hod_nt_dr_hub(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    from core.nt_dr_leaderboard import can_access_nt_dr_leaderboard

    scope = _nt_dr_scope(request)
    show_compile = can_access_nt_dr_compiled_export(request)
    show_leaderboard = can_access_nt_dr_leaderboard(request)
    compile_catalog = _nt_dr_compile_catalog(scope) if show_compile else None
    if scope.get('all_departments'):
        return render(
            request,
            'core/nt_dr/hod_hub_multi.html',
            {
                'scope': scope,
                'departments': scope['departments'],
                'scope_qs': _scope_query_suffix(scope),
                'show_nt_dr_compile': show_compile,
                'compile_catalog': compile_catalog,
                'show_leaderboard': show_leaderboard,
            },
        )
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    weeks = iso_weeks_in_range(period.start_date, period.end_date) if period.start_date and period.end_date else []
    n_fac = len(_dept_faculty_list(dept))
    n_rows = NonTeachingDrEntry.objects.filter(department=dept).count()
    return render(
        request,
        'core/nt_dr/hod_hub.html',
        {
            'department': dept,
            'period': period,
            'lock_label': lock_label(period),
            'weeks': weeks,
            'n_fac': n_fac,
            'n_rows': n_rows,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'show_nt_dr_compile': show_compile,
            'compile_catalog': compile_catalog,
            'show_leaderboard': show_leaderboard,
        },
    )


@login_required
def hod_nt_dr_management(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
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
            return _redirect_nt('core:hod_nt_dr_management', scope)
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
        messages.success(request, 'Non-teaching DR period, lock time, and department HOD saved.')
        return _redirect_nt('core:hod_nt_dr_management', scope)
    minute_options = list(range(0, 60, 5))
    hour_options = list(range(0, 24))
    weeks = iso_weeks_in_range(period.start_date, period.end_date) if period.start_date and period.end_date else []
    return render(
        request,
        'core/nt_dr/hod_management.html',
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
        },
    )


def _details_page(request, dept, *, template: str, is_hod: bool, scope: dict | None = None):
    period = get_or_create_period(dept)
    dates = period_dates(period)
    selected = _parse_date(request.GET.get('date'))
    today = timezone.now().astimezone(IST).date()
    if selected is None and dates:
        selected = today if today in dates else dates[-1]
    faculties_raw = list(_dept_faculties(dept))
    faculties = dedupe_faculties_by_short_name(faculties_raw)
    ids_by_sn = faculty_ids_by_short_name(faculties_raw)
    hod_keys = assigned_hod_merge_keys_for_departments([getattr(dept, 'pk', None)])
    faculties = sort_faculties_hods_first(faculties, hod_keys)
    entries = {}
    if selected:
        entries = {
            e.faculty_id: e
            for e in NonTeachingDrEntry.objects.filter(
                department=dept, report_date=selected
            ).select_related('faculty', 'attributed_hod')
        }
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
        attr_sources = _attribution_source_rows_for_faculty_ids(sources_map, twin_ids)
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
    scope = scope or {}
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
        },
    )


@login_required
def hod_nt_dr_details(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    return _details_page(request, dept, template='core/nt_dr/hod_details.html', is_hod=True, scope=scope)


@login_required
def hod_nt_dr_hod_section(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    fac = _faculty_in_dept(dept, request.GET.get('faculty_id') or 0)
    if not fac:
        messages.error(request, 'Faculty not found in this department.')
        return _redirect_nt('core:hod_nt_dr_details', scope)
    selected = _parse_date(request.GET.get('date') or request.POST.get('report_date'))
    if not selected or not period.start_date or not (period.start_date <= selected <= period.end_date):
        messages.error(request, 'Pick a date inside the Non-teaching DR period.')
        return _redirect_nt('core:hod_nt_dr_details', scope)
    entry = NonTeachingDrEntry.objects.filter(faculty=fac, department=dept, report_date=selected).first()
    hod_choices = active_semester_attributed_hod_choices(scope)
    default_hod = default_hod_faculty(dept, period)
    if request.method == 'POST':
        if entry is None:
            entry = NonTeachingDrEntry(faculty=fac, department=dept, report_date=selected)
        _apply_hod_post(entry, request.POST, request.user, period, scope=scope)
        apply_credits(entry)
        entry.save()
        messages.success(
            request,
            f'HOD section saved for {fac.short_name} on {selected.strftime("%d %b %Y")}. Total NT: {format_credit(entry.total_nt_credit)}',
        )
        return redirect(f'{request.path}?faculty_id={fac.pk}&date={selected.isoformat()}&department_id={dept.pk}')
    if entry:
        from core.nt_dr_credits import normalize_hod_credits_on_entry

        normalize_hod_credits_on_entry(entry)
    bd = breakdown_from_values(values_from_entry(entry) if entry else {})
    return render(
        request,
        'core/nt_dr/hod_section.html',
        {
            'department': dept,
            'period': period,
            'faculty': fac,
            'selected_date': selected,
            'entry': entry,
            'bd': bd,
            'hod_choices': hod_choices,
            'default_hod': default_hod,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
        },
    )


@login_required
def hod_nt_dr_edit_faculty(request):
    """HOD / admin edits any faculty NT DR row (lock time does not apply)."""
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept)
    fac = _faculty_in_dept(dept, request.GET.get('faculty_id') or request.POST.get('faculty_id') or 0)
    if not fac:
        messages.error(request, 'Faculty not found.')
        return _redirect_nt('core:hod_nt_dr_details', scope)
    selected = _parse_date(request.GET.get('date') or request.POST.get('report_date'))
    if not selected or not period.start_date or not (period.start_date <= selected <= period.end_date):
        messages.error(request, 'Pick a date inside the period.')
        return _redirect_nt('core:hod_nt_dr_details', scope)
    entry = NonTeachingDrEntry.objects.filter(faculty=fac, department=dept, report_date=selected).first()
    if request.method == 'POST':
        if entry is None:
            entry = NonTeachingDrEntry(faculty=fac, department=dept, report_date=selected)
        _apply_faculty_post(entry, request.POST)
        apply_credits(entry)
        entry.save()
        messages.success(request, f'Faculty DR updated for {fac.short_name} on {selected.strftime("%d %b %Y")}.')
        return redirect(
            f'{request.path}?faculty_id={fac.pk}&date={selected.isoformat()}&department_id={dept.pk}'
        )
    bd = breakdown_from_values(values_from_entry(entry) if entry else {})
    return render(
        request,
        'core/nt_dr/hod_edit_faculty.html',
        {
            'department': dept,
            'period': period,
            'faculty': fac,
            'selected_date': selected,
            'entry': entry,
            'bd': bd,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'extra_activity_catalog': catalog_for_json(),
            'extra_activity_initial': (entry.extra_activity_lines if entry and entry.extra_activity_lines else []),
        },
    )


@login_required
@require_POST
def hod_nt_dr_delete_entry(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return redirect('core:admin_dashboard')
    fac = _faculty_in_dept(dept, request.POST.get('faculty_id') or 0)
    selected = _parse_date(request.POST.get('report_date'))
    if fac and selected:
        NonTeachingDrEntry.objects.filter(faculty=fac, department=dept, report_date=selected).delete()
        messages.success(request, f'Deleted Non-teaching DR row for {fac.short_name} on {selected.strftime("%d %b %Y")}.')
    date_q = f'&date={selected.isoformat()}' if selected else ''
    return _redirect_nt('core:hod_nt_dr_details', scope, date_q)


@login_required
def hod_nt_dr_reports(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept and not scope.get('all_departments'):
        return redirect('core:admin_dashboard')
    period = get_or_create_period(dept) if dept else None
    weeks = (
        iso_weeks_in_range(period.start_date, period.end_date)
        if period and period.start_date and period.end_date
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
        'core/nt_dr/hod_reports.html',
        {
            'department': dept,
            'period': period,
            'weeks': weeks,
            'sel_week': sel_week,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
        },
    )


@login_required
@require_http_methods(['GET'])
def hod_nt_dr_excel(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    scope_kind = (request.GET.get('scope') or 'week').strip()
    if scope.get('all_departments') and scope_kind == 'all_departments':
        return _hod_nt_dr_excel_all_departments(request, scope)
    if scope.get('all_departments') and scope_kind == 'combine_all_departments':
        return _hod_nt_dr_excel_combine_all_departments(request, scope)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept:
        return _redirect_nt('core:hod_nt_dr_reports', scope)
    period = get_or_create_period(dept)
    if not period.start_date or not period.end_date:
        messages.error(request, 'Set start and end date in Non-teaching DR management first.')
        return _redirect_nt('core:hod_nt_dr_management', scope)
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
        return _redirect_nt('core:hod_nt_dr_reports', scope)

    scope_kind = (request.GET.get('scope') or 'week').strip()
    one_date = _parse_date(request.GET.get('date'))
    if scope_kind == 'date' and one_date:
        if one_date not in sel_week['days']:
            messages.error(request, 'That date is not in the selected week.')
            return _redirect_nt('core:hod_nt_dr_reports', scope)
        days = [one_date]
        week_meta = None
        fname = f'NT_DR_{dept.name}_{one_date.strftime("%d-%m-%Y")}.xlsx'.replace(' ', '_')
    else:
        days = list(sel_week['days'])
        week_meta = sel_week
        fname = f'NT_DR_{dept.name}_WK{sel_week["week"]}_{sel_week["monday"].strftime("%d-%m-%Y")}.xlsx'.replace(
            ' ', '_'
        )

    faculties = _dept_faculty_list(dept)
    entries = list(
        NonTeachingDrEntry.objects.filter(department=dept, report_date__in=days).select_related('faculty')
    )
    wb = build_nt_dr_workbook(dept, faculties, entries, days, week=week_meta)
    return workbook_response(wb, fname)


@login_required
def hod_nt_dr_compile(request):
    """Compile NT DR: multi-week select UI → Excel with daily sheets per week + final COMPILE."""
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    dept, scope = _resolve_admin_dept(request, scope)
    if not dept and not scope.get('all_departments') and scope.get('kind') != 'selectable':
        return redirect('core:admin_dashboard')

    multi_scope = scope.get('kind') != 'department_fixed'
    compile_catalog = _nt_dr_compile_catalog(scope) if multi_scope else None

    # Weeks = union of periods for departments in current scope (or all catalog depts)
    week_depts = list(scope.get('departments') or [])
    if multi_scope and compile_catalog and compile_catalog.get('departments'):
        ids = [x['id'] for x in compile_catalog['departments']]
        week_depts = list(
            Department.objects.filter(pk__in=ids).select_related('institute_semester')
        )
    if dept and not multi_scope:
        week_depts = [dept]

    seen = set()
    weeks = []
    for d in week_depts:
        p = get_or_create_period(d)
        if not p.start_date or not p.end_date:
            continue
        for w in iso_weeks_in_range(p.start_date, p.end_date):
            key = (w['year'], w['week'])
            if key not in seen:
                seen.add(key)
                weeks.append(w)
    weeks.sort(key=lambda x: (x['year'], x['week']))
    period = get_or_create_period(dept) if dept else None

    return render(
        request,
        'core/nt_dr/hod_compile_weeks.html',
        {
            'department': dept,
            'period': period,
            'weeks': weeks,
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            'multi_scope': multi_scope,
            'compile_catalog': compile_catalog,
        },
    )


@login_required
@require_http_methods(['GET'])
def hod_nt_dr_multi_week_excel(request):
    """Download multi-week Compile NT DR Excel (daily sheets per week + WK sheets + COMPILE)."""
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)

    raw_weeks = request.GET.getlist('week')
    if not raw_weeks:
        messages.error(request, 'Select at least one week.')
        return _redirect_nt('core:hod_nt_dr_compile', scope)

    def _parse_week_keys(raw_list):
        keys = []
        for raw in raw_list:
            raw = (raw or '').strip()
            if '-' not in raw:
                continue
            try:
                y, w = raw.split('-', 1)
                keys.append((int(y), int(w)))
            except ValueError:
                continue
        return keys

    wanted = _parse_week_keys(raw_weeks)
    if not wanted:
        messages.error(request, 'Select at least one valid week.')
        return _redirect_nt('core:hod_nt_dr_compile', scope)

    # Optional ZIP: one workbook per department (legacy)
    if (request.GET.get('scope') or '') == 'all_departments':
        depts_zip = list(scope.get('departments') or [])
        if not depts_zip:
            dept, scope = _resolve_admin_dept(request, scope)
            depts_zip = [dept] if dept else []
        buf = io.BytesIO()
        count = 0
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
            for dept in depts_zip:
                period = get_or_create_period(dept)
                if not period.start_date or not period.end_date:
                    continue
                weeks_all = iso_weeks_in_range(period.start_date, period.end_date)
                sel = [w for w in weeks_all if (w['year'], w['week']) in set(wanted)]
                if not sel:
                    continue
                days = []
                seen = set()
                for w in sel:
                    for d in w['days']:
                        if d not in seen:
                            seen.add(d)
                            days.append(d)
                faculties = _dept_faculty_list(dept)
                entries = list(
                    NonTeachingDrEntry.objects.filter(
                        department=dept, report_date__in=days
                    ).select_related('faculty')
                )
                wb = build_nt_dr_multi_week_workbook(dept, faculties, entries, sel)
                inner = io.BytesIO()
                wb.save(inner)
                wks = '_'.join(f'W{w["week"]}' for w in sel[:6])
                fname = f'NT_DR_Compile_{dept.name}_{wks}.xlsx'.replace(' ', '_')
                zf.writestr(fname, inner.getvalue())
                count += 1
        if not count:
            messages.error(request, 'No departments had data for the selected weeks.')
            return _redirect_nt('core:hod_nt_dr_compile', scope)
        buf.seek(0)
        resp = HttpResponse(buf.getvalue(), content_type='application/zip')
        resp['Content-Disposition'] = 'attachment; filename="NT_DR_Compile_multi_week_all_depts.zip"'
        return resp

    # Multi-select semesters + departments → one combined Excel (faculty once)
    from core.semester_scope import departments_for_institute_semester

    sem_ids = []
    for raw in request.GET.getlist('semester_id') or request.GET.getlist('institute_semester_id'):
        if str(raw).isdigit():
            sem_ids.append(int(raw))
    dept_ids = []
    for raw in request.GET.getlist('department_id'):
        if str(raw).isdigit():
            dept_ids.append(int(raw))

    if scope.get('kind') == 'department_fixed':
        dept, scope = _resolve_admin_dept(request, scope)
        if not dept:
            return _redirect_nt('core:hod_nt_dr_compile', scope)
        departments = [dept]
    elif dept_ids or sem_ids:
        allowed_sems = {s.pk: s for s in (scope.get('semester_choices') or [])}
        if not allowed_sems and scope.get('selected_semester_id'):
            s = InstituteSemester.objects.filter(pk=scope['selected_semester_id']).first()
            if s:
                allowed_sems = {s.pk: s}
        if not sem_ids:
            sem_ids = list(allowed_sems.keys())
        sem_ids = [sid for sid in sem_ids if sid in allowed_sems]
        allowed_depts: dict[int, Department] = {}
        for sid in sem_ids:
            for d in departments_for_institute_semester(allowed_sems[sid]):
                allowed_depts[d.pk] = d
        if not dept_ids:
            dept_ids = list(allowed_depts.keys())
        departments = [allowed_depts[did] for did in dept_ids if did in allowed_depts]
    elif scope.get('all_departments'):
        departments = list(scope.get('departments') or [])
    else:
        dept, scope = _resolve_admin_dept(request, scope)
        departments = [dept] if dept else []

    if not departments:
        messages.error(request, 'Select at least one department.')
        return _redirect_nt('core:hod_nt_dr_compile', scope)

    wanted_set = set(wanted)
    seen_week = set()
    sel = []
    for d in departments:
        period = get_or_create_period(d)
        if not period.start_date or not period.end_date:
            continue
        for w in iso_weeks_in_range(period.start_date, period.end_date):
            key = (w['year'], w['week'])
            if key in wanted_set and key not in seen_week:
                seen_week.add(key)
                sel.append(w)
    sel.sort(key=lambda x: (x['year'], x['week']))
    if not sel:
        messages.error(request, 'Selected weeks are outside the chosen department period(s).')
        return _redirect_nt('core:hod_nt_dr_compile', scope)

    days = []
    seen_d = set()
    for w in sel:
        for d in w['days']:
            if d not in seen_d:
                seen_d.add(d)
                days.append(d)

    # Single department → existing workbook; multiple → merge faculty by short_name once
    if len(departments) == 1:
        dept = departments[0]
        faculties = _dept_faculty_list(dept)
        entries = list(
            NonTeachingDrEntry.objects.filter(department=dept, report_date__in=days).select_related(
                'faculty'
            )
        )
        wb = build_nt_dr_multi_week_workbook(dept, faculties, entries, sel)
        label = dept.name
    else:
        faculty_groups = _nt_dr_combined_faculty_groups(departments)
        entries = list(
            NonTeachingDrEntry.objects.filter(
                department_id__in=[d.pk for d in departments],
                report_date__in=days,
            ).select_related('faculty', 'department', 'department__institute_semester')
        )
        wb = build_nt_dr_multi_week_combined_workbook(departments, faculty_groups, entries, sel)
        label = f'{len(departments)}depts'

    wks = '_'.join(f'W{w["week"]}' for w in sel[:8])
    fname = f'NT_DR_Compile_{label}_{wks}_{timezone.now().strftime("%Y%m%d")}.xlsx'.replace(' ', '_')
    return workbook_response(wb, fname)


def _hod_nt_dr_excel_all_departments(request, scope: dict) -> HttpResponse:
    """Zip Excel workbooks for every department in scope."""
    yw = (request.GET.get('week') or '').strip()
    scope_kind = (request.GET.get('scope') or 'week').strip()
    one_date = _parse_date(request.GET.get('date'))
    buf = io.BytesIO()
    count = 0
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for dept in scope.get('departments') or []:
            period = get_or_create_period(dept)
            if not period.start_date or not period.end_date:
                continue
            weeks = iso_weeks_in_range(period.start_date, period.end_date)
            sel_week = None
            if yw and '-' in yw:
                try:
                    y, w = yw.split('-', 1)
                    sel_week = next((x for x in weeks if x['year'] == int(y) and x['week'] == int(w)), None)
                except ValueError:
                    sel_week = None
            if sel_week is None and weeks:
                sel_week = weeks[0]
            if not sel_week:
                continue
            if scope_kind == 'date' and one_date:
                if one_date not in sel_week['days']:
                    continue
                days = [one_date]
                week_meta = None
                fname = f'NT_DR_{dept.name}_{one_date.strftime("%d-%m-%Y")}.xlsx'.replace(' ', '_')
            else:
                days = list(sel_week['days'])
                week_meta = sel_week
                fname = f'NT_DR_{dept.name}_WK{sel_week["week"]}.xlsx'.replace(' ', '_')
            faculties = _dept_faculty_list(dept)
            entries = list(
                NonTeachingDrEntry.objects.filter(department=dept, report_date__in=days).select_related('faculty')
            )
            wb = build_nt_dr_workbook(dept, faculties, entries, days, week=week_meta)
            xbuf = io.BytesIO()
            wb.save(xbuf)
            zf.writestr(fname, xbuf.getvalue())
            count += 1
    if count == 0:
        messages.error(request, 'No department had a valid period/week for export.')
        return _redirect_nt('core:hod_nt_dr_reports', scope)
    buf.seek(0)
    zip_name = 'NT_DR_all_departments.zip'
    resp = HttpResponse(buf.getvalue(), content_type='application/zip')
    resp['Content-Disposition'] = f'attachment; filename="{zip_name}"'
    return resp


def _hod_nt_dr_excel_combine_all_departments(request, scope: dict) -> HttpResponse:
    """Single Excel: all departments on shared daily + compile sheets (faculty merged by short name)."""
    departments = list(scope.get('departments') or [])
    if not departments:
        messages.error(request, 'No departments in scope.')
        return _redirect_nt('core:hod_nt_dr_reports', scope)

    sel_week, _weeks = _resolve_nt_dr_week(scope, request)
    if not sel_week:
        messages.error(request, 'Set start and end date in Non-teaching DR management first, then select a week.')
        return _redirect_nt('core:hod_nt_dr_reports', scope)

    scope_kind = (request.GET.get('scope') or 'week').strip()
    one_date = _parse_date(request.GET.get('date'))
    if scope_kind == 'date' and one_date:
        if one_date not in sel_week['days']:
            messages.error(request, 'That date is not in the selected week.')
            return _redirect_nt('core:hod_nt_dr_reports', scope)
        days = [one_date]
        week_meta = None
        fname = f'NT_DR_ALL_COMBINED_{one_date.strftime("%d-%m-%Y")}.xlsx'
    else:
        days = list(sel_week['days'])
        week_meta = sel_week
        fname = (
            f'NT_DR_ALL_COMBINED_WK{sel_week["week"]}_{sel_week["monday"].strftime("%d-%m-%Y")}.xlsx'
        )

    dept_ids = [d.pk for d in departments]
    faculty_groups = _nt_dr_combined_faculty_groups(departments)
    entries = list(
        NonTeachingDrEntry.objects.filter(department_id__in=dept_ids, report_date__in=days).select_related(
            'faculty', 'department'
        )
    )
    wb = build_nt_dr_combined_workbook(departments, faculty_groups, entries, days, week=week_meta)
    return workbook_response(wb, fname.replace(' ', '_'))


def _nt_dr_compile_catalog(scope: dict) -> dict:
    """Semesters + departments available for multi-scope compiled Excel UI."""
    from core.semester_scope import departments_for_institute_semester

    semesters = list(scope.get('semester_choices') or [])
    if not semesters and scope.get('selected_semester_id'):
        sem = InstituteSemester.objects.filter(pk=scope['selected_semester_id']).first()
        if sem:
            semesters = [sem]
    depts = []
    for sem in semesters:
        for d in departments_for_institute_semester(sem):
            depts.append(
                {
                    'id': d.pk,
                    'name': d.name,
                    'semester_id': sem.pk,
                    'semester_label': sem.label,
                }
            )
    p_start, p_end = _period_bounds(
        Department.objects.filter(pk__in=[x['id'] for x in depts]).select_related('institute_semester')
        if depts
        else []
    )
    return {
        'semesters': [{'id': s.pk, 'label': s.label} for s in semesters],
        'departments': depts,
        'default_from': p_start.isoformat() if p_start else '',
        'default_to': p_end.isoformat() if p_end else '',
    }


def _days_inclusive(start, end) -> list:
    if not start or not end or end < start:
        return []
    out = []
    cur = start
    while cur <= end:
        out.append(cur)
        cur += timedelta(days=1)
    return out


@login_required
@require_http_methods(['GET'])
def hod_nt_dr_compiled_excel(request):
    """
    One compiled NT DR Excel across multiple academic semesters + departments + date range.
    Faculty with the same short name are merged into a single row; Academic semester and
    Department columns list every scope they appear in.
    """
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    if not can_access_nt_dr_compiled_export(request):
        messages.error(request, 'Compiled NT DR Excel is available to semester admin and super admin only.')
        return redirect('core:hod_nt_dr_hub')
    scope = _nt_dr_scope(request)
    if scope.get('kind') == 'department_fixed':
        messages.error(request, 'Compiled multi-scope Excel is available for admin scope only.')
        return _redirect_nt('core:hod_nt_dr_hub', scope)

    from core.semester_scope import departments_for_institute_semester

    sem_ids = []
    for raw in request.GET.getlist('semester_id') or request.GET.getlist('institute_semester_id'):
        if str(raw).isdigit():
            sem_ids.append(int(raw))
    dept_ids = []
    for raw in request.GET.getlist('department_id'):
        if str(raw).isdigit():
            dept_ids.append(int(raw))

    allowed_sems = {s.pk: s for s in (scope.get('semester_choices') or [])}
    if not allowed_sems and scope.get('selected_semester_id'):
        s = InstituteSemester.objects.filter(pk=scope['selected_semester_id']).first()
        if s:
            allowed_sems = {s.pk: s}
    if not sem_ids:
        sem_ids = list(allowed_sems.keys())
    sem_ids = [sid for sid in sem_ids if sid in allowed_sems]
    if not sem_ids:
        messages.error(request, 'Select at least one academic semester.')
        return _redirect_nt('core:hod_nt_dr_hub', scope)

    allowed_depts: dict[int, Department] = {}
    for sid in sem_ids:
        for d in departments_for_institute_semester(allowed_sems[sid]):
            allowed_depts[d.pk] = d
    if not dept_ids:
        dept_ids = list(allowed_depts.keys())
    departments = [allowed_depts[did] for did in dept_ids if did in allowed_depts]
    if not departments:
        messages.error(request, 'Select at least one department.')
        return _redirect_nt('core:hod_nt_dr_hub', scope)

    date_from = _parse_date(request.GET.get('date_from') or request.GET.get('from'))
    date_to = _parse_date(request.GET.get('date_to') or request.GET.get('to') or request.GET.get('upto'))
    p_start, p_end = _period_bounds(departments)
    if not date_from:
        date_from = p_start
    if not date_to:
        date_to = p_end
    if not date_from or not date_to:
        messages.error(request, 'Set a date range (from / upto).')
        return _redirect_nt('core:hod_nt_dr_hub', scope)
    if date_to < date_from:
        messages.error(request, 'End date cannot be before start date.')
        return _redirect_nt('core:hod_nt_dr_hub', scope)

    days = _days_inclusive(date_from, date_to)
    if len(days) > 120:
        messages.error(request, 'Date range is too long (max 120 days). Narrow the range and try again.')
        return _redirect_nt('core:hod_nt_dr_hub', scope)

    faculty_groups = _nt_dr_combined_faculty_groups(departments)
    dept_id_list = [d.pk for d in departments]
    entries = list(
        NonTeachingDrEntry.objects.filter(
            department_id__in=dept_id_list,
            report_date__gte=date_from,
            report_date__lte=date_to,
        ).select_related('faculty', 'department', 'department__institute_semester')
    )
    # Prefer scope labels from actual entries when present (more accurate merge labels)
    entry_scope: dict[str, dict] = {}
    for e in entries:
        fac = e.faculty
        if not fac:
            continue
        key = faculty_merge_key(fac)
        bucket = entry_scope.setdefault(key, {'sems': set(), 'depts': set()})
        if e.department_id:
            bucket['depts'].add(e.department.name)
            sem = getattr(e.department, 'institute_semester', None)
            if sem and sem.label:
                bucket['sems'].add(sem.label)
    for g in faculty_groups:
        extra = entry_scope.get(g['key'])
        if not extra:
            continue
        if extra['sems']:
            g['semester_labels'] = sorted(extra['sems'] | set(g.get('semester_labels') or []))
        if extra['depts']:
            g['dept_names'] = sorted(extra['depts'] | set(g.get('dept_names') or []))

    wb = build_nt_dr_compiled_range_workbook(departments, faculty_groups, entries, days)
    fname = (
        f'NT_DR_COMPILED_{date_from.strftime("%d-%m-%Y")}_to_{date_to.strftime("%d-%m-%Y")}.xlsx'
    )
    return workbook_response(wb, fname.replace(' ', '_'))


def _period_bounds(departments) -> tuple:
    starts, ends = [], []
    for d in departments:
        p = get_or_create_period(d)
        if p.start_date:
            starts.append(p.start_date)
        if p.end_date:
            ends.append(p.end_date)
    return (min(starts) if starts else None, max(ends) if ends else None)


def _analytics_day_details(day_rows: list[dict]) -> list[dict]:
    out = []
    for r in day_rows:
        bd = r['bd']
        plus = r.get('hod_attributed_plus') or Decimal('0')
        out.append(
            {
                **r,
                'detail_sections': _detail_sections_for_row(
                    r.get('entry'), bd, hod_attributed_plus=plus
                ),
            }
        )
    return out


@login_required
def faculty_nt_dr_analytics(request):
    from core.views import _faculty_portal_guard_redirect, user_can_faculty

    if not user_can_faculty(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    blocked = _faculty_portal_guard_redirect(request, 'faculty_nt_dr_analytics')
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
    today = timezone.now().astimezone(IST).date()
    start, end, preset = resolve_range(
        request, period_start=period.start_date, period_end=period.end_date, today=today
    )
    data = build_nt_dr_analytics(
        departments=[dept],
        faculties=[fac],
        start=start,
        end=end,
        selected_faculty_id=fac.pk,
    )
    data['day_rows'] = _analytics_day_details(data['day_rows'])
    return render(
        request,
        'core/nt_dr/analytics.html',
        {
            'is_faculty': True,
            'is_hod': False,
            'faculty': fac,
            'department': dept,
            'period': period,
            'preset': preset,
            'start': start,
            'end': end,
            'today': today,
            'faculty_choices': [],
            'selected_faculty_id': str(fac.pk),
            'scope': {},
            'scope_qs': '',
            **data,
        },
    )


@login_required
def hod_nt_dr_analytics(request):
    if not _admin_ok(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    scope = _nt_dr_scope(request)
    departments = list(scope.get('departments') or [])
    if not scope.get('all_departments'):
        dept, scope = _resolve_admin_dept(request, scope)
        if not dept:
            return redirect('core:admin_dashboard')
        departments = [dept]
    if not departments:
        messages.error(request, 'Select a department first.')
        return redirect('core:admin_dashboard')

    faculties = []
    seen_keys: set[str] = set()
    for d in departments:
        for f in _dept_faculty_list(d):
            key = faculty_merge_key(f)
            if key in seen_keys:
                continue
            seen_keys.add(key)
            faculties.append(f)

    raw_fid = (request.GET.get('faculty_id') or 'all').strip()
    selected_faculty_id = None
    if raw_fid.isdigit():
        fid = int(raw_fid)
        if any(f.pk == fid for f in faculties):
            selected_faculty_id = fid

    p_start, p_end = _period_bounds(departments)
    today = timezone.now().astimezone(IST).date()
    start, end, preset = resolve_range(request, period_start=p_start, period_end=p_end, today=today)
    try:
        data = build_nt_dr_analytics(
            departments=departments,
            faculties=faculties,
            start=start,
            end=end,
            selected_faculty_id=selected_faculty_id,
        )
        data['day_rows'] = _analytics_day_details(data['day_rows'])
    except Exception as exc:
        from django.db.utils import OperationalError, ProgrammingError

        msg = str(exc).lower()
        if isinstance(exc, (OperationalError, ProgrammingError)) or 'no such column' in msg or 'does not exist' in msg:
            messages.error(
                request,
                'NT DR analytics could not load (database schema out of date). '
                'On the server run: python manage.py migrate   then reload the web app.',
            )
            return redirect('core:hod_nt_dr_hub')
        raise
    dept = departments[0] if len(departments) == 1 else None
    return render(
        request,
        'core/nt_dr/analytics.html',
        {
            'is_faculty': False,
            'is_hod': True,
            'faculty': next((f for f in faculties if f.pk == selected_faculty_id), None),
            'department': dept,
            'departments': departments,
            'period': get_or_create_period(dept) if dept else None,
            'preset': preset,
            'start': start,
            'end': end,
            'today': today,
            'faculty_choices': faculties,
            'selected_faculty_id': str(selected_faculty_id) if selected_faculty_id else 'all',
            'scope': scope,
            'scope_qs': _scope_query_suffix(scope),
            **data,
        },
    )


@login_required
def hod_nt_dr_leaderboard(request):
    """Super admin only: cumulative NT DR leaderboard (deduped, highest first)."""
    from django.urls import reverse

    from core.nt_dr_leaderboard import (
        active_leaderboard_semesters,
        build_nt_dr_leaderboard,
        can_access_nt_dr_leaderboard,
        departments_for_leaderboard,
        faculties_raw_for_departments,
    )

    if not can_access_nt_dr_leaderboard(request):
        messages.error(request, 'Access denied. Leaderboard is for super admin only.')
        return redirect('core:hod_nt_dr_hub')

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
    filter_departments = departments_for_leaderboard(semester=selected_semester)

    faculties_raw = faculties_raw_for_departments(departments)
    data = build_nt_dr_leaderboard(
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
        'core/nt_dr/leaderboard.html',
        {
            'semesters': semesters,
            'filter_departments': filter_departments,
            'selected_semester_id': str(selected_semester.pk) if selected_semester else '',
            'selected_department_id': str(selected_department_id) if selected_department_id else '',
            'scope_label': scope_label,
            'departments': departments,
            'product_title': 'NT DR Leaderboard',
            'total_label': 'Total NT',
            'hub_url': reverse('core:hod_nt_dr_hub'),
            'leaderboard_url': reverse('core:hod_nt_dr_leaderboard'),
            'hero_gradient': 'linear-gradient(125deg,#042f2e 0%,#0f766e 48%,#06b6d4 100%)',
            **data,
        },
    )
