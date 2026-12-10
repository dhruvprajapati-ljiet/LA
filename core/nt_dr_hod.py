"""Resolve departmental HOD faculty for Non-teaching DR attribution."""
from __future__ import annotations

from types import SimpleNamespace

from core.models import Faculty, NonTeachingDrPeriod
from core.nt_dr_faculty import dedupe_faculties_by_short_name, faculty_merge_key


def nt_dr_assigned_hod(dept, period: NonTeachingDrPeriod | None = None) -> Faculty | None:
    """HOD set on Non-teaching DR management for this department."""
    if period is None:
        period = (
            NonTeachingDrPeriod.objects.filter(department=dept)
            .select_related('assigned_hod')
            .first()
        )
    if period and period.assigned_hod_id:
        return period.assigned_hod
    return None


def assigned_hod_merge_keys_for_departments(dept_ids) -> set[str]:
    """Merge keys (same as faculty_merge_key) of NT DR assigned HODs."""
    ids = [int(x) for x in (dept_ids or []) if x]
    if not ids:
        return set()
    keys: set[str] = set()
    for sn, pk in (
        NonTeachingDrPeriod.objects.filter(department_id__in=ids, assigned_hod_id__isnull=False)
        .values_list('assigned_hod__short_name', 'assigned_hod_id')
    ):
        key = (sn or '').strip().upper()
        keys.add(key if key else f'#{pk or 0}')
    return keys


def faculty_is_assigned_hod(fac, hod_keys: set[str]) -> bool:
    if not fac or not hod_keys:
        return False
    key = faculty_merge_key(fac)
    return bool(key and key in hod_keys)


def sort_faculties_hods_first(faculties: list, hod_keys: set[str]) -> list:
    """Assigned HODs first (stable among each group), then remaining faculty."""
    if not faculties:
        return []
    if not hod_keys:
        return list(faculties)
    hods = [f for f in faculties if faculty_is_assigned_hod(f, hod_keys)]
    others = [f for f in faculties if not faculty_is_assigned_hod(f, hod_keys)]
    return hods + others


def faculty_name_with_hod_tag(fac, hod_keys: set[str] | None = None) -> str:
    name = (getattr(fac, 'full_name', None) or '').strip()
    if hod_keys and faculty_is_assigned_hod(fac, hod_keys):
        if name:
            return f'{name} (HOD)' if '(HOD)' not in name.upper() else name
        return '(HOD)'
    return name


def tag_display_name_if_hod(display_name: str, fac, hod_keys: set[str] | None = None) -> str:
    """Append (HOD) to a display name (keeps multi-line dept suffix after the tag)."""
    name = (display_name or '').strip()
    if not hod_keys or not faculty_is_assigned_hod(fac, hod_keys):
        return name or faculty_name_with_hod_tag(fac, None)
    if '(HOD)' in name.upper():
        return name
    if '\n' in name:
        first, rest = name.split('\n', 1)
        first = first.rstrip() or (getattr(fac, 'full_name', None) or '').strip()
        return f'{first} (HOD)\n{rest}' if first else f'(HOD)\n{rest}'
    base = name or (getattr(fac, 'full_name', None) or '').strip()
    return f'{base} (HOD)' if base else '(HOD)'


def default_hod_faculty(dept, period: NonTeachingDrPeriod | None = None) -> Faculty | None:
    """Default attributed HOD = the faculty assigned in NT DR management."""
    return nt_dr_assigned_hod(dept, period)


def default_hod_faculty_id(dept, period: NonTeachingDrPeriod | None = None) -> int | None:
    fac = default_hod_faculty(dept, period)
    return fac.pk if fac else None


def department_hod_faculty_choices(dept) -> list[Faculty]:
    """Department faculty for NT DR HOD picker — one row per short_name."""
    from core.faculty_scope import faculty_queryset_for_department_listing

    return dedupe_faculties_by_short_name(list(faculty_queryset_for_department_listing(dept)))


def _departments_in_active_faculty_portal_semesters():
    """All departments whose academic semester has faculty portal open."""
    from core.models import Department

    return (
        Department.objects.filter(institute_semester__faculty_portal_active=True)
        .select_related('institute_semester')
        .order_by('-institute_semester__sort_order', 'institute_semester__label', 'name')
    )


def active_semester_attributed_hod_choices(scope: dict | None = None) -> list:
    """
    One row per department in every academic semester with faculty portal open.
    Uses NT DR management ``assigned_hod`` only.
    Label: «Dept — SHORT — Full name» (short_name first).
    """
    departments = list(_departments_in_active_faculty_portal_semesters())
    dept_ids = [d.pk for d in departments]
    periods = {
        p.department_id: p
        for p in NonTeachingDrPeriod.objects.filter(department_id__in=dept_ids).select_related(
            'assigned_hod'
        )
    }
    choices = []
    seen_dept_sn: set[tuple[int, str]] = set()
    for dept in departments:
        period = periods.get(dept.pk)
        fac = period.assigned_hod if period and period.assigned_hod_id else None
        sn_key = faculty_merge_key(fac) if fac else ''
        dedupe_key = (dept.pk, sn_key)
        if fac and dedupe_key in seen_dept_sn:
            continue
        if fac:
            seen_dept_sn.add(dedupe_key)
        sn = (fac.short_name or '').strip() if fac else ''
        choices.append(
            SimpleNamespace(
                pk=fac.pk if fac else None,
                assigned=bool(fac),
                department=dept,
                department_name=dept.name,
                semester_label=getattr(getattr(dept, 'institute_semester', None), 'label', '') or '',
                hod_name=fac.full_name if fac else '',
                short_name=sn,
                label=(
                    f'{dept.name} — {sn} — {fac.full_name}'
                    if fac and sn
                    else (
                        f'{dept.name} — {fac.full_name}'
                        if fac
                        else f'{dept.name} — HOD not assigned'
                    )
                ),
            )
        )
    return choices


def attributed_hod_allowed_ids(scope: dict | None = None) -> set[int]:
    return {c.pk for c in active_semester_attributed_hod_choices(scope) if c.assigned and c.pk}


def _active_semester_department_ids() -> list[int]:
    return list(_departments_in_active_faculty_portal_semesters().values_list('pk', flat=True))


def _attribution_reason_text(entry) -> str:
    note = (getattr(entry, 'hod_other_hod_initials', None) or '').strip()
    if note:
        return note
    parts = []
    for label, field in (
        ('leave', 'hod_leave_taken'),
        ('error', 'hod_error_desc'),
        ('delay', 'hod_delay_desc'),
        ('comment', 'hod_comment_desc'),
    ):
        txt = (getattr(entry, field, None) or '').strip()
        if txt:
            parts.append(f'{label}: {txt}')
    return ' · '.join(parts) if parts else 'Faculty minus -> HOD plus'


def build_hod_attribution_for_date(
    dept,
    report_date,
    period: NonTeachingDrPeriod | None = None,
) -> tuple[dict[int, 'Decimal'], dict[int, list]]:
    """
    Plus credits for each attributed HOD faculty_id on ``report_date``.

    Includes:
    - Same-department rows (blank attributed_hod → this dept's assigned HOD)
    - Other active-semester departments that explicitly attributed minus to a HOD
      (so FY2 minus to FY1 HOD appears on FY1 HOD's DR)

    Returns (totals_by_hod_id, source_rows_by_hod_id).
    """
    from decimal import Decimal

    from core.models import NonTeachingDrEntry
    from core.nt_dr_credits import hod_attributed_minus, values_from_entry

    totals: dict[int, Decimal] = {}
    sources: dict[int, list] = {}
    if not report_date or not dept:
        return totals, sources

    zero = Decimal('0')
    default_hod_id = default_hod_faculty_id(dept, period)
    active_ids = _active_semester_department_ids()

    same_qs = (
        NonTeachingDrEntry.objects.filter(department=dept, report_date=report_date)
        .select_related('faculty', 'department', 'attributed_hod')
    )
    for e in same_qs:
        minus = hod_attributed_minus(values_from_entry(e))
        if minus <= zero:
            continue
        hod_id = e.attributed_hod_id or default_hod_id
        if not hod_id:
            continue
        totals[hod_id] = totals.get(hod_id, zero) + minus
        fac = e.faculty
        sources.setdefault(hod_id, []).append(
            {
                'minus': minus,
                'reason': _attribution_reason_text(e),
                'faculty_short': (fac.short_name if fac else '') or '',
                'faculty_name': (fac.full_name if fac else '') or '',
                'department_name': dept.name,
                'department_id': dept.pk,
            }
        )

    cross_qs = (
        NonTeachingDrEntry.objects.filter(
            report_date=report_date,
            attributed_hod_id__isnull=False,
        )
        .exclude(department=dept)
        .select_related('faculty', 'department', 'attributed_hod')
    )
    if active_ids:
        cross_qs = cross_qs.filter(department_id__in=active_ids)
    for e in cross_qs:
        minus = hod_attributed_minus(values_from_entry(e))
        if minus <= zero:
            continue
        hod_id = e.attributed_hod_id
        if not hod_id:
            continue
        totals[hod_id] = totals.get(hod_id, zero) + minus
        fac = e.faculty
        src_dept = e.department
        sources.setdefault(hod_id, []).append(
            {
                'minus': minus,
                'reason': _attribution_reason_text(e),
                'faculty_short': (fac.short_name if fac else '') or '',
                'faculty_name': (fac.full_name if fac else '') or '',
                'department_name': src_dept.name if src_dept else '',
                'department_id': src_dept.pk if src_dept else None,
            }
        )

    return totals, sources


def build_hod_attribution_for_faculty_range(
    fac,
    *,
    start,
    end,
    home_dept=None,
) -> dict:
    """
    Plus credits this faculty earned as attributed HOD (by pk + same short_name)
    from any active-semester department, grouped by date.
    """
    from decimal import Decimal

    from core.models import Faculty, NonTeachingDrEntry
    from core.nt_dr_credits import hod_attributed_minus, values_from_entry

    result: dict = {}
    if not fac or not start or not end:
        return result

    zero = Decimal('0')
    twin_ids = {fac.pk}
    sn = (fac.short_name or '').strip()
    if sn:
        twin_ids |= set(
            Faculty.objects.filter(short_name__iexact=sn).values_list('pk', flat=True)
        )

    active_ids = _active_semester_department_ids()
    qs = NonTeachingDrEntry.objects.filter(
        report_date__gte=start,
        report_date__lte=end,
        attributed_hod_id__in=twin_ids,
    )
    if active_ids:
        qs = qs.filter(department_id__in=active_ids)

    if home_dept is not None:
        period = NonTeachingDrPeriod.objects.filter(department=home_dept).first()
        default_id = default_hod_faculty_id(home_dept, period)
        if default_id and default_id in twin_ids:
            for e in NonTeachingDrEntry.objects.filter(
                department=home_dept,
                report_date__gte=start,
                report_date__lte=end,
                attributed_hod_id__isnull=True,
            ):
                minus = hod_attributed_minus(values_from_entry(e))
                if minus <= zero:
                    continue
                result[e.report_date] = result.get(e.report_date, zero) + minus

    for e in qs:
        minus = hod_attributed_minus(values_from_entry(e))
        if minus <= zero:
            continue
        result[e.report_date] = result.get(e.report_date, zero) + minus
    return result

