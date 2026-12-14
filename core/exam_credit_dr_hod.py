"""Resolve departmental HOD faculty for Exam Credit DR attribution."""
from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
from types import SimpleNamespace

from core.credit_display import CREDIT_QUANT as Q
from core.exam_credit_dr_faculty import dedupe_faculties_by_short_name, faculty_merge_key
from core.models import ExamCreditDrPeriod, Faculty


def entry_attributed_hod_ids(entry, default_hod_id: int | None = None) -> list[int]:
    """Ordered unique HOD faculty PKs for this entry (multi-select, then FK, then default)."""
    raw = getattr(entry, 'attributed_hod_ids', None) or []
    ids: list[int] = []
    seen: set[int] = set()
    if isinstance(raw, (list, tuple)):
        for x in raw:
            try:
                i = int(x)
            except (TypeError, ValueError):
                continue
            if i and i not in seen:
                seen.add(i)
                ids.append(i)
    if not ids:
        fk = getattr(entry, 'attributed_hod_id', None)
        if fk:
            ids = [int(fk)]
            seen.add(int(fk))
    if not ids and default_hod_id:
        ids = [int(default_hod_id)]
    return ids


def split_credit_among(total: Decimal, n: int) -> list[Decimal]:
    """Split ``total`` into ``n`` equal shares (last share absorbs rounding remainder)."""
    zero = Decimal('0')
    if n <= 0 or total <= zero:
        return []
    if n == 1:
        return [total.quantize(Q, rounding=ROUND_HALF_UP)]
    share = (total / Decimal(n)).quantize(Q, rounding=ROUND_HALF_UP)
    parts = [share] * n
    parts[-1] = (total - sum(parts[:-1])).quantize(Q, rounding=ROUND_HALF_UP)
    return parts


def exam_credit_dr_assigned_hod(dept, period: ExamCreditDrPeriod | None = None) -> Faculty | None:
    """HOD set on Exam Credit DR management for this department."""
    if period is None:
        period = (
            ExamCreditDrPeriod.objects.filter(department=dept)
            .select_related('assigned_hod')
            .first()
        )
    if period and period.assigned_hod_id:
        return period.assigned_hod
    return None


def assigned_hod_merge_keys_for_departments(dept_ids) -> set[str]:
    """Merge keys (same as faculty_merge_key) of Exam Credit DR assigned HODs."""
    ids = [int(x) for x in (dept_ids or []) if x]
    if not ids:
        return set()
    keys: set[str] = set()
    for sn, pk in (
        ExamCreditDrPeriod.objects.filter(department_id__in=ids, assigned_hod_id__isnull=False)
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


def default_hod_faculty(dept, period: ExamCreditDrPeriod | None = None) -> Faculty | None:
    return exam_credit_dr_assigned_hod(dept, period)


def default_hod_faculty_id(dept, period: ExamCreditDrPeriod | None = None) -> int | None:
    fac = default_hod_faculty(dept, period)
    return fac.pk if fac else None


def department_hod_faculty_choices(dept) -> list[Faculty]:
    from core.faculty_scope import faculty_queryset_for_department_listing

    return dedupe_faculties_by_short_name(list(faculty_queryset_for_department_listing(dept)))


def _departments_in_active_faculty_portal_semesters():
    from core.models import Department

    return (
        Department.objects.filter(institute_semester__faculty_portal_active=True)
        .select_related('institute_semester')
        .order_by('-institute_semester__sort_order', 'institute_semester__label', 'name')
    )


def active_semester_attributed_hod_choices(scope: dict | None = None) -> list:
    """
    Selectable attributed HODs only — departments with Exam Credit DR ``assigned_hod`` set.
    Unassigned departments are omitted (no «HOD not assigned» placeholders).
    """
    departments = list(_departments_in_active_faculty_portal_semesters())
    dept_ids = [d.pk for d in departments]
    periods = {
        p.department_id: p
        for p in ExamCreditDrPeriod.objects.filter(department_id__in=dept_ids).select_related(
            'assigned_hod'
        )
    }
    choices = []
    seen_dept_sn: set[tuple[int, str]] = set()
    for dept in departments:
        period = periods.get(dept.pk)
        fac = period.assigned_hod if period and period.assigned_hod_id else None
        if not fac:
            continue
        sn_key = faculty_merge_key(fac)
        dedupe_key = (dept.pk, sn_key)
        if dedupe_key in seen_dept_sn:
            continue
        seen_dept_sn.add(dedupe_key)
        sn = (fac.short_name or '').strip()
        choices.append(
            SimpleNamespace(
                pk=fac.pk,
                assigned=True,
                department=dept,
                department_name=dept.name,
                semester_label=getattr(getattr(dept, 'institute_semester', None), 'label', '') or '',
                hod_name=fac.full_name or '',
                short_name=sn,
                label=(
                    f'{dept.name} — {sn} — {fac.full_name}'
                    if sn
                    else f'{dept.name} — {fac.full_name}'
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
        ('refusal', 'hod_refusal_desc'),
    ):
        txt = (getattr(entry, field, None) or '').strip()
        if txt:
            parts.append(f'{label}: {txt}')
    return ' · '.join(parts) if parts else 'Faculty minus -> HOD plus'


def build_hod_attribution_for_date(
    dept,
    report_date,
    period: ExamCreditDrPeriod | None = None,
) -> tuple[dict[int, 'Decimal'], dict[int, list]]:
    from decimal import Decimal

    from core.exam_credit_dr_credits import hod_attributed_minus, values_from_entry
    from core.models import ExamCreditDrEntry

    totals: dict[int, Decimal] = {}
    sources: dict[int, list] = {}
    if not report_date or not dept:
        return totals, sources

    zero = Decimal('0')
    default_hod_id = default_hod_faculty_id(dept, period)

    def _credit_sources_for_entry(e, *, fallback_default: int | None, dept_name: str, dept_id):
        minus = hod_attributed_minus(values_from_entry(e))
        if minus <= zero:
            return
        hod_ids = entry_attributed_hod_ids(e, default_hod_id=fallback_default)
        if not hod_ids:
            return
        shares = split_credit_among(minus, len(hod_ids))
        fac = e.faculty
        reason = _attribution_reason_text(e)
        n = len(hod_ids)
        for hod_id, share in zip(hod_ids, shares):
            if share <= zero:
                continue
            totals[hod_id] = totals.get(hod_id, zero) + share
            share_reason = reason
            if n > 1:
                minus_txt = str(minus.quantize(Q, rounding=ROUND_HALF_UP))
                share_reason = (
                    f'{reason} · shared {minus_txt} ÷ {n} HODs'
                    if reason
                    else f'Shared faculty minus {minus_txt} ÷ {n} HODs'
                )
            sources.setdefault(hod_id, []).append(
                {
                    'minus': share,
                    'total_minus': minus,
                    'hod_share_count': n,
                    'reason': share_reason,
                    'faculty_short': (fac.short_name if fac else '') or '',
                    'faculty_name': (fac.full_name if fac else '') or '',
                    'department_name': dept_name,
                    'department_id': dept_id,
                }
            )

    same_qs = (
        ExamCreditDrEntry.objects.filter(department=dept, report_date=report_date)
        .select_related('faculty', 'department', 'attributed_hod')
    )
    for e in same_qs:
        _credit_sources_for_entry(
            e, fallback_default=default_hod_id, dept_name=dept.name, dept_id=dept.pk
        )

    # Cross-dept: rows that explicitly attribute to HODs (FK or multi-ids JSON).
    # Do not require the source department to be portal-active — faculty rows can live on
    # a twin/legacy division while attributed HODs are in the open semester.
    cross_qs = (
        ExamCreditDrEntry.objects.filter(report_date=report_date)
        .exclude(department=dept)
        .select_related('faculty', 'department', 'attributed_hod')
    )
    for e in cross_qs:
        # Only rows that named at least one HOD (do not invent default of other depts).
        if not entry_attributed_hod_ids(e, default_hod_id=None):
            continue
        src_dept = e.department
        _credit_sources_for_entry(
            e,
            fallback_default=None,
            dept_name=src_dept.name if src_dept else '',
            dept_id=src_dept.pk if src_dept else None,
        )

    return totals, sources


def build_hod_attribution_for_faculty_range(
    fac,
    *,
    start,
    end,
    home_dept=None,
) -> dict:
    from decimal import Decimal

    from core.exam_credit_dr_credits import hod_attributed_minus, values_from_entry
    from core.models import ExamCreditDrEntry, Faculty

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

    active_ids = set(_active_semester_department_ids())
    qs = ExamCreditDrEntry.objects.filter(
        report_date__gte=start,
        report_date__lte=end,
    ).select_related('faculty', 'department', 'attributed_hod')

    home_default_id = None
    if home_dept is not None:
        period = ExamCreditDrPeriod.objects.filter(department=home_dept).first()
        home_default_id = default_hod_faculty_id(home_dept, period)

    for e in qs:
        minus = hod_attributed_minus(values_from_entry(e))
        if minus <= zero:
            continue
        explicit_ids = entry_attributed_hod_ids(e, default_hod_id=None)
        # Portal-active depts: allow department default HOD. Legacy twin depts: only
        # when attributed HODs were explicitly selected (same rule as daily map).
        if e.department_id not in active_ids and not explicit_ids:
            continue
        default_for_row = home_default_id if (
            home_dept is not None and e.department_id == getattr(home_dept, 'pk', None)
        ) else None
        hod_ids = entry_attributed_hod_ids(e, default_hod_id=default_for_row)
        if not hod_ids:
            continue
        matched = [hid for hid in hod_ids if hid in twin_ids]
        if not matched:
            continue
        shares = split_credit_among(minus, len(hod_ids))
        share_by_id = dict(zip(hod_ids, shares))
        for hid in matched:
            share = share_by_id.get(hid, zero) or zero
            if share > zero:
                result[e.report_date] = result.get(e.report_date, zero) + share
    return result
