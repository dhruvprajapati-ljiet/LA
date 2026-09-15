"""Date-range Non-teaching DR analytics for faculty / HOD / semester / super admin."""
from __future__ import annotations

from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal

from core.models import Faculty, NonTeachingDrEntry, NonTeachingDrPeriod
from core.nt_dr_credits import breakdown_from_values, hod_attributed_minus, values_from_entry
from core.nt_dr_faculty import faculty_merge_key
from core.nt_dr_hod import _active_semester_department_ids, default_hod_faculty_id

ZERO = Decimal('0')
CAT_KEYS = (
    'load',
    'parent',
    'followup',
    'followup_pr',
    'sif',
    'ewh',
    'aoa',
    'once_sem',
    'extra_activity',
    'hod_credit',
    'faculty_credit',
    'total',
)


def _z() -> dict[str, Decimal]:
    return {k: ZERO for k in CAT_KEYS}


def _add(dst: dict[str, Decimal], src: dict[str, Decimal]) -> None:
    for k in CAT_KEYS:
        dst[k] = dst.get(k, ZERO) + src.get(k, ZERO)


def resolve_range(request, *, period_start: date | None, period_end: date | None, today: date) -> tuple[date, date, str]:
    """Return (start, end, preset). Default: period start through today (capped to period end)."""
    preset = (request.GET.get('range') or 'upto').strip().lower()
    custom_from = _parse(request.GET.get('from'))
    custom_to = _parse(request.GET.get('to'))

    start_bound = period_start or (today - timedelta(days=30))
    end_bound = period_end or today

    if custom_from and custom_to:
        start, end, preset = custom_from, custom_to, 'custom'
    elif preset == 'week':
        start, end = today - timedelta(days=6), today
    elif preset == 'month':
        start, end = today - timedelta(days=29), today
    elif preset == 'period' and period_start and period_end:
        start, end = period_start, period_end
    else:
        preset = 'upto'
        start, end = start_bound, min(today, end_bound)

    if end < start:
        start, end = end, start
    if period_start and start < period_start:
        start = period_start
    if period_end and end > period_end:
        end = period_end
    return start, end, preset


def _parse(raw: str | None):
    from datetime import datetime

    raw = (raw or '').strip()
    if not raw:
        return None
    try:
        return datetime.strptime(raw, '%Y-%m-%d').date()
    except ValueError:
        return None


def build_nt_dr_analytics(
    *,
    departments: list,
    faculties: list,
    start: date,
    end: date,
    selected_faculty_id: int | None,
) -> dict:
    dept_ids = [d.pk for d in departments]
    fac_by_id = {f.pk: f for f in faculties}
    allowed_ids = set(fac_by_id)

    periods = {
        p.department_id: p
        for p in NonTeachingDrPeriod.objects.filter(department_id__in=dept_ids)
    }
    hod_by_dept = {
        did: default_hod_faculty_id(
            next((d for d in departments if d.pk == did), None),
            periods.get(did),
        )
        for did in dept_ids
    }

    qs = (
        NonTeachingDrEntry.objects.filter(
            department_id__in=dept_ids,
            report_date__gte=start,
            report_date__lte=end,
        )
        .select_related('faculty', 'department', 'attributed_hod')
        .order_by('report_date', 'faculty__full_name')
    )

    # Also pull explicit cross-department attributions into scoped HODs
    # (e.g. FY2 minus attributed to FY1 HOD while analytics is scoped to FY1).
    active_ids = _active_semester_department_ids()
    cross_qs = NonTeachingDrEntry.objects.filter(
        report_date__gte=start,
        report_date__lte=end,
        attributed_hod_id__isnull=False,
    ).exclude(department_id__in=dept_ids).select_related('faculty', 'department', 'attributed_hod')
    if active_ids:
        cross_qs = cross_qs.filter(department_id__in=active_ids)

    attr: dict[tuple[int, date], Decimal] = defaultdict(lambda: ZERO)
    attr_total: dict[int, Decimal] = defaultdict(lambda: ZERO)
    entries = list(qs)
    bd_by_entry: dict[int, dict] = {}

    # Map short_name → faculty ids in the analytics faculty list (for matching cross-dept HOD)
    sn_to_fac_ids: dict[str, set[int]] = defaultdict(set)
    for f in faculties:
        sn_to_fac_ids[faculty_merge_key(f)].add(f.pk)
    hid_sn_cache: dict[int, str] = {}
    missing_hids: set[int] = set()

    def _credit_to_scoped_hods(hid: int, report_date: date, minus: Decimal) -> None:
        if hid in allowed_ids:
            attr[(hid, report_date)] += minus
            attr_total[hid] += minus
            return
        sn = hid_sn_cache.get(hid)
        if sn is None:
            missing_hids.add(hid)
            return
        for fid in sn_to_fac_ids.get(sn) or ():
            attr[(fid, report_date)] += minus
            attr_total[fid] += minus

    # Preload short names for attributed HODs that are outside the faculty list
    pending_cross = list(cross_qs)
    pending_entries = list(entries)
    need_ids = set()
    for e in pending_entries:
        hid = e.attributed_hod_id or hod_by_dept.get(e.department_id)
        if hid and hid not in allowed_ids:
            need_ids.add(hid)
    for e in pending_cross:
        if e.attributed_hod_id and e.attributed_hod_id not in allowed_ids:
            need_ids.add(e.attributed_hod_id)
    if need_ids:
        for f in Faculty.objects.filter(pk__in=need_ids).only('pk', 'short_name'):
            hid_sn_cache[f.pk] = faculty_merge_key(f)

    for e in pending_entries:
        vals = values_from_entry(e)
        bd = breakdown_from_values(vals)
        bd_by_entry[e.pk] = bd
        minus = hod_attributed_minus(vals)
        if minus <= 0:
            continue
        hid = e.attributed_hod_id or hod_by_dept.get(e.department_id)
        if not hid:
            continue
        _credit_to_scoped_hods(hid, e.report_date, minus)

    for e in pending_cross:
        minus = hod_attributed_minus(values_from_entry(e))
        if minus <= 0:
            continue
        hid = e.attributed_hod_id
        if not hid:
            continue
        _credit_to_scoped_hods(hid, e.report_date, minus)

    fac_totals: dict[int, dict] = {}
    for f in faculties:
        if selected_faculty_id and f.pk != selected_faculty_id:
            continue
        fac_totals[f.pk] = {
            'faculty': f,
            'department': getattr(f, 'department', None),
            'days': 0,
            'hod_attributed_plus': ZERO,
            **_z(),
        }

    day_rows: list[dict] = []
    seen_days: set[tuple[int, date]] = set()
    cat_totals = _z()
    grand_attr = ZERO

    def ensure_fac(fid: int):
        if fid in fac_totals:
            return fac_totals[fid]
        if selected_faculty_id and fid != selected_faculty_id:
            return None
        f = fac_by_id.get(fid)
        if not f:
            return None
        fac_totals[fid] = {
            'faculty': f,
            'department': getattr(f, 'department', None),
            'days': 0,
            'hod_attributed_plus': ZERO,
            **_z(),
        }
        return fac_totals[fid]

    for e in entries:
        if selected_faculty_id and e.faculty_id != selected_faculty_id:
            continue
        if e.faculty_id not in allowed_ids:
            continue
        bucket = ensure_fac(e.faculty_id)
        if not bucket:
            continue
        bd = bd_by_entry[e.pk]
        plus = attr.get((e.faculty_id, e.report_date), ZERO)
        total = bd['total'] + plus
        bucket['days'] += 1
        bucket['hod_attributed_plus'] += plus
        _add(bucket, bd)
        bucket['total'] = bucket.get('total', ZERO) + plus
        _add(cat_totals, bd)
        cat_totals['total'] = cat_totals.get('total', ZERO) + plus
        grand_attr += plus
        seen_days.add((e.faculty_id, e.report_date))
        day_rows.append(
            {
                'date': e.report_date,
                'faculty': e.faculty,
                'department': e.department,
                'entry': e,
                'bd': bd,
                'hod_attributed_plus': plus,
                'total_with_hod': total,
            }
        )

    # Days where HOD received attributed plus but had no own entry
    for (fid, d), plus in attr.items():
        if plus <= 0 or (fid, d) in seen_days:
            continue
        if selected_faculty_id and fid != selected_faculty_id:
            continue
        if fid not in allowed_ids:
            continue
        bucket = ensure_fac(fid)
        if not bucket:
            continue
        empty = breakdown_from_values({})
        bucket['days'] += 1
        bucket['hod_attributed_plus'] += plus
        bucket['total'] = bucket.get('total', ZERO) + plus
        cat_totals['total'] = cat_totals.get('total', ZERO) + plus
        grand_attr += plus
        f = fac_by_id.get(fid)
        day_rows.append(
            {
                'date': d,
                'faculty': f,
                'department': getattr(f, 'department', None),
                'entry': None,
                'bd': empty,
                'hod_attributed_plus': plus,
                'total_with_hod': plus,
            }
        )

    ranking = sorted(
        fac_totals.values(),
        key=lambda r: (
            -(r.get('total', ZERO) or ZERO),
            ((getattr(r.get('faculty'), 'full_name', None) or '')).lower(),
            getattr(r.get('faculty'), 'pk', 0) or 0,
        ),
    )
    day_rows.sort(
        key=lambda r: (
            r['date'] or date.min,
            ((getattr(r.get('faculty'), 'full_name', None) or '')).lower(),
            getattr(r.get('faculty'), 'pk', 0) or 0,
        ),
        reverse=True,
    )

    max_day = max((r['total_with_hod'] for r in day_rows), default=ZERO) or Decimal('1')
    max_fac = max((r.get('total', ZERO) for r in ranking), default=ZERO) or Decimal('1')

    cat_items = [
        ('Load', cat_totals['load'], 'load'),
        ('Parent', cat_totals['parent'], 'parent'),
        ('Follow up', cat_totals['followup'], 'follow'),
        ('Poor result FU', cat_totals['followup_pr'], 'follow'),
        ('SIF', cat_totals['sif'], 'sif'),
        ('Stay back', cat_totals['ewh'], 'ewh'),
        ('Other act.', cat_totals['aoa'], 'aoa'),
        ('Once in sem.', cat_totals['once_sem'], 'once-sem'),
        ('Extra act.', cat_totals['extra_activity'], 'extra-act'),
        ('HOD net', cat_totals['hod_credit'], 'hod'),
        ('HOD name +', grand_attr, 'total'),
    ]
    cat_max = max((abs(v) for _, v, _ in cat_items), default=ZERO) or Decimal('1')

    days_span = (end - start).days + 1
    filled_dates = {r['date'] for r in day_rows}

    return {
        'start': start,
        'end': end,
        'days_span': days_span,
        'days_with_data': len(filled_dates),
        'entry_count': len(day_rows),
        'faculty_count': len(ranking),
        'cat_totals': cat_totals,
        'grand_attr': grand_attr,
        'grand_total': cat_totals.get('total', ZERO),
        'faculty_part': cat_totals.get('faculty_credit', ZERO),
        'hod_part': cat_totals.get('hod_credit', ZERO),
        'cat_items': [
            {
                'label': lab,
                'value': val,
                'theme': th,
                'pct': float(min(100, abs(val) / cat_max * 100)),
            }
            for lab, val, th in cat_items
        ],
        'ranking': [
            {**r, 'pct': float(min(100, (r.get('total', ZERO) / max_fac) * 100))}
            for r in ranking
        ],
        'day_rows': [
            {**r, 'pct': float(min(100, (r['total_with_hod'] / max_day) * 100))}
            for r in day_rows
        ],
    }
