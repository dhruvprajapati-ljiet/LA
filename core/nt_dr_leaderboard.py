"""NT DR leaderboard — cumulative totals, one row per faculty (short_name)."""
from __future__ import annotations

from collections import defaultdict
from decimal import Decimal

from core.exam_credit_dr_leaderboard import (
    active_leaderboard_semesters,
    can_access_exam_credit_dr_leaderboard as can_access_nt_dr_leaderboard,
    departments_for_leaderboard,
    faculties_raw_for_departments,
)
from core.models import Faculty, NonTeachingDrEntry, NonTeachingDrPeriod
from core.nt_dr_credits import breakdown_from_values, hod_attributed_minus, values_from_entry
from core.nt_dr_faculty import faculty_merge_key, pick_faculty_rep
from core.nt_dr_hod import default_hod_faculty_id

ZERO = Decimal('0')

SECTION_SPEC = (
    ('load', 'Load adjustment', 'load'),
    ('parent', 'Parent interaction', 'parent'),
    ('followup', 'Less att. follow-up', 'follow'),
    ('followup_pr', 'Poor result follow-up', 'follow'),
    ('sif', 'SIF', 'sif'),
    ('ewh', 'Stay back / EWH', 'ewh'),
    ('aoa', 'Any other activity', 'aoa'),
    ('once_sem', 'Once in semester', 'once-sem'),
    ('extra_activity', 'Extra activity', 'extra-act'),
    ('faculty_credit', 'Faculty credit', 'fac'),
    ('hod_credit', 'HOD net', 'hod'),
)


def _sections_for_row(r: dict) -> list[dict]:
    items = []
    for key, label, theme in SECTION_SPEC:
        items.append({'key': key, 'label': label, 'value': r.get(key, ZERO) or ZERO, 'theme': theme})
    items.append(
        {
            'key': 'hod_attributed_plus',
            'label': 'HOD positive',
            'value': r.get('hod_attributed_plus', ZERO) or ZERO,
            'theme': 'plus',
        }
    )
    items.append(
        {
            'key': 'total',
            'label': 'Total NT credit',
            'value': r.get('total', ZERO) or ZERO,
            'theme': 'total',
        }
    )
    return items


def build_nt_dr_leaderboard(*, departments: list, faculties_raw: list) -> dict:
    if not departments:
        return {
            'ranking': [],
            'faculty_count': 0,
            'entry_count': 0,
            'grand_total': ZERO,
            'grand_faculty': ZERO,
            'grand_hod': ZERO,
            'grand_attr': ZERO,
        }

    dept_ids = [d.pk for d in departments]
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

    groups: dict[str, list] = defaultdict(list)
    for f in faculties_raw:
        groups[faculty_merge_key(f)].append(f)

    reps: dict[str, object] = {}
    twin_ids: dict[str, set[int]] = {}
    pk_to_key: dict[int, str] = {}
    for key, cands in groups.items():
        rep = pick_faculty_rep(cands)
        reps[key] = rep
        ids = {c.pk for c in cands}
        twin_ids[key] = ids
        for i in ids:
            pk_to_key[i] = key

    buckets: dict[str, dict] = {}
    for key, rep in reps.items():
        depts_seen: dict[int, object] = {}
        sem_labels: list[str] = []
        sem_seen: set[str] = set()
        for c in groups[key]:
            d = getattr(c, 'department', None)
            if d is not None and d.pk not in depts_seen:
                depts_seen[d.pk] = d
            sem = getattr(d, 'institute_semester', None) if d is not None else None
            lab = (getattr(sem, 'label', None) or '').strip() if sem else ''
            if lab and lab not in sem_seen:
                sem_seen.add(lab)
                sem_labels.append(lab)
        depts_for = sorted(depts_seen.values(), key=lambda d: d.name)
        buckets[key] = {
            'faculty': rep,
            'department': getattr(rep, 'department', None),
            'departments': depts_for,
            'department_names': ', '.join(d.name for d in depts_for),
            'semester_labels': ', '.join(sem_labels),
            'days': 0,
            'entry_count': 0,
            'hod_attributed_plus': ZERO,
            'load': ZERO,
            'parent': ZERO,
            'followup': ZERO,
            'followup_pr': ZERO,
            'sif': ZERO,
            'ewh': ZERO,
            'aoa': ZERO,
            'once_sem': ZERO,
            'extra_activity': ZERO,
            'faculty_credit': ZERO,
            'hod_credit': ZERO,
            'total': ZERO,
        }

    entries = list(
        NonTeachingDrEntry.objects.filter(department_id__in=dept_ids)
        .select_related('faculty', 'department', 'attributed_hod', 'department__institute_semester')
        .order_by('report_date')
    )

    attr_by_key: dict[str, Decimal] = defaultdict(lambda: ZERO)
    for e in entries:
        vals = values_from_entry(e)
        minus = hod_attributed_minus(vals)
        if minus <= ZERO:
            continue
        hid = e.attributed_hod_id or hod_by_dept.get(e.department_id)
        if not hid:
            continue
        key = pk_to_key.get(hid)
        if key is None:
            hod = e.attributed_hod
            if hod is None and hid:
                hod = Faculty.objects.filter(pk=hid).only('pk', 'short_name').first()
            if hod:
                key = faculty_merge_key(hod)
        if key and key in buckets:
            attr_by_key[key] += minus

    entry_count = 0
    seen_day: set[tuple[str, object]] = set()
    cat_keys = (
        'load',
        'parent',
        'followup',
        'followup_pr',
        'sif',
        'ewh',
        'aoa',
        'once_sem',
        'extra_activity',
        'faculty_credit',
        'hod_credit',
        'total',
    )
    for e in entries:
        key = pk_to_key.get(e.faculty_id)
        if not key or key not in buckets:
            fac = e.faculty
            if not fac:
                continue
            key = faculty_merge_key(fac)
            if key not in buckets:
                continue
        bd = breakdown_from_values(values_from_entry(e))
        b = buckets[key]
        for k in cat_keys:
            b[k] += bd.get(k, ZERO) or ZERO
        b['entry_count'] += 1
        entry_count += 1
        day_key = (key, e.report_date)
        if day_key not in seen_day:
            seen_day.add(day_key)
            b['days'] += 1

    for key, plus in attr_by_key.items():
        if key not in buckets:
            continue
        buckets[key]['hod_attributed_plus'] = plus
        buckets[key]['total'] += plus

    ranking = sorted(
        buckets.values(),
        key=lambda r: (
            -(r.get('total') or ZERO),
            ((getattr(r.get('faculty'), 'full_name', None) or '')).lower(),
            getattr(r.get('faculty'), 'pk', 0) or 0,
        ),
    )
    max_fac = max((r.get('total', ZERO) for r in ranking), default=ZERO) or Decimal('1')
    for r in ranking:
        r['pct'] = float(min(100, (r.get('total', ZERO) / max_fac) * 100))
        r['sections'] = _sections_for_row(r)

    return {
        'ranking': ranking,
        'faculty_count': len(ranking),
        'entry_count': entry_count,
        'grand_total': sum((r['total'] for r in ranking), ZERO),
        'grand_faculty': sum((r['faculty_credit'] for r in ranking), ZERO),
        'grand_hod': sum((r['hod_credit'] for r in ranking), ZERO),
        'grand_attr': sum((r['hod_attributed_plus'] for r in ranking), ZERO),
    }


__all__ = [
    'active_leaderboard_semesters',
    'build_nt_dr_leaderboard',
    'can_access_nt_dr_leaderboard',
    'departments_for_leaderboard',
    'faculties_raw_for_departments',
]
