"""Exam Credit DR leaderboard — cumulative totals, one row per faculty (short_name)."""
from __future__ import annotations

from collections import defaultdict
from decimal import Decimal

from core.exam_credit_dr_credits import breakdown_from_values, hod_attributed_minus, values_from_entry
from core.exam_credit_dr_faculty import faculty_merge_key, pick_faculty_rep
from core.exam_credit_dr_hod import default_hod_faculty_id
from core.models import ExamCreditDrEntry, ExamCreditDrPeriod, Faculty

ZERO = Decimal('0')

CAT_KEYS = (
    'theory',
    'practical',
    'faculty_credit',
    'hod_credit',
    'total',
)

SECTION_SPEC = (
    ('theory', 'Theory', 'theory'),
    ('practical', 'Practical', 'practical'),
    ('faculty_credit', 'Faculty credit', 'fac'),
    ('minus_credit', 'Minus credit', 'minus'),
    ('hod_credit', 'HOD net', 'hod'),
)


def _sections_for_row(r: dict) -> list[dict]:
    own_total = (r.get('faculty_credit', ZERO) or ZERO) + (r.get('hod_credit', ZERO) or ZERO)
    items = []
    for key, label, theme in SECTION_SPEC:
        items.append({'key': key, 'label': label, 'value': r.get(key, ZERO) or ZERO, 'theme': theme})
    items.append(
        {
            'key': 'own_total',
            'label': 'Total as faculty',
            'value': own_total,
            'theme': 'own',
        }
    )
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
            'label': 'Final total Exam credit',
            'value': r.get('total', ZERO) or ZERO,
            'theme': 'total',
        }
    )
    return items


def can_access_exam_credit_dr_leaderboard(request) -> bool:
    """Super admin / semester portal admin only — not HOD."""
    if not getattr(request, 'user', None) or not request.user.is_authenticated:
        return False
    if request.user.is_superuser or request.user.is_staff:
        return True
    from core.semester_scope import is_full_institute_super_admin, is_semester_super_admin

    if is_full_institute_super_admin(request) or is_semester_super_admin(request):
        return True
    return False


def active_leaderboard_semesters():
    from core.models import InstituteSemester

    return list(
        InstituteSemester.objects.filter(faculty_portal_active=True).order_by(
            '-sort_order', '-pk'
        )
    )


def departments_for_leaderboard(*, semester=None, department_id: int | None = None) -> list:
    from core.models import Department
    from core.semester_scope import departments_for_institute_semester

    if department_id:
        qs = Department.objects.filter(pk=department_id).select_related('institute_semester')
        if semester:
            qs = qs.filter(institute_semester=semester)
        else:
            qs = qs.filter(institute_semester__faculty_portal_active=True)
        return list(qs)

    if semester:
        return list(departments_for_institute_semester(semester).select_related('institute_semester'))

    return list(
        Department.objects.filter(institute_semester__faculty_portal_active=True)
        .select_related('institute_semester')
        .order_by('-institute_semester__sort_order', 'name')
    )


def faculties_raw_for_departments(departments: list) -> list:
    from core.faculty_scope import faculty_queryset_for_department_listing

    out = []
    for d in departments:
        out.extend(
            list(
                faculty_queryset_for_department_listing(d).select_related(
                    'department__institute_semester'
                )
            )
        )
    return out


def build_exam_credit_dr_leaderboard(*, departments: list, faculties_raw: list) -> dict:
    """
    Cumulative Exam Credit totals for leaderboard.
    Same person (short_name) across departments / semesters appears once.
    Total = own faculty+HOD section credits + HOD-positive attributed to them.
    """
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
        for p in ExamCreditDrPeriod.objects.filter(department_id__in=dept_ids)
    }
    hod_by_dept = {
        did: default_hod_faculty_id(
            next((d for d in departments if d.pk == did), None),
            periods.get(did),
        )
        for did in dept_ids
    }

    # Group all faculty rows by short_name
    groups: dict[str, list] = defaultdict(list)
    for f in faculties_raw:
        groups[faculty_merge_key(f)].append(f)

    # Representative + all twin pks per merge key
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

    # Buckets start at zero for every unique person (even with no entries)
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
            'minus_credit': ZERO,
            'theory': ZERO,
            'practical': ZERO,
            'faculty_credit': ZERO,
            'hod_credit': ZERO,
            'total': ZERO,
        }

    entries = list(
        ExamCreditDrEntry.objects.filter(department_id__in=dept_ids)
        .select_related('faculty', 'department', 'attributed_hod', 'department__institute_semester')
        .order_by('report_date')
    )

    # Attribution: faculty minus → equal plus shares on selected HOD(s)
    from core.exam_credit_dr_hod import entry_attributed_hod_ids, split_credit_among

    attr_by_key: dict[str, Decimal] = defaultdict(lambda: ZERO)
    for e in entries:
        vals = values_from_entry(e)
        minus = hod_attributed_minus(vals)
        if minus <= ZERO:
            continue
        hod_ids = entry_attributed_hod_ids(
            e, default_hod_id=hod_by_dept.get(e.department_id)
        )
        if not hod_ids:
            continue
        shares = split_credit_among(minus, len(hod_ids))
        for hid, share in zip(hod_ids, shares):
            if share <= ZERO:
                continue
            key = pk_to_key.get(hid)
            if key is None:
                hod = e.attributed_hod if e.attributed_hod_id == hid else None
                if hod is None:
                    hod = Faculty.objects.filter(pk=hid).only('pk', 'short_name').first()
                if hod:
                    key = faculty_merge_key(hod)
            if key and key in buckets:
                attr_by_key[key] += share

    entry_count = 0
    seen_day: set[tuple[str, object]] = set()
    for e in entries:
        key = pk_to_key.get(e.faculty_id)
        if not key or key not in buckets:
            # Entry faculty not in listing — still try merge by short_name
            fac = e.faculty
            if not fac:
                continue
            key = faculty_merge_key(fac)
            if key not in buckets:
                continue
        vals = values_from_entry(e)
        bd = breakdown_from_values(vals)
        b = buckets[key]
        b['theory'] += bd.get('theory', ZERO)
        b['practical'] += bd.get('practical', ZERO)
        b['faculty_credit'] += bd.get('faculty_credit', ZERO)
        b['hod_credit'] += bd.get('hod_credit', ZERO)
        b['total'] += bd.get('total', ZERO)
        penalty = hod_attributed_minus(vals)
        if penalty > ZERO:
            b['minus_credit'] -= penalty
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

    grand_total = sum((r['total'] for r in ranking), ZERO)
    grand_faculty = sum((r['faculty_credit'] for r in ranking), ZERO)
    grand_hod = sum((r['hod_credit'] for r in ranking), ZERO)
    grand_attr = sum((r['hod_attributed_plus'] for r in ranking), ZERO)

    return {
        'ranking': ranking,
        'faculty_count': len(ranking),
        'entry_count': entry_count,
        'grand_total': grand_total,
        'grand_faculty': grand_faculty,
        'grand_hod': grand_hod,
        'grand_attr': grand_attr,
    }
