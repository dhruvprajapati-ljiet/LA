"""Sub-unit (dept_exam_child) scope for supervision: division codes + hub vs department phases."""
from __future__ import annotations

import re

from django.db.models import Q

from core.models import DepartmentExamProfile, SupervisionExamPhase


def canonical_division_code(raw) -> str:
    """Normalize stream/cell text to a stable form (e.g. SY1, sy_1 → SY_1)."""
    if raw is None:
        return ''
    s = str(raw).strip().upper().replace(' ', '_')
    s = re.sub(r'_+', '_', s).strip('_')
    compact = s.replace('_', '')
    m = re.match(r'^([A-Z]{1,10})(\d+)$', compact)
    if m:
        return f'{m.group(1)}_{m.group(2)}'
    return s


def division_code_variants(code: str) -> list[str]:
    """All strings that should match the same division as sub-unit code or sheet cell (SY1 ⇄ SY_1)."""
    if not (code or '').strip():
        return []
    c0 = canonical_division_code(code)
    compact = c0.replace('_', '')
    out = {c0, compact}
    m = re.match(r'^([A-Z]{1,10})_?(\d+)$', compact)
    if m:
        pref, num = m.group(1), m.group(2)
        out.add(f'{pref}_{num}')
        out.add(f'{pref}{num}')
    return sorted({x for x in out if x})


def division_codes_equivalent(a: str, b: str) -> bool:
    return bool(set(division_code_variants(a)) & set(division_code_variants(b)))


def department_name_matches_division(dept_name: str, code: str) -> bool:
    """Match attendance dept names like SY_1(ODD 2026) to sub-unit / sheet codes (SY_1, SY1)."""
    if not (dept_name or '').strip() or not (code or '').strip():
        return False
    if division_codes_equivalent(dept_name, code):
        return True
    head = str(dept_name).split('(')[0].strip()
    return bool(head) and division_codes_equivalent(head, code)


def department_stream_key(name: str) -> str:
    """Stable stream token: SY_1(ODD 2026) and SY_1 both become SY_1."""
    head = str(name or '').split('(')[0].strip()
    return canonical_division_code(head) or head.upper().replace(' ', '_')


def division_code_match_q(subunit_or_cell_code: str) -> Q:
    variants = division_code_variants(subunit_or_cell_code)
    if not variants:
        return Q(pk__in=[])
    q = Q(division_code__iexact=variants[0])
    for v in variants[1:]:
        q |= Q(division_code__iexact=v)
    return q


def hub_user_id_for_subunit_parent(parent_prof: DepartmentExamProfile | None) -> int | None:
    """Hub user id whose institute-wide phases this sub-unit should see."""
    if not parent_prof:
        return None
    if parent_prof.is_hub_coordinator or not parent_prof.department_id:
        return parent_prof.user_id
    if parent_prof.invited_by_id:
        return parent_prof.invited_by_id
    return None


def subunit_supervision_duty_filter_q(prof: DepartmentExamProfile) -> Q:
    """SupervisionDuty queryset filter: correct division + department phases and/or parent hub phases."""
    code = (prof.subunit_code or '').strip().upper()
    div_q = division_code_match_q(code)
    parent_prof = prof.parent
    parts: list[Q] = []
    if prof.department_id:
        parts.append(Q(phase__department_id=prof.department_id) & div_q)
    hub_uid = hub_user_id_for_subunit_parent(parent_prof)
    if hub_uid and parent_prof and parent_prof.institute_semester_id:
        parts.append(
            Q(phase__hub_coordinator_id=hub_uid)
            & Q(phase__institute_semester_id=parent_prof.institute_semester_id)
            & div_q
        )
    if not parts:
        return Q(pk__in=[])
    out = parts[0]
    for p in parts[1:]:
        out |= p
    return out


def phases_for_subunit_prof(prof: DepartmentExamProfile):
    """Phase picker rows visible to this sub-unit (dept-local + hub phases)."""
    parent_prof = prof.parent
    parts: list[Q] = []
    if prof.department_id:
        parts.append(Q(department_id=prof.department_id))
    hub_uid = hub_user_id_for_subunit_parent(parent_prof)
    if hub_uid and parent_prof and parent_prof.institute_semester_id:
        parts.append(
            Q(hub_coordinator_id=hub_uid)
            & Q(institute_semester_id=parent_prof.institute_semester_id)
        )
    if not parts:
        return SupervisionExamPhase.objects.none()
    out = parts[0]
    for p in parts[1:]:
        out |= p
    return SupervisionExamPhase.objects.filter(out).order_by('name')


def duty_visible_to_subunit(prof: DepartmentExamProfile, duty) -> bool:
    from core.models import SupervisionDuty

    if not isinstance(duty, SupervisionDuty):
        return False
    if not division_codes_equivalent(prof.subunit_code or '', duty.division_code or ''):
        return False
    hub_uid = hub_user_id_for_subunit_parent(prof.parent)
    parent_prof = prof.parent
    if (
        hub_uid
        and duty.phase.hub_coordinator_id == hub_uid
        and parent_prof
        and duty.phase.institute_semester_id == parent_prof.institute_semester_id
    ):
        return True
    if prof.department_id and duty.phase.department_id == prof.department_id:
        return True
    return False


def group_supervision_duties_by_date(duties: list) -> list[dict]:
    """Group duty rows by date, then time slot, with open/done counts."""
    from collections import OrderedDict

    from core.models import SupervisionDuty

    by_date: OrderedDict = OrderedDict()
    for d in duties:
        key = d.supervision_date
        if key not in by_date:
            by_date[key] = []
        by_date[key].append(d)
    groups = []
    for date, items in by_date.items():
        open_n = sum(1 for d in items if d.completion_status != SupervisionDuty.COMPLETED)
        done_n = len(items) - open_n
        proxy_n = sum(1 for d in items if d.is_proxy)
        slots: OrderedDict = OrderedDict()
        for d in items:
            sk = (d.time_slot or '').strip() or '—'
            slots.setdefault(sk, []).append(d)
        groups.append(
            {
                'date': date,
                'anchor': f'date-{date.isoformat()}' if date else 'date-unknown',
                'duties': items,
                'slots': [{'time': t, 'duties': rows} for t, rows in slots.items()],
                'total': len(items),
                'open': open_n,
                'done': done_n,
                'proxy_n': proxy_n,
            }
        )
    return groups


def subunit_duty_date_list(prof: DepartmentExamProfile) -> list:
    """Distinct supervision dates for sidebar jump links."""
    from core.models import SupervisionDuty

    if not prof:
        return []
    return list(
        SupervisionDuty.objects.filter(subunit_supervision_duty_filter_q(prof))
        .order_by('supervision_date')
        .values_list('supervision_date', flat=True)
        .distinct()
    )
