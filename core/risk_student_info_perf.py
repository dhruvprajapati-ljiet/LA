"""Caching helpers for Risk student info filter loads."""

from __future__ import annotations

import hashlib
from datetime import date

from django.core.cache import cache

RISK_PHASE_WEEKS_TTL = 3600
RISK_ATT_ROWS_TTL = 300


def cached_student_phase_weeks_and_dates(dept, batch):
    batch_id = getattr(batch, 'pk', None) or 0
    key = f'risk_pweeks:v1:{dept.id}:{batch_id}'
    hit = cache.get(key)
    if hit is not None:
        return hit
    from core.views import _student_phase_weeks_and_dates

    val = _student_phase_weeks_and_dates(dept, batch)
    cache.set(key, val, RISK_PHASE_WEEKS_TTL)
    return val


def _att_rows_cache_key(dept_id: int, student_ids: list[int], cum_dates: set[date]) -> str:
    sid_hash = hashlib.md5(','.join(str(i) for i in sorted(student_ids)).encode()).hexdigest()[:20]
    ds_hash = hashlib.md5(','.join(sorted(d.isoformat() for d in cum_dates)).encode()).hexdigest()[:20]
    return f'risk_att_rows:v3:{dept_id}:{sid_hash}:{ds_hash}'


def cached_cumulative_attendance_risk_rows(dept, students, cum_dates: set[date]):
    if not students or not cum_dates:
        return []
    from core.risk_students_excel import _cumulative_attendance_risk_rows

    sids = [s.id for s in students]
    key = _att_rows_cache_key(dept.id, sids, cum_dates)
    hit = cache.get(key)
    if hit is not None:
        return hit
    rows = _cumulative_attendance_risk_rows(dept, students, cum_dates)
    cache.set(key, rows, RISK_ATT_ROWS_TTL)
    return rows


def _dual_att_cache_key(
    dept_id: int,
    student_ids: list[int],
    cum_dates: set[date],
    week_dates: set[date],
) -> str:
    sid_hash = hashlib.md5(','.join(str(i) for i in sorted(student_ids)).encode()).hexdigest()[:16]
    c_hash = hashlib.md5(','.join(sorted(d.isoformat() for d in cum_dates)).encode()).hexdigest()[:16]
    w_hash = hashlib.md5(','.join(sorted(d.isoformat() for d in week_dates)).encode()).hexdigest()[:16]
    return f'risk_dual_att:v3:{dept_id}:{sid_hash}:{c_hash}:{w_hash}'


def cached_dual_attendance_risk_rows(
    dept,
    students,
    cum_dates: set[date],
    week_only_dates: set[date],
):
    if not students or not cum_dates:
        return []
    from core.risk_students_excel import dual_attendance_risk_rows

    sids = [s.id for s in students]
    key = _dual_att_cache_key(dept.id, sids, cum_dates, week_only_dates)
    hit = cache.get(key)
    if hit is not None:
        return hit
    rows = dual_attendance_risk_rows(dept, students, cum_dates, week_only_dates)
    cache.set(key, rows, RISK_ATT_ROWS_TTL)
    return rows
