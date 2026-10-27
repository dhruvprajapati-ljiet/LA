"""Normalize marks from DB or spreadsheet cells for analytics and uploads."""

from __future__ import annotations

from typing import Any

# Must fit StudentMark.marks_obtained DecimalField(max_digits=6, decimal_places=2).
# Values outside this range (e.g. enrollment numbers mis-mapped as marks) crash ORM reads.
MARKS_ABS_MAX = 9999.99

# Text codes stored on StudentMark.marks_status and treated as at-risk (same as marks < cutoff).
MARK_STATUS_AB_ALIASES = frozenset({'AB', 'ABS', 'ABSENT'})
MARK_STATUS_UFM_ALIASES = frozenset({'UFM', 'U.F.M', 'U.F.M.'})
MARK_STATUS_RISK_CODES = frozenset({'AB', 'UFM'})


def _normalize_mark_status_token(raw: Any) -> str:
    if raw is None:
        return ''
    s = ''.join(str(raw).split()).upper()
    if s in MARK_STATUS_AB_ALIASES:
        return 'AB'
    if s in MARK_STATUS_UFM_ALIASES or s.replace('.', '') == 'UFM':
        return 'UFM'
    return ''


def is_marks_status_at_risk(status: Any) -> bool:
    """True when marks_status is AB / UFM (absent or unfair means)."""
    code = str(status or '').strip().upper()
    if code in MARK_STATUS_RISK_CODES:
        return True
    return _normalize_mark_status_token(status) in MARK_STATUS_RISK_CODES


def parse_marksheet_mark_cell(raw: Any) -> tuple[float | None, str]:
    """
    Parse a marksheet cell into (numeric_marks_or_None, marks_status).

    AB / ABS / ABSENT → (None, 'AB'); UFM → (None, 'UFM');
    numeric → (float, ''); blank/invalid → (None, '').
    """
    status = _normalize_mark_status_token(raw)
    if status:
        return None, status
    return normalize_student_mark(raw), ''


def format_mark_or_status(marks_obtained: Any, marks_status: Any = '') -> str | float | None:
    """Display helper: prefer AB/UFM text, else numeric mark, else None."""
    code = (str(marks_status or '').strip().upper())
    if code in MARK_STATUS_RISK_CODES:
        return code
    return normalize_student_mark(marks_obtained)


def normalize_student_mark(raw: Any):
    """
    Return a float for numeric marks, or None if absent / invalid.

    Absent: null/blank, textual AB/ABS/ABSENT/UFM, dash placeholders, or unparseable values.
    Out-of-range numbers (bigger than DecimalField allows) are treated as invalid → None.
    """
    if raw is None:
        return None
    if isinstance(raw, str):
        s = ''.join(raw.split()).upper()
        if s in ('', '-', '--') or _normalize_mark_status_token(s):
            return None
    try:
        v = float(raw)
    except (TypeError, ValueError):
        return None
    if v != v:  # NaN
        return None
    if abs(v) > MARKS_ABS_MAX:
        return None
    return v


def mark_value_out_of_range(raw: Any) -> bool:
    """True when the cell looks numeric but exceeds StudentMark DecimalField capacity."""
    if raw is None:
        return False
    if isinstance(raw, str):
        s = ''.join(raw.split()).upper()
        if s in ('', '-', '--') or _normalize_mark_status_token(s):
            return False
    try:
        v = float(raw)
    except (TypeError, ValueError):
        return False
    if v != v:
        return False
    return abs(v) > MARKS_ABS_MAX


def repair_oversized_student_marks(*, exam_phase_id=None, subject_id=None) -> int:
    """
    Clear marks_obtained that SQLite stored outside DecimalField capacity.
    Those rows make ORM get/list/update_or_create raise decimal.InvalidOperation (HTTP 500).
    Returns number of rows cleared.
    """
    from django.db import connection

    clauses = [
        'marks_obtained IS NOT NULL',
        '(CAST(marks_obtained AS REAL) > %s OR CAST(marks_obtained AS REAL) < %s)',
    ]
    params: list[Any] = [MARKS_ABS_MAX, -MARKS_ABS_MAX]
    if exam_phase_id is not None:
        clauses.append('exam_phase_id = %s')
        params.append(int(exam_phase_id))
    if subject_id is not None:
        clauses.append('subject_id = %s')
        params.append(int(subject_id))
    sql = 'UPDATE core_studentmark SET marks_obtained = NULL WHERE ' + ' AND '.join(clauses)
    with connection.cursor() as cursor:
        cursor.execute(sql, params)
        return int(cursor.rowcount or 0)
