"""
Bulk import for SIF "Phone Call for Less Attendance" pages (18–25).

Reads week-wise attendance call workbooks where each sheet is typically named
"WEEK n" and maps rows to SIF phone-call columns by enrollment.
"""
from __future__ import annotations

import re
from collections import OrderedDict
from datetime import date, datetime, time, timedelta
from typing import Any

from core.sif_d2d_excel_import import normalize_enrollment, normalize_header


LESS_ATTENDANCE_SECTION_KEYS: tuple[str, ...] = (
    '23_18_phone_call_for_less_attd1_d',
    '24_19_phone_call_for_less_attd2_u',
    '25_20_phone_call_for_less_attd3_d',
    '26_21_phone_call_for_less_attd4_u',
    '27_22_phone_call_for_less_attd5_d',
    '28_23_phone_call_for_less_attd6_u',
    '29_24_phone_call_for_less_attd_d',
    '30_25_phone_call_for_less_attd_u',
)

LESS_ATTENDANCE_SEM_CHOICES: list[tuple[str, str]] = [
    ('sem_1', 'Sem-I'),
    ('sem_2', 'Sem-II'),
    ('sem_3', 'Sem-III'),
    ('sem_4', 'Sem-IV'),
    ('sem_5', 'Sem-V'),
    ('sem_6', 'Sem-VI'),
    ('sem_7', 'Sem-VII'),
    ('sem_8', 'Sem-VIII'),
]

_SEM_ROMAN = {1: 'I', 2: 'II', 3: 'III', 4: 'IV', 5: 'V', 6: 'VI', 7: 'VII', 8: 'VIII'}
_ROMAN_TO_INT = {v: k for k, v in _SEM_ROMAN.items()}


def less_semester_index(sem_choice: str) -> int | None:
    m = re.match(r'^sem_(\d+)$', (sem_choice or '').strip().lower())
    if not m:
        return None
    n = int(m.group(1))
    return n if 1 <= n <= 8 else None


def less_semester_choice_to_roman(sem_choice: str) -> str:
    n = less_semester_index(sem_choice)
    if not n:
        return ''
    return _SEM_ROMAN.get(n, '')


def _fmt_date(val: Any) -> str:
    if val is None:
        return ''
    if isinstance(val, datetime):
        return val.strftime('%d-%m-%Y')
    if isinstance(val, date):
        return val.strftime('%d-%m-%Y')
    s = str(val).strip()
    if not s:
        return ''
    s = re.sub(r'\s+', ' ', s)
    for fmt in (
        '%d-%m-%Y',
        '%d/%m/%Y',
        '%d-%m-%y',
        '%d/%m/%y',
        '%Y-%m-%d',
        '%Y/%m/%d',
        '%d-%b-%Y',
        '%d-%B-%Y',
    ):
        try:
            d = datetime.strptime(s, fmt)
            return d.strftime('%d-%m-%Y')
        except ValueError:
            pass
    # openpyxl sometimes yields datetime-like text: "2025-06-10 00:00:00"
    m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if m:
        y, mo, da = (int(m.group(1)), int(m.group(2)), int(m.group(3)))
        try:
            return date(y, mo, da).strftime('%d-%m-%Y')
        except ValueError:
            return s
    return s


def _fmt_time_rounded_minutes(val: Any) -> str:
    if val is None:
        return ''
    if isinstance(val, datetime):
        t = val.time()
    elif isinstance(val, time):
        t = val
    else:
        t = None
    if t is not None:
        dt = datetime.combine(date.today(), t)
        if t.second or t.microsecond:
            dt += timedelta(minutes=1)
        return dt.strftime('%H:%M')

    s = str(val).strip().lower()
    if not s:
        return ''
    s = s.replace('a.m.', 'am').replace('p.m.', 'pm').replace('a.m', 'am').replace('p.m', 'pm')
    s = s.replace(' ', '')
    s = re.sub(r'[.]{2,}', ':', s)
    s = re.sub(r':{2,}', ':', s)
    s = s.replace('.', ':')
    m = re.match(r'^(\d{1,2})(?::(\d{1,2}))?(?::(\d{1,2}))?(am|pm)?$', s)
    if not m:
        return str(val).strip()
    hh = int(m.group(1))
    mm = int(m.group(2) or 0)
    ss = int(m.group(3) or 0)
    ampm = m.group(4)
    if ampm:
        if hh == 12:
            hh = 0
        if ampm == 'pm':
            hh += 12
    hh = hh % 24
    mm = min(max(mm, 0), 59)
    ss = min(max(ss, 0), 59)
    dt = datetime.combine(date.today(), time(hh, mm, ss))
    if ss > 0:
        dt += timedelta(minutes=1)
    return dt.strftime('%H:%M')


def _fmt_overall_percent(val: Any) -> str:
    if val is None:
        return ''
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        s = f'{float(val):.2f}'
        s = s.rstrip('0').rstrip('.')
        return s
    s = str(val).strip()
    if not s:
        return ''
    if s.endswith('%'):
        s = s[:-1].strip()
    return s


def _parse_sem_from_text(raw: str) -> int | None:
    t = (raw or '').upper()
    m = re.search(r'SEM[\s\-_]*([IVX]+|\d+)', t)
    if not m:
        return None
    tok = m.group(1)
    if tok.isdigit():
        n = int(tok)
        return n if 1 <= n <= 8 else None
    return _ROMAN_TO_INT.get(tok)


def _header_column_map(ws: Any) -> dict[str, int]:
    max_c = min(ws.max_column + 1, 140)
    out: dict[str, int] = {}
    overall_candidates: list[int] = []
    for c in range(1, max_c):
        parts: list[str] = []
        for r in range(1, 13):
            n = normalize_header(ws.cell(r, c).value)
            if n:
                parts.append(n)
        joined = ' '.join(parts).strip()
        if not joined:
            continue
        if 'enrollment' in joined:
            out.setdefault('enrollment', c)
        if 'contact person' in joined:
            out.setdefault('contact_person', c)
        if 'date of phone call' in joined:
            out.setdefault('call_date', c)
        if joined == 'time' or joined.endswith(' time') or joined.startswith('time '):
            out.setdefault('call_time', c)
        if 'remark' in joined and 'less attendance' in joined:
            out.setdefault('parents_remarks', c)
        if 'week no' in joined:
            out.setdefault('week_no', c)
        if 'mentor name' in joined:
            out.setdefault('mentor_name', c)
        if 'overall' in joined:
            overall_candidates.append(c)
    if overall_candidates:
        # The first "Overall %" near attendance totals is the target for SIF "% of Attend."
        out['overall_percent'] = sorted(overall_candidates)[0]
    return out


def _cell(ws: Any, r: int, c: int | None) -> Any:
    if not c:
        return None
    return ws.cell(r, c).value


def parse_less_attendance_workbook(
    wb: Any,
) -> tuple[list[dict[str, Any]], list[str], list[int]]:
    """
    Returns (records, warnings, detected_semesters).

    record shape:
    {
      enrollment_key,
      week_no,
      call_date,
      call_time,
      relation,
      overall_percent,
      parents_remarks,
      mentor_name,
      source_sheet,
    }
    """
    records: list[dict[str, Any]] = []
    warnings: list[str] = []
    sem_detected: set[int] = set()

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        cmap = _header_column_map(ws)
        if 'enrollment' not in cmap:
            warnings.append(f'{sheet_name}: enrollment column not found, sheet skipped.')
            continue
        sheet_week = None
        wm = re.search(r'week\D*(\d+)', (sheet_name or '').lower())
        if wm:
            sheet_week = int(wm.group(1))

        # semester hint from title rows (e.g., "Sem-III")
        for r in range(1, 4):
            row_join = ' '.join(
                normalize_header(ws.cell(r, c).value) for c in range(1, min(ws.max_column + 1, 30))
            )
            sn = _parse_sem_from_text(row_join)
            if sn:
                sem_detected.add(sn)

        sheet_rows = 0
        for r in range(1, ws.max_row + 1):
            en_key = normalize_enrollment(_cell(ws, r, cmap.get('enrollment')))
            if not en_key or not en_key.isdigit() or len(en_key) < 5:
                continue
            week_raw = _cell(ws, r, cmap.get('week_no'))
            week_no = None
            if week_raw is not None and str(week_raw).strip():
                try:
                    week_no = int(float(str(week_raw).strip()))
                except (TypeError, ValueError):
                    week_no = None
            if week_no is None:
                week_no = sheet_week
            rec = {
                'enrollment_key': en_key,
                'week_no': week_no,
                'call_date': _fmt_date(_cell(ws, r, cmap.get('call_date'))),
                'call_time': _fmt_time_rounded_minutes(_cell(ws, r, cmap.get('call_time'))),
                'relation': str(_cell(ws, r, cmap.get('contact_person')) or '').strip(),
                'overall_percent': _fmt_overall_percent(_cell(ws, r, cmap.get('overall_percent'))),
                'parents_remarks': str(_cell(ws, r, cmap.get('parents_remarks')) or '').strip(),
                'mentor_name': str(_cell(ws, r, cmap.get('mentor_name')) or '').strip(),
                'source_sheet': sheet_name,
            }
            nonempty = any(
                (
                    rec['call_date'],
                    rec['call_time'],
                    rec['relation'],
                    rec['overall_percent'],
                    rec['parents_remarks'],
                    rec['mentor_name'],
                    rec['week_no'] is not None,
                )
            )
            if not nonempty:
                continue
            records.append(rec)
            sheet_rows += 1
        if sheet_rows == 0:
            warnings.append(f'{sheet_name}: no valid enrollment data rows found.')

    return records, warnings, sorted(sem_detected)


def group_less_attendance_by_enrollment(
    records: list[dict[str, Any]],
) -> 'OrderedDict[str, list[dict[str, Any]]]':
    grouped: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    for rec in records:
        en = rec.get('enrollment_key') or ''
        if not en:
            continue
        grouped.setdefault(en, []).append(rec)
    return grouped


def dedupe_less_attendance_entries(entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """
    Keep one row per week where possible (later row wins), then sort by week/date.
    """
    by_week: OrderedDict[int, dict[str, Any]] = OrderedDict()
    no_week: list[dict[str, Any]] = []
    for e in entries:
        wk = e.get('week_no')
        if isinstance(wk, int) and wk > 0:
            by_week[wk] = e
        else:
            no_week.append(e)
    out = list(by_week.values()) + no_week

    def key_fn(x: dict[str, Any]):
        wk = x.get('week_no')
        wk_sort = wk if isinstance(wk, int) and wk > 0 else 9999
        return (wk_sort, x.get('call_date') or '', x.get('call_time') or '')

    return sorted(out, key=key_fn)
