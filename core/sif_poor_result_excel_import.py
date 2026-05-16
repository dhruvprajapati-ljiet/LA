"""
Bulk import for SIF "Phone calls for poor results" pages.

Parses workbook rows across all sheets and maps selected semester + call details
to poor-result phone-call columns by enrollment.
"""
from __future__ import annotations

import re
from collections import OrderedDict
from datetime import date, datetime, time, timedelta
from typing import Any

from core.sif_d2d_excel_import import normalize_enrollment, normalize_header


POOR_RESULT_SECTION_KEYS: tuple[str, ...] = (
    '31_26_phone_call_for_poor_d',
    '32_27_phone_call_for_poor_rslt3_u',
    '33_28_phone_call_for_poor_rslt2_d',
    '34_29_phone_call_for_poor_rslt4_u',
)

POOR_RESULT_SEM_CHOICES: list[tuple[str, str]] = [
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


def poor_semester_index(sem_choice: str) -> int | None:
    m = re.match(r'^sem_(\d+)$', (sem_choice or '').strip().lower())
    if not m:
        return None
    n = int(m.group(1))
    return n if 1 <= n <= 8 else None


def poor_semester_choice_to_roman(sem_choice: str) -> str:
    n = poor_semester_index(sem_choice)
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


def _fmt_text(v: Any) -> str:
    if v is None:
        return ''
    return re.sub(r'\s+', ' ', str(v).strip())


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
    max_c = min(ws.max_column + 1, 160)
    out: dict[str, int] = {}
    for c in range(1, max_c):
        parts: list[str] = []
        for r in range(1, 21):
            n = normalize_header(ws.cell(r, c).value)
            if n:
                parts.append(n)
        joined = ' '.join(parts).strip()
        if not joined:
            continue
        def _has_part(rx: str) -> bool:
            return any(re.search(rx, p) for p in parts)

        if 'enrollment' in joined or _has_part(r'\benrollment\b'):
            out.setdefault('enrollment', c)
        if 'date of phone call' in joined or _has_part(r'\bdate\b.*\bphone\b.*\bcall\b'):
            out.setdefault('call_date', c)
        if 'time' == joined or _has_part(r'^time$'):
            out.setdefault('call_time', c)
        if 'contact person' in joined or _has_part(r'\bcontact\b.*\bperson\b'):
            out.setdefault('contact_person', c)
        if 'name of exam' in joined or _has_part(r'\bname\b.*\bexam\b'):
            out.setdefault('exam_name', c)
        if joined == 'marks' or _has_part(r'^marks$'):
            out.setdefault('marks', c)
        if 'subject' in joined or _has_part(r'\bsubject\b'):
            out.setdefault('subject', c)
        if 'remark' in joined or _has_part(r'\bremark'):
            out.setdefault('parents_remarks', c)
        if 'mentor name' in joined or _has_part(r'\bmentor\b.*\bname\b'):
            out.setdefault('mentor_name', c)
    return out


def _cell(ws: Any, r: int, c: int | None) -> Any:
    if not c:
        return None
    return ws.cell(r, c).value


def _exam_with_marks(exam_name: str, marks: str) -> str:
    exam = _fmt_text(exam_name)
    mk = _fmt_text(marks)
    if exam and mk:
        return f'{exam} ({mk})'
    if exam:
        return exam
    if mk:
        return f'({mk})'
    return ''


def parse_poor_result_workbook(
    wb: Any,
) -> tuple[list[dict[str, Any]], list[str], list[int]]:
    """
    Returns (records, warnings, detected_semesters).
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
            rec = {
                'enrollment_key': en_key,
                'call_date': _fmt_date(_cell(ws, r, cmap.get('call_date'))),
                'call_time': _fmt_time_rounded_minutes(_cell(ws, r, cmap.get('call_time'))),
                'relation': _fmt_text(_cell(ws, r, cmap.get('contact_person'))),
                'exam_with_marks': _exam_with_marks(
                    _fmt_text(_cell(ws, r, cmap.get('exam_name'))) or _fmt_text(sheet_name),
                    _fmt_text(_cell(ws, r, cmap.get('marks'))),
                ),
                'failed_subject': _fmt_text(_cell(ws, r, cmap.get('subject'))),
                'parents_remarks': _fmt_text(_cell(ws, r, cmap.get('parents_remarks'))),
                'mentor_name': _fmt_text(_cell(ws, r, cmap.get('mentor_name'))),
                'source_sheet': sheet_name,
            }
            nonempty = any(
                (
                    rec['call_date'],
                    rec['call_time'],
                    rec['relation'],
                    rec['exam_with_marks'],
                    rec['failed_subject'],
                    rec['parents_remarks'],
                    rec['mentor_name'],
                )
            )
            if not nonempty:
                continue
            records.append(rec)
            sheet_rows += 1
        if sheet_rows == 0:
            warnings.append(f'{sheet_name}: no valid enrollment data rows found.')

    return records, warnings, sorted(sem_detected)


def group_poor_result_by_enrollment(
    records: list[dict[str, Any]],
) -> 'OrderedDict[str, list[dict[str, Any]]]':
    grouped: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    for rec in records:
        en = rec.get('enrollment_key') or ''
        if not en:
            continue
        grouped.setdefault(en, []).append(rec)
    return grouped


def dedupe_poor_result_entries(entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """
    Remove exact duplicates, keep stable order by source/date/time.
    """
    out: list[dict[str, Any]] = []
    seen = set()
    for e in entries:
        key = (
            e.get('call_date') or '',
            e.get('call_time') or '',
            e.get('relation') or '',
            e.get('exam_with_marks') or '',
            e.get('failed_subject') or '',
            e.get('parents_remarks') or '',
            e.get('mentor_name') or '',
            e.get('source_sheet') or '',
        )
        if key in seen:
            continue
        seen.add(key)
        out.append(e)
    return sorted(
        out,
        key=lambda x: (
            x.get('source_sheet') or '',
            x.get('call_date') or '',
            x.get('call_time') or '',
            x.get('exam_with_marks') or '',
        ),
    )
