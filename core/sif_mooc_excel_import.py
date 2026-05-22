"""
Parse Coursera / MOOC gradebook Excel (e.g. SEM III ODD … COURSERA GRADEBOOK.xlsx)
and map rows into SIF page 31 (MOOC) grid cells.
"""
from __future__ import annotations

from collections import OrderedDict
from datetime import date, datetime, time
from typing import Any

from core.sif_d2d_excel_import import normalize_enrollment, normalize_header
from core.sif_template import (
    SIF_MOOC_FAMILY_KEYS,
    SIF_SECTIONS_CACHE_REVISION,
    load_sif_sections,
    sif_section_field_layout_preset,
)


def resolve_mooc_course_section_meta(sections: list | None = None) -> dict | None:
    secs = sections if sections is not None else load_sif_sections(SIF_SECTIONS_CACHE_REVISION)
    for s in secs:
        sk = s['key']
        if sk in SIF_MOOC_FAMILY_KEYS:
            continue
        if sif_section_field_layout_preset(sk) == 'mooc_family':
            return s
        low = sk.lower()
        if 'mooc' in low and 'apology' not in low and 'assurance' not in low:
            return s
    return None


def resolve_mooc_course_section_key(sections: list | None = None) -> str | None:
    m = resolve_mooc_course_section_meta(sections)
    return m['key'] if m else None


def _fmt_cell(val: Any) -> str:
    if val is None:
        return ''
    if isinstance(val, bool):
        return 'Yes' if val else 'No'
    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0 and val.microsecond == 0:
            return val.strftime('%d-%m-%Y')
        return val.strftime('%d-%m-%Y %H:%M')
    if isinstance(val, date):
        return val.strftime('%d-%m-%Y')
    if isinstance(val, time):
        return val.strftime('%H:%M')
    return str(val).strip()


def find_gradebook_header_row(ws: Any, max_scan: int = 35) -> int | None:
    for r in range(1, max_scan + 1):
        parts: list[str] = []
        for c in range(1, 72):
            n = normalize_header(ws.cell(r, c).value)
            if n:
                parts.append(n)
        joined = ' '.join(parts)
        if 'enrollment' in joined and 'type' in joined and 'course' in joined:
            return r
    return None


def map_mooc_columns_from_header_row(ws: Any, header_row: int) -> dict[str, int]:
    colmap: dict[str, int] = {}
    max_c = min(ws.max_column + 1, 72)
    for c in range(1, max_c):
        n = normalize_header(ws.cell(header_row, c).value)
        if not n:
            continue
        if 'enrollment' in n:
            colmap.setdefault('enrollment', c)
        elif 'type' in n and 'course' in n:
            colmap.setdefault('type', c)
        elif 'course' in n and 'start' in n and 'date' in n:
            colmap.setdefault('start_date', c)
        elif n == 'semester' or (n.startswith('semester') and 'start' not in n):
            colmap.setdefault('semester', c)
        elif 'week' in n:
            colmap.setdefault('weeks', c)
        elif 'course' in n and 'title' in n:
            colmap.setdefault('title', c)
        elif 'certificate' in n:
            colmap.setdefault('certificate', c)
        elif 'certif' in n or n.startswith('certifying'):
            colmap.setdefault('authority', c)
        elif n == 'result':
            colmap.setdefault('result', c)
    return colmap


def _cell(ws: Any, r: int, c: int | None) -> Any:
    if not c:
        return None
    return ws.cell(r, c).value


def parse_mooc_gradebook_sheet(ws: Any) -> tuple[int | None, dict[str, int], list[dict[str, Any]], str | None]:
    """
    Returns (header_row, column_map, records, error).
    Each record has enrollment_key + display fields for MOOC columns.
    """
    hr = find_gradebook_header_row(ws)
    if hr is None:
        return None, {}, [], 'Could not find a header row (need ENROLLMENT NO and Type of Course).'
    cmap = map_mooc_columns_from_header_row(ws, hr)
    if 'enrollment' not in cmap:
        return hr, cmap, [], 'Header row has no ENROLLMENT NO column.'
    records: list[dict[str, Any]] = []
    for r in range(hr + 1, ws.max_row + 1):
        en_raw = _cell(ws, r, cmap.get('enrollment'))
        en_key = normalize_enrollment(en_raw)
        if not en_key:
            continue
        rec = {
            'enrollment_key': en_key,
            'enrollment_raw': en_raw,
            'type': _cell(ws, r, cmap.get('type')),
            'semester': _cell(ws, r, cmap.get('semester')),
            'start_date': _cell(ws, r, cmap.get('start_date')),
            'weeks': _cell(ws, r, cmap.get('weeks')),
            'title': _cell(ws, r, cmap.get('title')),
            'authority': _cell(ws, r, cmap.get('authority')),
            'result': _cell(ws, r, cmap.get('result')),
            'certificate': _cell(ws, r, cmap.get('certificate')),
        }
        if not any(
            rec[k]
            for k in (
                'type',
                'semester',
                'start_date',
                'weeks',
                'title',
                'authority',
                'result',
                'certificate',
            )
        ):
            continue
        records.append(rec)
    return hr, cmap, records, None


def group_courses_by_enrollment(records: list[dict[str, Any]]) -> "OrderedDict[str, list[dict[str, Any]]]":
    g: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    for rec in records:
        k = rec.get('enrollment_key') or ''
        if not k:
            continue
        g.setdefault(k, []).append(rec)
    return g


def build_mooc_section_payload(courses: list[dict[str, Any]], srno_row_map: dict[int, int]) -> dict[str, str]:
    """Fill Sr 1..8 rows; clear unused MOOC data rows."""
    out: dict[str, str] = {}
    srnos = sorted(srno_row_map.keys())
    for i, sr in enumerate(srnos):
        row = srno_row_map[sr]
        if i < len(courses):
            c = courses[i]
            out[f'R{row}C2'] = _fmt_cell(c.get('type'))
            out[f'R{row}C3'] = _fmt_cell(c.get('semester'))
            out[f'R{row}C4'] = _fmt_cell(c.get('start_date'))
            out[f'R{row}C5'] = _fmt_cell(c.get('weeks'))
            out[f'R{row}C6'] = _fmt_cell(c.get('title'))
            out[f'R{row}C7'] = _fmt_cell(c.get('authority'))
            out[f'R{row}C8'] = _fmt_cell(c.get('result'))
            out[f'R{row}C9'] = _fmt_cell(c.get('certificate'))
        else:
            for col in range(2, 10):
                out[f'R{row}C{col}'] = ''
    return out


def merge_mooc_payload(existing: dict | None, mooc_cells: dict[str, str]) -> dict[str, str]:
    base = dict(existing) if isinstance(existing, dict) else {}
    base.update(mooc_cells)
    return base
