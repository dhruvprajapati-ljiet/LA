"""
Export admission SIF drafts to Excel: Sr. no., merit, first four personal workbook pages only.
Row 1: column numbers (1, 2, …) starting at the first SIF field column; Sr. no / Merit cells blank.
Row 2: headers. Data from row 3.
"""
from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass
from functools import lru_cache
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core import sif_template

# First four SIF sheets (personal only — excludes mentor page 5).
ADMISSION_SIF_EXPORT_SECTION_KEYS = (
    '1_personal_info1_l',
    '2_personal_info2_r',
    '3_personal_info3_l',
    '4_personal_info4_r',
)


@dataclass(frozen=True)
class AdmissionExportColumn:
    section_key: str
    field_key: str
    header: str


def _is_sr_no_only(text: str) -> bool:
    t = (text or '').strip()
    if not t:
        return True
    return bool(re.match(r'^[\d\.\s]+$', t)) and len(t) <= 6


def _label_for_editable_in_row(cells: list, editable: dict) -> str:
    """Pick label cell to the left of the editable value (typical personal layout: A=Sr, B=label, C=value)."""
    by_c: dict[int, dict] = {}
    for c in cells:
        if c.get('skip'):
            continue
        ci = c.get('c')
        if ci is None:
            continue
        by_c[int(ci)] = c
    try:
        ec = int(editable.get('c') or 0)
    except (TypeError, ValueError):
        ec = 0
    left_cols = sorted(lc for lc in by_c if lc < ec)
    for lc in reversed(left_cols):
        bc = by_c[lc]
        if bc.get('editable'):
            continue
        t = (bc.get('text') or '').strip()
        if not t or _is_sr_no_only(t):
            continue
        return t
    return ''


@lru_cache(maxsize=1)
def _cached_admission_personal_four_page_columns() -> tuple[AdmissionExportColumn, ...]:
    """
    One column per editable cell on pages 1–4, scan order matches template `editable_keys`.
    Headers use row label text; duplicates get a numeric suffix. Fallback: field key.
    """
    sections = sif_template.load_sif_sections(sif_template.SIF_SECTIONS_CACHE_REVISION)
    by_key = {s['key']: s for s in sections}
    raw_headers: list[str] = []
    keys: list[tuple[str, str]] = []

    for sk in ADMISSION_SIF_EXPORT_SECTION_KEYS:
        sec = by_key.get(sk)
        if not sec:
            continue
        for row in sec.get('rows') or []:
            cells = row.get('cells') or []
            for cell in cells:
                if cell.get('skip') or not cell.get('editable'):
                    continue
                label = _label_for_editable_in_row(cells, cell).strip()
                fk = cell.get('key') or ''
                if not label:
                    label = fk
                raw_headers.append(label)
                keys.append((sk, fk))

    header_counts: dict[str, int] = {}
    out: list[AdmissionExportColumn] = []
    for (sk, fk), base in zip(keys, raw_headers, strict=True):
        h = base
        if h in header_counts:
            header_counts[h] += 1
            h = f'{base} ({header_counts[h]})'
        else:
            header_counts[h] = 1
        out.append(AdmissionExportColumn(section_key=sk, field_key=fk, header=h))
    return tuple(out)


def build_admission_personal_four_page_columns() -> list[AdmissionExportColumn]:
    """
    Cached metadata scan of personal-page export columns.
    Returns a fresh list per call so callers can safely mutate.
    """
    return list(_cached_admission_personal_four_page_columns())


def _norm_header_for_match(s: str) -> str:
    return re.sub(r'[\s\.\-]', '', (s or '').lower())


def _sif_numbering_start_index(cols: list[AdmissionExportColumn]) -> int:
    """0-based index in ``cols`` where Excel numbering begins."""
    # Keep numbering aligned with exported SIF columns from the first field itself.
    return 0


ADMISSION_META_EXPORT_HEADERS = ('Date', 'Time', 'Faculty name')


def admission_draft_fill_meta(draft: object) -> tuple[str, str, str]:
    """
    Date / time / faculty as shown on the admission History table.
    Approved drafts use approved_at when set; otherwise updated_at (SIF last filled).
    """
    from django.utils import timezone as dj_tz

    faculty = str(getattr(draft, 'faculty_name', None) or '').strip()
    is_approved = bool(getattr(draft, 'is_approved', False))
    approved_at = getattr(draft, 'approved_at', None)
    updated_at = getattr(draft, 'updated_at', None)
    when = approved_at if (is_approved and approved_at) else updated_at
    if when is None:
        return '', '', faculty
    if dj_tz.is_aware(when):
        when = dj_tz.localtime(when)
    return when.strftime('%d %b %Y'), when.strftime('%H:%M'), faculty


def admission_drafts_to_excel_bytes(
    drafts: Iterable[object],
    *,
    columns: list[AdmissionExportColumn] | None = None,
) -> bytes:
    cols = columns if columns is not None else build_admission_personal_four_page_columns()
    drafts_list = list(drafts)
    wb = Workbook()
    ws = wb.active
    ws.title = 'Admission SIF'

    headers = (
        ['Sr. no', 'ACPC Application Number']
        + [c.header for c in cols]
        + list(ADMISSION_META_EXPORT_HEADERS)
    )
    ncols = len(headers)
    start_i = _sif_numbering_start_index(cols)
    meta_count = len(ADMISSION_META_EXPORT_HEADERS)

    # Number only SIF field columns; leave Date / Time / Faculty blank in row 1.
    num_row: list[object] = [''] * ncols
    for j in range(len(cols)):
        if j >= start_i:
            num_row[2 + j] = j - start_i + 1

    thin = Side(style='thin', color='FF64748B')
    grid = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_num_blank = PatternFill('solid', fgColor='FFe2e8f0')
    fill_num_cell = PatternFill('solid', fgColor='FFFBBF24')
    fill_header = PatternFill('solid', fgColor='FF93c5fd')
    fill_data_a = PatternFill('solid', fgColor='FFf8fafc')
    fill_data_b = PatternFill('solid', fgColor='FFf1f5f9')

    font_num = Font(bold=True, size=10, color='FF0f172a')
    font_header = Font(bold=True, size=10, color='FF0f172a')
    font_data = Font(size=10, color='FF0f172a')
    al_num = Alignment(horizontal='center', vertical='center', wrap_text=True)
    al_header = Alignment(horizontal='center', vertical='center', wrap_text=True)
    al_data = Alignment(horizontal='left', vertical='top', wrap_text=True)
    al_sr = Alignment(horizontal='center', vertical='top', wrap_text=True)

    ws.append(num_row)
    ws.append(headers)

    for ci in range(1, ncols + 1):
        c = ws.cell(row=1, column=ci)
        c.font = font_num
        c.alignment = al_num
        c.border = grid
        val = num_row[ci - 1]
        if val == '':
            c.fill = fill_num_blank
        else:
            c.fill = fill_num_cell

    for ci in range(1, ncols + 1):
        c = ws.cell(row=2, column=ci)
        c.font = font_header
        c.fill = fill_header
        c.alignment = al_header
        c.border = grid

    for sn, draft in enumerate(drafts_list, start=1):
        merit = getattr(draft, 'merit_number', None)
        raw_pl = getattr(draft, 'payloads', None)
        payloads = raw_pl if isinstance(raw_pl, dict) else {}
        row_values: list[object] = [sn, str(merit or '').strip()]
        for col in cols:
            sec_map = payloads.get(col.section_key)
            if not isinstance(sec_map, dict):
                sec_map = {}
            raw = sec_map.get(col.field_key, '')
            row_values.append(sif_template.format_sif_payload_value_for_display(raw))
        date_s, time_s, faculty_s = admission_draft_fill_meta(draft)
        row_values.extend([date_s, time_s, faculty_s])
        ws.append(row_values)

    last_row = 2 + len(drafts_list)
    for ri in range(3, last_row + 1):
        stripe = fill_data_a if ri % 2 == 1 else fill_data_b
        for ci in range(1, ncols + 1):
            c = ws.cell(row=ri, column=ci)
            c.font = font_data
            c.fill = stripe
            c.border = grid
            c.alignment = al_sr if ci == 1 else al_data

    ws.freeze_panes = 'A3'
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 40

    ws.column_dimensions[get_column_letter(1)].width = 10
    ws.column_dimensions[get_column_letter(2)].width = 18
    for i in range(3, ncols - meta_count + 1):
        ws.column_dimensions[get_column_letter(i)].width = min(42, 16)
    if ncols >= 3:
        ws.column_dimensions[get_column_letter(ncols - 2)].width = 14
        ws.column_dimensions[get_column_letter(ncols - 1)].width = 10
        ws.column_dimensions[get_column_letter(ncols)].width = 18

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
