"""
Excel export: merit, student name, key workbook fields (Aadhar, ABC, father's e-mail)
plus all admission Page 6 (extra information) fields — for intake admins.
"""
from __future__ import annotations

from collections.abc import Iterable
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core import sif_template
from core.admission_extra_page6 import (
    ADMISSION_EXTRA_PAGE6_FIELDS,
    ADMISSION_EXTRA_PAGE6_KEY,
)
from core.admission_sif_excel_export import (
    ADMISSION_META_EXPORT_HEADERS,
    AdmissionExportColumn,
    admission_draft_fill_meta,
    build_admission_personal_four_page_columns,
    _norm_header_for_match,
)


def _pick_workbook_column(
    cols: list[AdmissionExportColumn],
    *,
    norm_contains: tuple[str, ...],
) -> AdmissionExportColumn | None:
    for c in cols:
        nl = _norm_header_for_match(str(c.header))
        if all(s in nl for s in norm_contains):
            return c
    return None


def _resolve_personal_reference_columns(
    cols: list[AdmissionExportColumn],
) -> tuple[AdmissionExportColumn | None, AdmissionExportColumn | None, AdmissionExportColumn | None]:
    """Aadhar, ABC ID, Father's e-mail — matched on header text."""
    aadhar = _pick_workbook_column(cols, norm_contains=('student', 'aadhar'))
    abc = _pick_workbook_column(cols, norm_contains=('student', 'abc'))
    father_email = _pick_workbook_column(cols, norm_contains=('father', 'email'))
    if father_email is None:
        father_email = _pick_workbook_column(cols, norm_contains=('father', 'e'))
    return aadhar, abc, father_email


def _cell_value_from_payloads(payloads: dict, col: AdmissionExportColumn | None) -> str:
    if col is None:
        return ''
    sec = payloads.get(col.section_key)
    if not isinstance(sec, dict):
        return ''
    raw = sec.get(col.field_key, '')
    return sif_template.format_sif_payload_value_for_display(raw)


def admission_extra_information_excel_bytes(drafts: Iterable[object]) -> bytes:
    cols = build_admission_personal_four_page_columns()
    col_aadhar, col_abc, col_father_email = _resolve_personal_reference_columns(cols)

    fixed_headers = [
        'Sr. no',
        'ACPC Application Number',
        "Student's full name",
        "Student's Aadhar Card No.",
        "Student's ABC ID",
        "Father's e-mail id",
    ]
    page6_headers = [f['label'] for f in ADMISSION_EXTRA_PAGE6_FIELDS]
    meta_headers = list(ADMISSION_META_EXPORT_HEADERS)
    headers = fixed_headers + page6_headers + meta_headers
    ncols = len(headers)
    meta_count = len(meta_headers)

    # Column numbers: blank for Sr / Merit / Name and trailing Date/Time/Faculty;
    # 1 = Aadhar, 2 = ABC, … through Page 6 fields only.
    num_start = 3  # 0-based index in headers where "1" appears (Aadhar column)
    num_row: list[object] = [''] * ncols
    n_numbered = ncols - num_start - meta_count
    for i in range(n_numbered):
        num_row[num_start + i] = i + 1

    wb = Workbook()
    ws = wb.active
    ws.title = 'Extra information'

    thin = Side(style='thin', color='FF64748B')
    grid = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_num_blank = PatternFill('solid', fgColor='FFe2e8f0')
    fill_num_cell = PatternFill('solid', fgColor='FFF59E0B')
    fill_header = PatternFill('solid', fgColor='FF7DD3FC')
    fill_data_a = PatternFill('solid', fgColor='FFf8fafc')
    fill_data_b = PatternFill('solid', fgColor='FFeff6ff')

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
        c.fill = fill_num_blank if num_row[ci - 1] == '' else fill_num_cell

    for ci in range(1, ncols + 1):
        c = ws.cell(row=2, column=ci)
        c.font = font_header
        c.fill = fill_header
        c.alignment = al_header
        c.border = grid

    drafts_list = list(drafts)
    for sn, draft in enumerate(drafts_list, start=1):
        merit = str(getattr(draft, 'merit_number', None) or '').strip()
        name = str(getattr(draft, 'student_name', None) or '').strip()
        raw_pl = getattr(draft, 'payloads', None)
        payloads = raw_pl if isinstance(raw_pl, dict) else {}
        p6 = dict(payloads.get(ADMISSION_EXTRA_PAGE6_KEY) or {})

        row: list[object] = [
            sn,
            merit,
            name,
            _cell_value_from_payloads(payloads, col_aadhar),
            _cell_value_from_payloads(payloads, col_abc),
            _cell_value_from_payloads(payloads, col_father_email),
        ]
        for f in ADMISSION_EXTRA_PAGE6_FIELDS:
            row.append(str(p6.get(f['key']) or '').strip())
        date_s, time_s, faculty_s = admission_draft_fill_meta(draft)
        row.extend([date_s, time_s, faculty_s])
        ws.append(row)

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

    ws.column_dimensions[get_column_letter(1)].width = 9
    ws.column_dimensions[get_column_letter(2)].width = 16
    ws.column_dimensions[get_column_letter(3)].width = 26
    for i in range(4, ncols - meta_count + 1):
        ws.column_dimensions[get_column_letter(i)].width = min(44, 18)
    if ncols >= 3:
        ws.column_dimensions[get_column_letter(ncols - 2)].width = 14
        ws.column_dimensions[get_column_letter(ncols - 1)].width = 10
        ws.column_dimensions[get_column_letter(ncols)].width = 18

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
