"""Colorful Excel export for lecture adjustments and merged lectures."""
from __future__ import annotations

from io import BytesIO
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def _thin_border() -> Border:
    thin = Side(style='thin', color='94A3B8')
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def _style_title_row(ws, row: int, ncols: int, text: str, *, fill: str, font_color: str = 'FFFFFF') -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, size=14, color=font_color)
    c.fill = PatternFill('solid', fgColor=fill)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.border = _thin_border()
    ws.row_dimensions[row].height = 28


def _style_header_row(ws, row: int, headers: list[str], *, fill: str = '1E3A8A') -> None:
    for col, label in enumerate(headers, start=1):
        c = ws.cell(row=row, column=col, value=label)
        c.font = Font(bold=True, size=10, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=fill)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = _thin_border()


def _write_data_rows(ws, start_row: int, rows: list[list], *, alt_a: str, alt_b: str, proxy_col: int | None = None) -> int:
    rr = start_row
    for i, vals in enumerate(rows):
        stripe = alt_a if i % 2 == 0 else alt_b
        for ci, val in enumerate(vals, start=1):
            cc = ws.cell(row=rr, column=ci, value=val)
            cc.border = _thin_border()
            cc.alignment = Alignment(
                horizontal='left' if ci not in (1,) else 'center',
                vertical='center',
                wrap_text=True,
            )
            if proxy_col and ci == proxy_col:
                cc.fill = PatternFill('solid', fgColor='DCFCE7')
                cc.font = Font(size=10, color='166534', bold=True)
            else:
                cc.fill = PatternFill('solid', fgColor=stripe)
                cc.font = Font(size=10, color='0F172A')
        rr += 1
    return rr


def build_lecture_adjustment_workbook_bytes(dept, adjustments: Iterable, merges: Iterable) -> bytes:
    wb = Workbook()
    sem = getattr(dept, 'institute_semester', None)
    sem_lbl = (sem.label or str(sem)).strip() if sem else '—'
    generated_line = f'Department: {dept.name}  |  Semester: {sem_lbl}'

    # —— Sheet 1: Substitute / proxy adjustments ——
    ws = wb.active
    ws.title = 'Lecture Adjustments'
    ws.sheet_view.showGridLines = False

    adj_headers = [
        'Sr.',
        'Date',
        'Day',
        'Batch',
        'Lecture time',
        'Original subject',
        'Original faculty',
        'Original faculty (full name)',
        'Proxy subject',
        'Proxy faculty',
        'Proxy faculty (full name)',
        'Recorded at',
    ]
    ncols = len(adj_headers)

    _style_title_row(
        ws,
        1,
        ncols,
        'L J Institute of Engineering and Technology — Lecture Adjustment Report',
        fill='2563EB',
    )
    _style_title_row(ws, 2, ncols, generated_line, fill='93C5FD', font_color='1E3A8A')
    _style_header_row(ws, 3, adj_headers, fill='4F46E5')

    adj_rows: list[list] = []
    for sn, adj in enumerate(adjustments, start=1):
        adj_rows.append(
            [
                sn,
                adj.date.strftime('%d-%b-%Y'),
                adj.date.strftime('%A'),
                adj.batch.name if adj.batch_id else '',
                adj.time_slot or '',
                adj.original_subject.name if adj.original_subject_id else '',
                adj.original_faculty.short_name if adj.original_faculty_id else '',
                adj.original_faculty.full_name if adj.original_faculty_id else '',
                adj.new_subject.name if adj.new_subject_id else '',
                adj.new_faculty.short_name if adj.new_faculty_id else '',
                adj.new_faculty.full_name if adj.new_faculty_id else '',
                adj.created_at.strftime('%d-%b-%Y %H:%M') if adj.created_at else '',
            ]
        )

    if adj_rows:
        _write_data_rows(ws, 4, adj_rows, alt_a='F8FAFC', alt_b='EEF2FF', proxy_col=9)
    else:
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=ncols)
        c = ws.cell(row=4, column=1, value='No lecture adjustments recorded yet.')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.font = Font(italic=True, color='64748B')

    widths = [6, 14, 12, 10, 14, 22, 14, 26, 22, 14, 26, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A4'

    # —— Sheet 2: Merged lectures ——
    ws2 = wb.create_sheet('Merged Lectures')
    ws2.sheet_view.showGridLines = False

    merge_headers = [
        'Sr.',
        'Date',
        'Day',
        'Host batch',
        'Guest batch',
        'Lecture time',
        'Guest original subject',
        'Guest original faculty',
        'Guest faculty (full name)',
        'Recorded at',
    ]
    mcols = len(merge_headers)

    _style_title_row(
        ws2,
        1,
        mcols,
        'Merged Lectures — Guest batch combined into host period',
        fill='EA580C',
    )
    _style_title_row(ws2, 2, mcols, generated_line, fill='FED7AA', font_color='9A3412')
    _style_header_row(ws2, 3, merge_headers, fill='C2410C')

    merge_rows: list[list] = []
    for sn, m in enumerate(merges, start=1):
        merge_rows.append(
            [
                sn,
                m.date.strftime('%d-%b-%Y'),
                m.date.strftime('%A'),
                m.host_batch.name if m.host_batch_id else '',
                m.guest_batch.name if m.guest_batch_id else '',
                m.host_time_slot or '',
                m.guest_original_subject.name if m.guest_original_subject_id else '',
                m.guest_original_faculty.short_name if m.guest_original_faculty_id else '',
                m.guest_original_faculty.full_name if m.guest_original_faculty_id else '',
                m.created_at.strftime('%d-%b-%Y %H:%M') if m.created_at else '',
            ]
        )

    if merge_rows:
        _write_data_rows(ws2, 4, merge_rows, alt_a='FFFBEB', alt_b='FFF7ED')
    else:
        ws2.merge_cells(start_row=4, start_column=1, end_row=4, end_column=mcols)
        c = ws2.cell(row=4, column=1, value='No merged lectures recorded yet.')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.font = Font(italic=True, color='64748B')

    mwidths = [6, 14, 12, 12, 12, 14, 24, 16, 26, 18]
    for i, w in enumerate(mwidths, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = 'A4'

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
