"""
Daily Absent report — shared Excel workbook builder and PDF export from that workbook
(same colours, column widths, merges, and rich-text absent numbers as the .xlsx download).
"""
from __future__ import annotations

import json
from io import BytesIO
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries


def build_daily_absent_workbook(dept, selected_date, lectures_by_batch: dict) -> Workbook:
    """Build the Daily Absent xlsx workbook (same layout as the Excel download)."""
    from core.models import FacultyAttendance
    from core.views import (
        _daily_absent_faculty_display_name,
        _global_week_no_for_department_date,
        get_faculty_subject_for_slot,
    )

    wb = Workbook()
    ws = wb.active
    ws.title = 'Daily Absent'
    ws.sheet_view.showGridLines = False

    max_batches_per_row = 2
    headers = ['No', 'Subject', 'Faculty', 'Absent Nos']
    batch_bar_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    batch_bar_font = Font(bold=True, color='FFFFFF', size=11)
    table_header_fill = PatternFill(start_color='1F497D', end_color='1F497D', fill_type='solid')
    table_header_font = Font(bold=True, color='FFFFFF', size=11)
    thin = Side(style='thin', color='FF000000')
    thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_no_border = Border()
    data_cell_fill = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
    data_cell_font = Font(size=11)

    fill_banner_institute = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
    font_banner_institute = Font(size=13, bold=True, color='FFFFFF')
    fill_banner_dept = PatternFill(start_color='BDDCF2', end_color='BDDCF2', fill_type='solid')
    font_banner_dept = Font(size=13, bold=True, color='1F497D')
    fill_legend_black = PatternFill(start_color='E8E8E8', end_color='E8E8E8', fill_type='solid')
    font_legend_black = Font(size=13, bold=True, color='000000')
    fill_legend_red = PatternFill(start_color='FFD6D6', end_color='FFD6D6', fill_type='solid')
    font_legend_red = Font(size=13, bold=True, color='FF0000')
    fill_legend_blue = PatternFill(start_color='C6E0FF', end_color='C6E0FF', fill_type='solid')
    font_legend_blue = Font(size=13, bold=True, color='0070C0')
    fill_banner_date = PatternFill(start_color='E2F0D9', end_color='E2F0D9', fill_type='solid')
    font_banner_date = Font(size=13, bold=True, color='375623')

    batch_names = sorted(lectures_by_batch.keys())
    pairs = [batch_names[i : i + max_batches_per_row] for i in range(0, len(batch_names), max_batches_per_row)]
    n_cols = (len(pairs[0]) * 5) if pairs else 5

    def _banner_row_grid(ws_ref, r, n_cols_inner, text, *, font, fill):
        """One merged row across all columns (matches Excel look + PDF export spans)."""
        ws_ref.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n_cols_inner)
        cell = ws_ref.cell(row=r, column=1, value=text)
        cell.font = font
        cell.fill = fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)

    current_row = 1
    _banner_row_grid(
        ws,
        current_row,
        n_cols,
        'L J Institute of Engineering and Technology',
        font=font_banner_institute,
        fill=fill_banner_institute,
    )
    current_row += 1
    sem = getattr(dept, 'institute_semester', None)
    sem_lbl = (sem.label or str(sem)).strip() if sem else '—'
    dept_line = f'Department: {dept.name}     |     Semester: {sem_lbl}'
    _banner_row_grid(ws, current_row, n_cols, dept_line, font=font_banner_dept, fill=fill_banner_dept)
    current_row += 1
    _banner_row_grid(
        ws,
        current_row,
        n_cols,
        'FONT COLOUR: BLACK (Absent in all Lectures)',
        font=font_legend_black,
        fill=fill_legend_black,
    )
    current_row += 1
    _banner_row_grid(
        ws,
        current_row,
        n_cols,
        'RED (Not attended all Lectures)',
        font=font_legend_red,
        fill=fill_legend_red,
    )
    current_row += 1
    _banner_row_grid(
        ws,
        current_row,
        n_cols,
        'BLUE (Absent reason: washroom/playing game/others)',
        font=font_legend_blue,
        fill=fill_legend_blue,
    )
    current_row += 1
    week_no = _global_week_no_for_department_date(dept, selected_date)
    week_disp = str(week_no) if week_no is not None else '—'
    date_str_disp = (
        f"Date: {selected_date.strftime('%d-%m-%Y')}     |     Week No: {week_disp}     |     "
        f"Day: {selected_date.strftime('%A').upper()}"
    )
    _banner_row_grid(ws, current_row, n_cols, date_str_disp, font=font_banner_date, fill=fill_banner_date)
    current_row += 1
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=n_cols)
    blank_cell = ws.cell(row=current_row, column=1, value=None)
    blank_cell.fill = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
    current_row += 1

    for pair in pairs:
        col = 1
        for batch in pair:
            ws.merge_cells(start_row=current_row, start_column=col, end_row=current_row, end_column=col + 3)
            batch_cell = ws.cell(row=current_row, column=col, value=f'Batch: {batch}')
            batch_cell.font = batch_bar_font
            batch_cell.fill = batch_bar_fill
            batch_cell.alignment = Alignment(horizontal='center', vertical='center')
            batch_cell.border = hdr_no_border
            col += 5
        current_row += 1
        col = 1
        for batch in pair:
            for cidx, header in enumerate(headers):
                c = ws.cell(row=current_row, column=col + cidx, value=header)
                c.font = table_header_font
                c.fill = table_header_fill
                c.border = thin_border
                c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            col += 5
        current_row += 1

        to_continue = []
        for batch in pair:
            lec_list = lectures_by_batch[batch]
            lec_absents = []
            rows = []
            for idx, lec in enumerate(lec_list, 1):
                fac, subj = get_faculty_subject_for_slot(selected_date, lec.batch, lec.time_slot)
                subj_name = subj.name if subj else lec.subject.name
                fac_name = _daily_absent_faculty_display_name(fac if fac else lec.faculty)
                att = FacultyAttendance.objects.filter(
                    date=selected_date, batch=lec.batch, lecture_slot=lec.time_slot
                ).first()
                if fac and not att:
                    att = FacultyAttendance.objects.filter(
                        faculty=fac,
                        date=selected_date,
                        batch=lec.batch,
                        lecture_slot=lec.time_slot,
                    ).first()
                if not att:
                    att = FacultyAttendance.objects.filter(
                        faculty=lec.faculty,
                        date=selected_date,
                        batch=lec.batch,
                        lecture_slot=lec.time_slot,
                    ).first()
                absent_nos = (att.absent_roll_numbers or '').strip() if att else ''
                absents = [a.strip() for a in absent_nos.split(',') if a.strip()]
                lec_absents.append(set(absents))
                if not absents:
                    rows.append([idx, subj_name, fac_name, 'NIL', att])
                else:
                    rows.append([idx, subj_name, fac_name, absents, att])
            num_lects = len(lec_absents)
            all_absent = set()
            for s in lec_absents:
                all_absent.update(s)
            absent_in_all = {r for r in all_absent if sum(1 for lec in lec_absents if r in lec) == num_lects}
            absent_in_some = all_absent - absent_in_all
            red_font = InlineFont(color='00FF0000')
            black_font = InlineFont(color='00000000')
            blue_font = InlineFont(color='000000FF')
            for i, row in enumerate(rows):
                if row[3] == 'NIL':
                    continue
                absents = row[3]
                att = row[4] if len(row) > 4 else None
                reasons = {}
                if att and att.absent_reasons:
                    try:
                        reasons = json.loads(att.absent_reasons)
                    except Exception:
                        pass
                blocks = []
                for j, r in enumerate(absents):
                    reason = reasons.get(str(r), 'general')
                    display_text = f'{r} ({reason})' if reason != 'general' else r
                    if reason != 'general':
                        blocks.append(TextBlock(blue_font, display_text))
                    elif r in absent_in_some:
                        blocks.append(TextBlock(red_font, r))
                    else:
                        blocks.append(TextBlock(black_font, r))
                    if j < len(absents) - 1:
                        blocks.append(TextBlock(black_font, ', '))
                row[3] = CellRichText(*blocks) if blocks else 'NIL'
            for row in rows:
                if len(row) > 4:
                    row.pop()
            to_continue.append(rows)
        block_height = max(len(x) for x in to_continue)
        for data_rows in to_continue:
            while len(data_rows) < block_height:
                data_rows.append(['', '', '', ''])
        for ridx in range(block_height):
            col = 1
            for data_rows in to_continue:
                for cidx, value in enumerate(data_rows[ridx]):
                    c = ws.cell(row=current_row, column=col + cidx, value=value)
                    c.border = thin_border
                    c.fill = data_cell_fill
                    c.font = data_cell_font
                    wrap = cidx == 3
                    c.alignment = Alignment(horizontal='center' if cidx == 0 else 'left', wrap_text=wrap)
                col += 5
            current_row += 1
        current_row += 1

    for b in range(max_batches_per_row):
        offset = b * 5
        ws.column_dimensions[get_column_letter(1 + offset)].width = 5
        ws.column_dimensions[get_column_letter(2 + offset)].width = 28
        ws.column_dimensions[get_column_letter(3 + offset)].width = 22
        ws.column_dimensions[get_column_letter(4 + offset)].width = 35
        if b < max_batches_per_row - 1 and (5 + offset) <= n_cols:
            ws.column_dimensions[get_column_letter(5 + offset)].width = 2.2

    return wb


def workbook_to_xlsx_bytes(wb: Workbook) -> bytes:
    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _excel_color_to_hex(rgb) -> str | None:
    if rgb is None:
        return None
    s = str(rgb).upper().replace(' ', '')
    if s in ('', 'NONE', '00000000', 'FFFFFFFF'):
        return None
    if len(s) == 8:
        return '#' + s[2:]
    if len(s) == 6:
        return '#' + s
    return None


def _inline_font_hex(inline_font) -> str | None:
    if not inline_font or not getattr(inline_font, 'color', None):
        return None
    col = inline_font.color
    if hasattr(col, 'rgb') and col.rgb:
        return _excel_color_to_hex(col.rgb)
    return _excel_color_to_hex(col)


def _cell_fill_hex(cell) -> str | None:
    fill = cell.fill
    if not fill or fill.fill_type != 'solid':
        return None
    return _excel_color_to_hex(fill.start_color.rgb)


def _cell_font_hex(cell) -> str | None:
    if not cell.font or not cell.font.color:
        return None
    return _excel_color_to_hex(cell.font.color.rgb)


def _rich_text_to_markup(value) -> str:
    if isinstance(value, CellRichText):
        parts = []
        for block in value:
            if isinstance(block, TextBlock):
                text = escape(str(block.text or ''))
                col = _inline_font_hex(block.font)
                if col:
                    parts.append(f'<font color="{col}">{text}</font>')
                else:
                    parts.append(text)
            else:
                parts.append(escape(str(block)))
        return ''.join(parts) if parts else ''
    if value is None:
        return ''
    return escape(str(value))


def _is_gap_column(c: int) -> bool:
    """Spacer column between two batch blocks (5, 10, 15, …)."""
    return c > 1 and (c % 5) == 0


def _is_absent_column(c: int) -> bool:
    """Absent Nos column within each 4-column batch block."""
    return (c - 1) % 5 == 3


def _first_batch_row(ws) -> int:
    """First worksheet row whose top-left batch block starts with 'Batch:'."""
    for r in range(1, (ws.max_row or 1) + 1):
        for c in range(1, (ws.max_column or 1) + 1, 5):
            val = ws.cell(row=r, column=c).value
            if val and str(val).strip().startswith('Batch:'):
                return r
    return 8


def _merge_top_left_map(ws):
    """Cells inside a merge (not top-left) and span rectangles (1-based inclusive)."""
    covered = set()
    span_rects = []
    for mrange in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(mrange))
        span_rects.append((min_row, min_col, max_row, max_col))
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if (r, c) != (min_row, min_col):
                    covered.add((r, c))
    return covered, span_rects


def daily_absent_workbook_to_pdf_bytes(wb: Workbook) -> bytes:
    """
    Render the openpyxl Daily Absent sheet to landscape A4 PDF
    (same merges, colours, column widths, and roll-number colours as Excel).
    """
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    ws = wb.active
    max_row = ws.max_row or 1
    max_col = ws.max_column or 1
    data_start_row = _first_batch_row(ws)

    col_widths_excel = []
    for c in range(1, max_col + 1):
        letter = get_column_letter(c)
        w = ws.column_dimensions[letter].width
        col_widths_excel.append(float(w) if w else 8.0)

    page_w, _page_h = landscape(A4)
    margin_lr = 3 * mm
    margin_tb = 3 * mm
    usable_w = page_w - 2 * margin_lr

    raw_pts = [w * 5.6 for w in col_widths_excel]
    scale_w = usable_w / sum(raw_pts) if raw_pts else 1.0
    col_widths = [w * scale_w for w in raw_pts]

    covered, span_rects = _merge_top_left_map(ws)
    data_spans = [
        s for s in span_rects if s[0] >= data_start_row
    ]

    font_data = 7.5
    lead_data = 9.0
    body = ParagraphStyle(
        'daBody',
        fontName='Helvetica-Bold',
        fontSize=font_data,
        leading=lead_data,
        alignment=TA_LEFT,
        wordWrap='CJK',
    )
    body_c = ParagraphStyle('daBodyC', parent=body, alignment=TA_CENTER)
    body_hdr = ParagraphStyle(
        'daHdr',
        fontName='Helvetica-Bold',
        fontSize=8,
        leading=9.5,
        alignment=TA_CENTER,
        textColor=colors.white,
    )
    body_absent = ParagraphStyle(
        'daAbs',
        fontName='Helvetica-Bold',
        fontSize=font_data,
        leading=lead_data + 1,
        alignment=TA_LEFT,
        wordWrap='CJK',
    )
    batch_title = ParagraphStyle(
        'daBatch',
        fontName='Helvetica-Bold',
        fontSize=8.5,
        leading=10,
        alignment=TA_CENTER,
        textColor=colors.white,
    )

    def _is_batch_title_row(r: int) -> bool:
        for c in range(1, max_col + 1, 5):
            val = ws.cell(row=r, column=c).value
            if val and str(val).strip().startswith('Batch:'):
                return True
        return False

    def _is_table_header_row(r: int) -> bool:
        for c in range(1, max_col + 1, 5):
            if ws.cell(row=r, column=c).value == 'No':
                return True
        return False

    def _para(cell, r: int, c: int):
        if (r, c) in covered:
            return Paragraph('\u00a0', body)
        val = cell.value
        if _is_gap_column(c):
            return Paragraph('\u00a0', body)
        if _is_batch_title_row(r):
            if val and str(val).strip().startswith('Batch:'):
                return Paragraph(escape(str(val)), batch_title)
            return Paragraph('\u00a0', body)
        if val is None or val == '':
            return Paragraph('\u00a0', body)
        markup = _rich_text_to_markup(val)
        if _is_table_header_row(r):
            return Paragraph(escape(str(val)), body_hdr)
        if isinstance(val, CellRichText) or _is_absent_column(c):
            return Paragraph(markup or '\u00a0', body_absent)
        if (c - 1) % 5 == 0:
            return Paragraph(markup or '\u00a0', body_c)
        return Paragraph(markup or '\u00a0', body)

    story = []

    banner_h = 7.5 * mm
    for r in range(1, data_start_row):
        cell = ws.cell(row=r, column=1)
        text = cell.value
        if not text:
            continue
        bg = _cell_fill_hex(cell) or '#FFFFFF'
        fg = _cell_font_hex(cell) or '#000000'
        pstyle = ParagraphStyle(
            f'daBan{r}',
            fontName='Helvetica-Bold',
            fontSize=8.5,
            leading=10,
            alignment=TA_CENTER,
            textColor=colors.HexColor(fg),
        )
        bt = Table([[Paragraph(escape(str(text)), pstyle)]], colWidths=[usable_w], rowHeights=[banner_h])
        bt.setStyle(
            TableStyle(
                [
                    ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor(bg)),
                    ('BOX', (0, 0), (-1, -1), 0.35, colors.black),
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                    ('TOPPADDING', (0, 0), (-1, -1), 3),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
                ]
            )
        )
        story.append(bt)

    story.append(Spacer(1, 1.5 * mm))

    table_data = []
    for r in range(data_start_row, max_row + 1):
        table_data.append([_para(ws.cell(row=r, column=c), r, c) for c in range(1, max_col + 1)])

    tbl = Table(table_data, colWidths=col_widths, repeatRows=0)
    style_cmds = [
        ('BOX', (0, 0), (-1, -1), 0.45, colors.black),
        ('INNERGRID', (0, 0), (-1, -1), 0.25, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING', (0, 0), (-1, -1), 2.5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 2.5),
        ('BACKGROUND', (0, 0), (-1, -1), colors.white),
    ]

    for min_row, min_col, max_row_m, max_col_m in data_spans:
        c0, r0 = min_col - 1, min_row - data_start_row
        c1, r1 = max_col_m - 1, max_row_m - data_start_row
        style_cmds.append(('SPAN', (c0, r0), (c1, r1)))
        tl = ws.cell(row=min_row, column=min_col)
        bg = _cell_fill_hex(tl)
        if bg:
            style_cmds.append(('BACKGROUND', (c0, r0), (c1, r1), colors.HexColor(bg)))
        fg = _cell_font_hex(tl)
        if fg and not isinstance(tl.value, CellRichText):
            style_cmds.append(('TEXTCOLOR', (c0, r0), (c1, r1), colors.HexColor(fg)))
        if tl.value and str(tl.value).strip().startswith('Batch:'):
            style_cmds.append(('ALIGN', (c0, r0), (c1, r1), 'CENTER'))
            style_cmds.append(('TEXTCOLOR', (c0, r0), (c1, r1), colors.white))
            style_cmds.append(('FONTNAME', (c0, r0), (c1, r1), 'Helvetica-Bold'))

    for r in range(data_start_row, max_row + 1):
        ri = r - data_start_row
        for c in range(1, max_col + 1):
            if (r, c) in covered or _is_gap_column(c):
                continue
            if any(
                min_row <= r <= max_row_m and min_col <= c <= max_col_m
                for min_row, min_col, max_row_m, max_col_m in data_spans
            ):
                continue
            cell = ws.cell(row=r, column=c)
            bg = _cell_fill_hex(cell)
            if bg:
                style_cmds.append(('BACKGROUND', (c - 1, ri), (c - 1, ri), colors.HexColor(bg)))
            if _is_table_header_row(r):
                style_cmds.append(('TEXTCOLOR', (c - 1, ri), (c - 1, ri), colors.white))

    for c in range(1, max_col + 1):
        if _is_gap_column(c):
            ci = c - 1
            style_cmds.extend([
                ('BACKGROUND', (ci, 0), (ci, -1), colors.white),
                ('LINEAFTER', (ci, 0), (ci, -1), 0.25, colors.black),
                ('LINEBEFORE', (ci, 0), (ci, -1), 0.25, colors.black),
            ])

    tbl.setStyle(TableStyle(style_cmds))
    story.append(tbl)

    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=margin_lr,
        rightMargin=margin_lr,
        topMargin=margin_tb,
        bottomMargin=margin_tb,
    )
    doc.build(story)
    return buf.getvalue()
