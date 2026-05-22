"""Daily Absent report → PDF (fpdf2 / ReportLab / xhtml2pdf — no hard imports at load time)."""
from __future__ import annotations

import html as html_module
import re
from io import BytesIO
from xml.sax.saxutils import escape

_PDF_INSTALL_HINT = (
    'PDF libraries are not installed in the web app virtualenv. '
    'On PythonAnywhere: open the Web tab, copy the Virtualenv path, then in Bash run: '
    'source /path/to/venv/bin/activate && pip install -r requirements.txt '
    '&& reload the web app from the Web tab.'
)


def _absent_html_to_markup(absent_html: str) -> str:
    if not absent_html:
        return ''
    if str(absent_html).strip() == 'NIL':
        return 'NIL'

    def _sub(pattern: str, color: str | None, text: str) -> str:
        def repl(m: re.Match) -> str:
            inner = escape(m.group(1))
            if color:
                return f'<font color="{color}">{inner}</font>'
            return inner

        return re.sub(pattern, repl, text, flags=re.DOTALL)

    s = str(absent_html)
    s = _sub(r'<span class="da-abs-blue">(.*?)</span>', '#0000FF', s)
    s = _sub(r'<span class="da-abs-red">(.*?)</span>', '#FF0000', s)
    s = _sub(r'<span class="da-abs-black">(.*?)</span>', None, s)
    return s


def _absent_plain(absent_html: str) -> str:
    """Plain text for simple PDF cell renderers."""
    if not absent_html:
        return ''
    if str(absent_html).strip() == 'NIL':
        return 'NIL'
    s = re.sub(r'<[^>]+>', '', str(absent_html))
    return html_module.unescape(s).replace('\n', ' ').strip()


def _context_kwargs(ctx: dict) -> dict:
    return {
        'department_name': ctx['department_name'],
        'semester_label': ctx['semester_label'],
        'date_line': ctx['date_line'],
        'pair_blocks': ctx['pair_blocks'],
    }


def build_daily_absent_pdf_fpdf2(
    *,
    department_name: str,
    semester_label: str,
    date_line: str,
    pair_blocks: list,
) -> bytes:
    """Pure-Python PDF — works on PythonAnywhere without ReportLab/xhtml2pdf."""
    from fpdf import FPDF

    pdf = FPDF(orientation='L', unit='mm', format='A4')
    pdf.set_margins(5, 4, 5)
    pdf.set_auto_page_break(True, margin=4)
    pdf.add_page()

    usable = pdf.w - pdf.l_margin - pdf.r_margin
    row_h = 4.2

    def _fill_row(
        text: str,
        bg: tuple[int, int, int],
        fg: tuple[int, int, int] = (0, 0, 0),
        bold: bool = False,
        size: float = 7,
        align: str = 'C',
    ):
        pdf.set_fill_color(*bg)
        pdf.set_text_color(*fg)
        pdf.set_font('Helvetica', 'B' if bold else '', size)
        pdf.cell(usable, row_h, text, border=1, new_x='LMARGIN', new_y='NEXT', align=align, fill=True)

    _fill_row('L J Institute of Engineering and Technology', (79, 129, 189), (255, 255, 255), bold=True, size=9)
    _fill_row(
        f'Department: {department_name}     |     Semester: {semester_label}',
        (189, 220, 242),
        (31, 73, 125),
        bold=True,
        size=7.5,
    )
    _fill_row('FONT COLOUR: BLACK (Absent in all Lectures)', (232, 232, 232), align='L')
    _fill_row('RED (Not attended all Lectures)', (255, 214, 214), (255, 0, 0), align='L')
    _fill_row('BLUE (Absent reason: washroom/playing game/others)', (198, 224, 255), (0, 112, 192), align='L')
    _fill_row(date_line, (226, 240, 217), (55, 86, 35), bold=True)
    pdf.ln(1)

    col_fracs = [0.04, 0.11, 0.09, 0.16, 0.02, 0.04, 0.11, 0.09, 0.16]
    widths = [usable * f for f in col_fracs]
    w_left = sum(widths[0:4])
    w_gap = widths[4]
    w_right = sum(widths[5:9])

    def _draw_pair_row(cells_left: list, cells_right: list, heights: float = row_h, header: bool = False):
        x0 = pdf.l_margin
        y0 = pdf.get_y()
        if header:
            pdf.set_fill_color(31, 73, 125)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font('Helvetica', 'B', 6)
        else:
            pdf.set_fill_color(255, 255, 255)
            pdf.set_text_color(0, 0, 0)
            pdf.set_font('Helvetica', '', 5.5)

        inner_l = [widths[0], widths[1], widths[2], widths[3]]
        inner_r = [widths[5], widths[6], widths[7], widths[8]]
        for i, (txt, w) in enumerate(zip(cells_left, inner_l)):
            pdf.set_xy(x0 + sum(inner_l[:i]), y0)
            pdf.cell(w, heights, str(txt) if txt is not None else '', border=1, align='C' if i == 0 else 'L', fill=header)
        pdf.set_xy(x0 + w_left + w_gap, y0)
        pdf.cell(w_gap, heights, '', border=0)
        x_r = x0 + w_left + w_gap
        for i, (txt, w) in enumerate(zip(cells_right, inner_r)):
            pdf.set_xy(x_r + sum(inner_r[:i]), y0)
            pdf.cell(w, heights, str(txt) if txt is not None else '', border=1, align='C' if i == 0 else 'L', fill=header)
        pdf.set_xy(x0, y0 + heights)

    for block in pair_blocks:
        batches = block.get('batches') or []
        b0 = batches[0]['name'] if batches else ''
        b1 = batches[1]['name'] if len(batches) > 1 else ''

        y0 = pdf.get_y()
        pdf.set_fill_color(79, 129, 189)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font('Helvetica', 'B', 6.5)
        pdf.set_xy(pdf.l_margin, y0)
        pdf.cell(w_left, row_h, f'Batch: {b0}', border=1, align='C', fill=True)
        pdf.cell(w_gap, row_h, '', border=0)
        pdf.cell(w_right, row_h, f'Batch: {b1}' if b1 else '', border=1, align='C', fill=True)
        pdf.ln(row_h)

        _draw_pair_row(['No', 'Subject', 'Faculty', 'Absent Nos'], ['No', 'Subject', 'Faculty', 'Absent Nos'], header=True)

        for grid in block.get('grid_rows') or []:
            left = grid.get('left') or {}
            right = grid.get('right') or {}
            _draw_pair_row(
                [left.get('no', ''), left.get('subject', ''), left.get('faculty', ''), _absent_plain(left.get('absent_html') or '')],
                [right.get('no', ''), right.get('subject', ''), right.get('faculty', ''), _absent_plain(right.get('absent_html') or '')],
            )
        pdf.ln(1.5)

    out = BytesIO()
    pdf.output(out)
    return out.getvalue()


def _blank_cell(style):
    from reportlab.platypus import Paragraph

    return Paragraph('\u00a0', style)


def build_daily_absent_pdf_reportlab(
    *,
    department_name: str,
    semester_label: str,
    date_line: str,
    pair_blocks: list,
) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    buf = BytesIO()
    page_w, _page_h = landscape(A4)
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=5 * mm,
        rightMargin=5 * mm,
        topMargin=4 * mm,
        bottomMargin=4 * mm,
    )
    usable_w = page_w - doc.leftMargin - doc.rightMargin

    tiny = ParagraphStyle('daTiny', fontName='Helvetica', fontSize=5.5, leading=6.5, alignment=TA_LEFT)
    tiny_c = ParagraphStyle('daTinyC', parent=tiny, alignment=TA_CENTER)
    banner_inst = ParagraphStyle(
        'daBInst', fontName='Helvetica-Bold', fontSize=9, leading=10,
        alignment=TA_CENTER, textColor=colors.white,
    )
    banner_dept = ParagraphStyle(
        'daBDept', fontName='Helvetica-Bold', fontSize=7.5, leading=8.5,
        alignment=TA_CENTER, textColor=colors.HexColor('#1F497D'),
    )
    banner_leg = ParagraphStyle('daBLeg', fontName='Helvetica', fontSize=6, leading=7, alignment=TA_LEFT)
    banner_date = ParagraphStyle(
        'daBDate', fontName='Helvetica-Bold', fontSize=7, leading=8,
        alignment=TA_CENTER, textColor=colors.HexColor('#375623'),
    )
    batch_title = ParagraphStyle(
        'daBatch', parent=tiny_c, fontName='Helvetica-Bold', fontSize=6.5, textColor=colors.white,
    )

    story = []
    banner_rows = [
        [Paragraph('L J Institute of Engineering and Technology', banner_inst)],
        [Paragraph(
            f'Department: {escape(department_name)}     |     Semester: {escape(semester_label)}',
            banner_dept,
        )],
        [Paragraph('FONT COLOUR: BLACK (Absent in all Lectures)', banner_leg)],
        [Paragraph(
            'RED (Not attended all Lectures)',
            ParagraphStyle('legR', parent=banner_leg, textColor=colors.HexColor('#FF0000')),
        )],
        [Paragraph(
            'BLUE (Absent reason: washroom/playing game/others)',
            ParagraphStyle('legB', parent=banner_leg, textColor=colors.HexColor('#0070C0')),
        )],
        [Paragraph(escape(date_line), banner_date)],
        [_blank_cell(tiny)],
    ]
    banner = Table(banner_rows, colWidths=[usable_w])
    banner.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4F81BD')),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#BDDCF2')),
        ('BACKGROUND', (0, 2), (-1, 2), colors.HexColor('#E8E8E8')),
        ('BACKGROUND', (0, 3), (-1, 3), colors.HexColor('#FFD6D6')),
        ('BACKGROUND', (0, 4), (-1, 4), colors.HexColor('#C6E0FF')),
        ('BACKGROUND', (0, 5), (-1, 5), colors.HexColor('#E2F0D9')),
        ('BOX', (0, 0), (-1, 5), 0.5, colors.black),
        ('INNERGRID', (0, 0), (-1, 5), 0.25, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, 5), 2),
        ('BOTTOMPADDING', (0, 0), (-1, 5), 2),
        ('LEFTPADDING', (0, 0), (-1, -1), 3),
        ('RIGHTPADDING', (0, 0), (-1, -1), 3),
        ('TOPPADDING', (0, 6), (-1, 6), 0),
        ('BOTTOMPADDING', (0, 6), (-1, 6), 0),
    ]))
    story.append(banner)
    story.append(Spacer(1, 2 * mm))

    col_fracs = [0.04, 0.11, 0.09, 0.16, 0.02, 0.04, 0.11, 0.09, 0.16]
    col_widths = [usable_w * f for f in col_fracs]
    th_bg = colors.HexColor('#1F497D')
    batch_bg = colors.HexColor('#4F81BD')
    gap = _blank_cell(tiny)

    def _cell(text, style=tiny, align='LEFT'):
        if isinstance(text, Paragraph):
            return text
        st = tiny_c if align == 'CENTER' else tiny
        if text is None or text == '':
            return _blank_cell(st)
        return Paragraph(escape(str(text)), st)

    def _absent_para(html):
        markup = _absent_html_to_markup(html)
        if not markup:
            return _blank_cell(tiny)
        return Paragraph(markup, tiny)

    for block in pair_blocks:
        batches = block.get('batches') or []
        b0 = batches[0]['name'] if len(batches) > 0 else ''
        b1 = batches[1]['name'] if len(batches) > 1 else ''
        rows = [
            [
                Paragraph(f'Batch: {escape(b0)}', batch_title),
                _blank_cell(tiny), _blank_cell(tiny), _blank_cell(tiny),
                gap,
                Paragraph(f'Batch: {escape(b1)}', batch_title) if b1 else _blank_cell(tiny),
                _blank_cell(tiny), _blank_cell(tiny), _blank_cell(tiny),
            ],
            [
                _cell('No', tiny_c, 'CENTER'), _cell('Subject', tiny_c, 'CENTER'),
                _cell('Faculty', tiny_c, 'CENTER'), _cell('Absent Nos', tiny_c, 'CENTER'),
                gap,
                _cell('No', tiny_c, 'CENTER'), _cell('Subject', tiny_c, 'CENTER'),
                _cell('Faculty', tiny_c, 'CENTER'), _cell('Absent Nos', tiny_c, 'CENTER'),
            ],
        ]
        for grid in block.get('grid_rows') or []:
            left = grid.get('left') or {}
            right = grid.get('right') or {}
            rows.append([
                _cell(left.get('no'), tiny_c, 'CENTER'),
                _cell(left.get('subject')),
                _cell(left.get('faculty')),
                _absent_para(left.get('absent_html') or ''),
                gap,
                _cell(right.get('no'), tiny_c, 'CENTER'),
                _cell(right.get('subject')),
                _cell(right.get('faculty')),
                _absent_para(right.get('absent_html') or ''),
            ])
        tbl = Table(rows, colWidths=col_widths, repeatRows=2)
        tbl.setStyle(TableStyle([
            ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
            ('INNERGRID', (0, 0), (-1, -1), 0.25, colors.black),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('TOPPADDING', (0, 0), (-1, -1), 1),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 1),
            ('LEFTPADDING', (0, 0), (-1, -1), 2),
            ('RIGHTPADDING', (0, 0), (-1, -1), 2),
            ('SPAN', (0, 0), (3, 0)),
            ('SPAN', (5, 0), (8, 0)),
            ('BACKGROUND', (0, 0), (3, 0), batch_bg),
            ('BACKGROUND', (5, 0), (8, 0), batch_bg),
            ('BACKGROUND', (0, 1), (3, 1), th_bg),
            ('BACKGROUND', (5, 1), (8, 1), th_bg),
            ('TEXTCOLOR', (0, 1), (3, 1), colors.white),
            ('TEXTCOLOR', (5, 1), (8, 1), colors.white),
            ('FONTNAME', (0, 1), (-1, 1), 'Helvetica-Bold'),
            ('LINELEFT', (4, 0), (4, -1), 0, colors.white),
            ('LINERIGHT', (4, 0), (4, -1), 0, colors.white),
            ('LINEABOVE', (4, 0), (4, -1), 0, colors.white),
            ('LINEBELOW', (4, 0), (4, -1), 0, colors.white),
        ]))
        story.append(tbl)
        story.append(Spacer(1, 2 * mm))

    doc.build(story)
    return buf.getvalue()


def build_daily_absent_pdf_bytes(ctx: dict) -> bytes:
    """Try fpdf2 → ReportLab → xhtml2pdf."""
    import logging

    log = logging.getLogger(__name__)
    kwargs = _context_kwargs(ctx)
    errors: list[str] = []

    for name, builder in (
        ('fpdf2', build_daily_absent_pdf_fpdf2),
        ('reportlab', build_daily_absent_pdf_reportlab),
    ):
        try:
            return builder(**kwargs)
        except ImportError as exc:
            errors.append(f'{name}: {exc}')
        except Exception as exc:
            log.exception('Daily Absent %s PDF failed', name)
            errors.append(f'{name}: {exc}')

    from core.sif_pdf import sif_html_to_pdf_bytes

    html = ctx.get('html') or ''
    pdf_bytes, err = sif_html_to_pdf_bytes(html)
    if pdf_bytes:
        return pdf_bytes
    if err == 1:
        errors.append('xhtml2pdf: not installed')
    else:
        errors.append(f'xhtml2pdf: render error ({err})')

    raise RuntimeError(_PDF_INSTALL_HINT + ' Details: ' + '; '.join(errors[:3]))


def daily_absent_html_to_pdf_bytes(html: str, *, reportlab_context: dict | None = None) -> tuple[bytes | None, str | None]:
    """Returns (pdf_bytes, error_message)."""
    if reportlab_context is None:
        from core.sif_pdf import sif_html_to_pdf_bytes

        pdf_bytes, err = sif_html_to_pdf_bytes(html)
        if pdf_bytes:
            return pdf_bytes, None
        if err == 1:
            return None, _PDF_INSTALL_HINT
        return None, 'Could not generate PDF (xhtml2pdf reported an error).'

    try:
        ctx = {**reportlab_context, 'html': html}
        return build_daily_absent_pdf_bytes(ctx), None
    except Exception as exc:
        import logging
        logging.getLogger(__name__).exception('Daily Absent PDF failed')
        return None, str(exc)
