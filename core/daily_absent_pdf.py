"""Daily Absent report → PDF (ReportLab primary; xhtml2pdf optional fallback)."""
from __future__ import annotations

import re
from io import BytesIO
from xml.sax.saxutils import escape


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
    """
    Landscape A4 PDF matching ``daily_absent_pdf.html`` / Excel colours.
    ReportLab is imported here so missing installs do not break module import.
    """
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

        rows = []
        rows.append([
            Paragraph(f'Batch: {escape(b0)}', batch_title),
            _blank_cell(tiny), _blank_cell(tiny), _blank_cell(tiny),
            gap,
            Paragraph(f'Batch: {escape(b1)}', batch_title) if b1 else _blank_cell(tiny),
            _blank_cell(tiny), _blank_cell(tiny), _blank_cell(tiny),
        ])
        rows.append([
            _cell('No', tiny_c, 'CENTER'), _cell('Subject', tiny_c, 'CENTER'),
            _cell('Faculty', tiny_c, 'CENTER'), _cell('Absent Nos', tiny_c, 'CENTER'),
            gap,
            _cell('No', tiny_c, 'CENTER'), _cell('Subject', tiny_c, 'CENTER'),
            _cell('Faculty', tiny_c, 'CENTER'), _cell('Absent Nos', tiny_c, 'CENTER'),
        ])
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
        style_cmds = [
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
        ]
        tbl.setStyle(TableStyle(style_cmds))
        story.append(tbl)
        story.append(Spacer(1, 2 * mm))

    doc.build(story)
    return buf.getvalue()


def daily_absent_html_to_pdf_bytes(html: str, *, reportlab_context: dict | None = None) -> tuple[bytes | None, str | None]:
    """
    Prefer ReportLab (reliable on PythonAnywhere); fall back to xhtml2pdf if needed.
    Returns (pdf_bytes, error_message).
    """
    if reportlab_context is not None:
        try:
            return (
                build_daily_absent_pdf_reportlab(
                    department_name=reportlab_context['department_name'],
                    semester_label=reportlab_context['semester_label'],
                    date_line=reportlab_context['date_line'],
                    pair_blocks=reportlab_context['pair_blocks'],
                ),
                None,
            )
        except ImportError:
            pass
        except Exception as exc:
            import logging
            logging.getLogger(__name__).exception('Daily Absent ReportLab PDF failed')
            return None, f'Could not generate PDF: {exc}'

    from core.sif_pdf import sif_html_to_pdf_bytes

    pdf_bytes, err = sif_html_to_pdf_bytes(html)
    if pdf_bytes:
        return pdf_bytes, None
    if err == 1:
        return None, (
            'PDF engine not available. On the server run: pip install reportlab xhtml2pdf'
        )
    return None, 'Could not generate PDF (xhtml2pdf reported an error).'
