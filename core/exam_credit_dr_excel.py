"""Excel export for Exam Credit Daily Report (daily sheets + weekly compile)."""
from __future__ import annotations

from datetime import date
from decimal import Decimal
from io import BytesIO
from types import SimpleNamespace

from django.http import HttpResponse
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.exam_credit_dr_credits import RULES, breakdown_from_values, values_from_entry
from core.nt_dr_excel import iso_weeks_in_range  # re-exported for views

THIN = Border(
    left=Side(style='thin', color='FF334155'),
    right=Side(style='thin', color='FF334155'),
    top=Side(style='thin', color='FF334155'),
    bottom=Side(style='thin', color='FF334155'),
)
WRAP = Alignment(wrap_text=True, vertical='center', horizontal='center')
LEFT = Alignment(wrap_text=True, vertical='center', horizontal='left')

FILLS = {
    'title': PatternFill('solid', fgColor='FF0F172A'),
    'sub': PatternFill('solid', fgColor='FF1E3A8A'),
    'fac': PatternFill('solid', fgColor='FF1D4ED8'),
    'theory': PatternFill('solid', fgColor='FF15803D'),
    'practical': PatternFill('solid', fgColor='FF0E7490'),
    'ewh': PatternFill('solid', fgColor='FFC2410C'),
    'aoa': PatternFill('solid', fgColor='FFBE185D'),
    'hod': PatternFill('solid', fgColor='FFB45309'),
    'total': PatternFill('solid', fgColor='FF5B21B6'),
    'white': PatternFill('solid', fgColor='FFFFFFFF'),
    'alt': PatternFill('solid', fgColor='FFF1F5F9'),
    'rules': PatternFill('solid', fgColor='FFDBEAFE'),
    'credit_hi': PatternFill('solid', fgColor='FFFEF3C7'),
}

SUB_BAND = {
    'fac': PatternFill('solid', fgColor='FF93C5FD'),
    'sup': PatternFill('solid', fgColor='FF86EFAC'),
    'coord': PatternFill('solid', fgColor='FF4ADE80'),
    'qp_set': PatternFill('solid', fgColor='FF34D399'),
    'qp_sol': PatternFill('solid', fgColor='FF6EE7B7'),
    'eval': PatternFill('solid', fgColor='FFA7F3D0'),
    'showing': PatternFill('solid', fgColor='FFBBF7D0'),
    'verified': PatternFill('solid', fgColor='FFD9F99D'),
    'theory_tot': PatternFill('solid', fgColor='FF166534'),
    'practical': PatternFill('solid', fgColor='FF67E8F9'),
    'ewh': PatternFill('solid', fgColor='FFFDBA74'),
    'aoa': PatternFill('solid', fgColor='FFF9A8D4'),
    'hod': PatternFill('solid', fgColor='FFFCD34D'),
    'total': PatternFill('solid', fgColor='FFC4B5FD'),
}

COL_BAND = {
    'fac': PatternFill('solid', fgColor='FFDBEAFE'),
    'sup': PatternFill('solid', fgColor='FFDCFCE7'),
    'coord': PatternFill('solid', fgColor='FFBBF7D0'),
    'qp_set': PatternFill('solid', fgColor='FFD1FAE5'),
    'qp_sol': PatternFill('solid', fgColor='FFECFDF5'),
    'eval': PatternFill('solid', fgColor='FFF0FDF4'),
    'showing': PatternFill('solid', fgColor='FFF7FEE7'),
    'verified': PatternFill('solid', fgColor='FFECFCCB'),
    'theory_tot': PatternFill('solid', fgColor='FFBBF7D0'),
    'practical': PatternFill('solid', fgColor='FFCFFAFE'),
    'ewh': PatternFill('solid', fgColor='FFFFEDD5'),
    'aoa': PatternFill('solid', fgColor='FFFCE7F3'),
    'hod': PatternFill('solid', fgColor='FFFEF3C7'),
    'total': PatternFill('solid', fgColor='FFEDE9FE'),
}

WHITE = Font(color='FFFFFFFF', bold=True, size=11, name='Calibri')
WHITE_LG = Font(color='FFFFFFFF', bold=True, size=16, name='Calibri')
WHITE_MD = Font(color='FFFFFFFF', bold=True, size=12, name='Calibri')
SECTION_HDR = Font(color='FFFFFFFF', bold=True, size=11, name='Calibri')
SUB_HDR = Font(bold=True, size=10, name='Calibri', color='FF0F172A')
SUB_HDR_WHITE = Font(color='FFFFFFFF', bold=True, size=10, name='Calibri')
HDR = Font(bold=True, size=9, name='Calibri', color='FF0F172A')
BODY = Font(size=10, name='Calibri', color='FF0F172A')
BODY_BOLD = Font(bold=True, size=10, name='Calibri', color='FF0F172A')
CREDIT_FONT = Font(bold=True, size=10, name='Calibri', color='FF1E3A8A')
TOTAL_FONT = Font(bold=True, size=11, name='Calibri', color='FFFFFFFF')

NCOLS = 74

HEADERS_MAIN = [
    (1, 3, 'Faculty', 'fac'),
    (4, 38, 'Theory Exam Credit', 'theory'),
    (39, 44, 'Practical (EPE)', 'practical'),
    (45, 47, 'Stay back', 'ewh'),
    (48, 50, 'Defined Stay back', 'ewh'),
    (51, 70, 'HOD Section', 'hod'),
    (71, 74, 'Summary', 'total'),
]

HEADERS_SUB = [
    (1, 3, 'Faculty details', 'fac'),
    (4, 14, 'Supervision', 'sup'),
    (15, 20, 'Exam Coordination', 'coord'),
    (21, 24, 'QP Setting', 'qp_set'),
    (25, 28, 'QP Solution', 'qp_sol'),
    (29, 32, 'Evaluation', 'eval'),
    (33, 34, 'Paper Showing', 'showing'),
    (35, 37, 'Verified Paper', 'verified'),
    (38, 38, 'Theory Total', 'theory_tot'),
    (39, 44, 'EPE Practical', 'practical'),
    (45, 47, 'Stay back (÷5)', 'ewh'),
    (48, 50, 'Defined Stay back (÷3)', 'ewh'),
    (51, 70, 'HOD full section', 'hod'),
    (71, 74, 'Totals', 'total'),
]

COL_LABELS = [
    (1, 'Sr', 'fac'),
    (2, 'Name', 'fac'),
    (3, 'Initials', 'fac'),
    (4, 'Supervision\ndescription', 'sup'),
    (5, 'Session', 'sup'),
    (6, 'Block no.', 'sup'),
    (7, 'Room no.', 'sup'),
    (8, 'Duty type', 'sup'),
    (9, 'Proxy / swap\nfaculty', 'sup'),
    (10, 'Assigned\ncount', 'sup'),
    (11, 'T1–T3\ncount', 'sup'),
    (12, 'T4\ncount', 'sup'),
    (13, 'Remedial\ncount', 'sup'),
    (14, 'Supervision\ncredit', 'sup'),
    (15, 'Exam Coordination\ndescription', 'coord'),
    (16, 'Blocks\nT1–T3/Rem', 'coord'),
    (17, 'Blocks\nT4', 'coord'),
    (18, 'Paper show\ncoord credit', 'coord'),
    (19, 'Paper verify\ncoord credit', 'coord'),
    (20, 'Exam Coordination\ncredit', 'coord'),
    (21, 'QP setting\ndescription', 'qp_set'),
    (22, 'QP set\nT1–T3', 'qp_set'),
    (23, 'QP set\nT4', 'qp_set'),
    (24, 'QP set\nRem', 'qp_set'),
    (25, 'QP solution\ndescription', 'qp_sol'),
    (26, 'QP sol\nT1–T3', 'qp_sol'),
    (27, 'QP sol\nT4', 'qp_sol'),
    (28, 'QP sol\nRem', 'qp_sol'),
    (29, 'Evaluation\ndescription', 'eval'),
    (30, 'Eval\nT1–T3', 'eval'),
    (31, 'Eval\nT4', 'eval'),
    (32, 'Eval\nRem', 'eval'),
    (33, 'Paper showing\ndescription', 'showing'),
    (34, 'Paper showing\ncredit', 'showing'),
    (35, 'Verified paper\ndescription', 'verified'),
    (36, 'Verified paper\nT1–T3', 'verified'),
    (37, 'Verified paper\nT4', 'verified'),
    (38, 'Theory\ncredit', 'theory_tot'),
    (39, 'Practical\ndescription', 'practical'),
    (40, 'EPE eval\ndescription', 'practical'),
    (41, 'EPE eval\ncredit', 'practical'),
    (42, 'EPE coord\ndescription', 'practical'),
    (43, 'EPE coord\ncredit', 'practical'),
    (44, 'Practical\ncredit', 'practical'),
    (45, 'Stay back\ndescription', 'ewh'),
    (46, 'Stay back\nhours', 'ewh'),
    (47, 'Stay back\ncredit', 'ewh'),
    (48, 'Defined Stay back\ndescription', 'ewh'),
    (49, 'Defined Stay back\nhours', 'ewh'),
    (50, 'Defined Stay back\ncredit', 'ewh'),
    (51, 'Leave\ncount', 'hod'),
    (52, 'Leave taken\ndescription', 'hod'),
    (53, 'Leave\ncredit', 'hod'),
    (54, 'Error\ndescription', 'hod'),
    (55, 'Error\ncredit', 'hod'),
    (56, 'Delay\ndescription', 'hod'),
    (57, 'Delay\ndays', 'hod'),
    (58, 'Delay\ncredit', 'hod'),
    (59, 'Comment\ndescription', 'hod'),
    (60, 'Comment\ncredit', 'hod'),
    (61, 'Extra work\ndescription', 'hod'),
    (62, 'Extra\ncredit', 'hod'),
    (63, 'Refusal\ndescription', 'hod'),
    (64, 'Refusal\ncredit', 'hod'),
    (65, 'Argument\ncredit', 'hod'),
    (66, 'Other HOD\ninitials', 'hod'),
    (67, 'Other\nminus', 'hod'),
    (68, 'Other\nplus', 'hod'),
    (69, 'Attributed\nHOD', 'hod'),
    (70, 'HOD net\ncredit', 'hod'),
    # Summary — same pattern as NT DR
    (71, 'Total Exam credit\nas a faculty', 'total'),
    (72, 'HOD positive\ncredit', 'total'),
    (73, 'Total Exam credit as a Faculty\n+ HOD positive', 'total'),
    (74, 'Faculty\ninitials', 'total'),
]

COL_WIDTHS = {1: 6, 2: 26, 3: 10}
for c in range(4, NCOLS + 1):
    COL_WIDTHS[c] = 12
for c in (4, 15, 21, 25, 29, 33, 35, 39, 40, 42, 45, 48, 52, 54, 56, 59, 61, 63):
    COL_WIDTHS[c] = 18
COL_WIDTHS[9] = 14
COL_WIDTHS[69] = 12
COL_WIDTHS[71] = 14
COL_WIDTHS[72] = 12
COL_WIDTHS[73] = 16
COL_WIDTHS[74] = 11

# Numeric columns summed on TOTAL row
SUM_COLS = {
    10, 11, 12, 13, 14,
    16, 17, 18, 19, 20,
    22, 23, 24,
    26, 27, 28,
    30, 31, 32,
    34,
    36, 37, 38,
    41, 43, 44,
    46, 47,
    49, 50,
    51, 53, 55, 57, 58, 60, 62, 64, 65, 67, 68, 70,
    71, 72, 73,
}
CREDIT_COLS = {14, 20, 34, 38, 41, 43, 44, 47, 50, 53, 55, 58, 60, 62, 64, 65, 70, 71, 72, 73}
TOTAL_COL = 73
LEFT_COLS = {2, 4, 5, 6, 7, 8, 9, 15, 21, 25, 29, 33, 35, 39, 40, 42, 45, 48, 52, 54, 56, 59, 61, 63, 66, 69, 74}
TEXT_AGG_FIELDS = (
    'supervision_description',
    'session',
    'block_no',
    'room_no',
    'duty_type',
    'proxy_swap_faculty',
    'coordination_description',
    'qp_setting_description',
    'qp_solution_description',
    'evaluation_description',
    'answerbook_showing_description',
    'verified_description',
    'practical_description',
    'ipe_eval_description',
    'ipe_coord_description',
    'ewh_description',
    'defined_stayback_description',
    'hod_leave_taken',
    'hod_error_desc',
    'hod_delay_desc',
    'hod_comment_desc',
    'hod_extra_desc',
    'hod_refusal_desc',
    'hod_other_hod_initials',
)
NUM_AGG_FIELDS = (
    'assigned_supervision_count',
    'supervision_t1_t3_count',
    'supervision_t4_count',
    'supervision_rem_count',
    'coord_blocks_t1_t3_rem',
    'coord_blocks_t4',
    'paper_showing_coord_credit',
    'paper_verification_coord_credit',
    'qp_setting_t1_t3_credit',
    'qp_setting_t4_credit',
    'qp_setting_rem_credit',
    'qp_solution_t1_t3_credit',
    'qp_solution_t4_credit',
    'qp_solution_rem_credit',
    'eval_t1_t3_credit',
    'eval_t4_credit',
    'eval_rem_credit',
    'answerbook_showing_credit',
    'verified_t1_t3_count',
    'verified_t4_count',
    'ipe_eval_credit',
    'ipe_coord_credit',
    'ewh_hours',
    'defined_stayback_hours',
    'hod_leave_count',
    'hod_leave_credit',
    'hod_error_credit',
    'hod_delay_days',
    'hod_delay_credit',
    'hod_comment_credit',
    'hod_extra_credit',
    'hod_refusal_credit',
    'hod_argument_credit',
    'hod_other_minus',
    'hod_other_plus',
)


def _cell(ws, r, c, value, fill=None, font=None, align=WRAP, border=THIN, merge=None):
    if merge:
        ws.merge_cells(start_row=r, start_column=c, end_row=merge[0], end_column=merge[1])
    cell = ws.cell(r, c, value)
    cell.alignment = align
    cell.border = border
    if fill:
        cell.fill = fill
    if font:
        cell.font = font
    if merge:
        for rr in range(r, merge[0] + 1):
            for cc in range(c, merge[1] + 1):
                mc = ws.cell(rr, cc)
                mc.border = border
                mc.alignment = align
                if fill:
                    mc.fill = fill
                if font:
                    mc.font = font
    return cell


def _sheet_name_for_date(d: date) -> str:
    return d.strftime('%d %b %a').upper().replace(' 0', ' ')


def _write_rules_sheet(wb: Workbook):
    ws = wb.active
    ws.title = 'IMP RULES'
    _cell(ws, 1, 1, 'IMP LJU RULES FOR EXAM CREDIT DR', FILLS['title'], WHITE_LG, merge=(1, 3))
    ws.row_dimensions[1].height = 34
    _cell(ws, 2, 1, '#', FILLS['sub'], WHITE_MD)
    _cell(ws, 2, 2, 'Activity', FILLS['sub'], WHITE_MD)
    _cell(ws, 2, 3, 'Credit calculation', FILLS['sub'], WHITE_MD)
    for rule in RULES:
        r = rule['n'] + 2
        _cell(ws, r, 1, rule['n'], FILLS['rules'], BODY_BOLD)
        _cell(ws, r, 2, rule['name'], FILLS['rules'], BODY_BOLD, LEFT)
        _cell(ws, r, 3, rule['logic'], FILLS['white'], BODY, LEFT)
        ws.row_dimensions[r].height = 36
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 36
    ws.column_dimensions['C'].width = 88
    ws.freeze_panes = 'A3'
    ws.sheet_view.showGridLines = False


def _g(e, name, default=''):
    if e is None:
        return default
    return getattr(e, name, default)


def _num(e, name):
    try:
        return float(_g(e, name, 0) or 0)
    except Exception:
        return 0.0


def _txt(e, name):
    return str(_g(e, name, '') or '').strip()


def _attributed_hod_label(entry) -> str:
    if entry is None:
        return ''
    from core.exam_credit_dr_hod import entry_attributed_hod_ids
    from core.models import Faculty

    ids = entry_attributed_hod_ids(entry)
    if not ids:
        hod = getattr(entry, 'attributed_hod', None)
        if hod is None:
            return ''
        sn = (getattr(hod, 'short_name', None) or '').strip()
        nm = (getattr(hod, 'full_name', None) or '').strip()
        if sn and nm:
            return f'{sn} — {nm}'
        return sn or nm
    by_id = {
        f.pk: f
        for f in Faculty.objects.filter(pk__in=ids).only('pk', 'short_name', 'full_name')
    }
    parts = []
    for hid in ids:
        hod = by_id.get(hid)
        if not hod:
            parts.append(str(hid))
            continue
        sn = (hod.short_name or '').strip()
        nm = (hod.full_name or '').strip()
        parts.append(f'{sn} — {nm}' if sn and nm else (sn or nm or str(hid)))
    return '; '.join(parts)


def _row_values(
    sr: int,
    fac,
    entry,
    bd,
    attr_plus: Decimal = Decimal('0'),
    *,
    hod_keys: set[str] | None = None,
):
    # Same Summary logic as NT DR:
    # - as a faculty = own row total (faculty sections + own HOD net)
    # - HOD positive = credit attributed to this person as HOD from others' minus
    # - final = as a faculty + HOD positive
    from core.exam_credit_dr_hod import faculty_name_with_hod_tag

    own_total = bd.get('total') or Decimal('0')
    hod_positive = attr_plus or Decimal('0')
    final_total = own_total + hod_positive
    hod_net = bd.get('hod_credit') or Decimal('0')
    return [
        sr,
        faculty_name_with_hod_tag(fac, hod_keys),
        getattr(fac, 'short_name', '') or '',
        _txt(entry, 'supervision_description'),
        _txt(entry, 'session'),
        _txt(entry, 'block_no'),
        _txt(entry, 'room_no'),
        _txt(entry, 'duty_type'),
        _txt(entry, 'proxy_swap_faculty'),
        _num(entry, 'assigned_supervision_count'),
        _num(entry, 'supervision_t1_t3_count'),
        _num(entry, 'supervision_t4_count'),
        _num(entry, 'supervision_rem_count'),
        float(bd.get('supervision') or 0),
        _txt(entry, 'coordination_description'),
        _num(entry, 'coord_blocks_t1_t3_rem'),
        _num(entry, 'coord_blocks_t4'),
        _num(entry, 'paper_showing_coord_credit'),
        _num(entry, 'paper_verification_coord_credit'),
        float(bd.get('coordination') or 0),
        _txt(entry, 'qp_setting_description'),
        _num(entry, 'qp_setting_t1_t3_credit'),
        _num(entry, 'qp_setting_t4_credit'),
        _num(entry, 'qp_setting_rem_credit'),
        _txt(entry, 'qp_solution_description'),
        _num(entry, 'qp_solution_t1_t3_credit'),
        _num(entry, 'qp_solution_t4_credit'),
        _num(entry, 'qp_solution_rem_credit'),
        _txt(entry, 'evaluation_description'),
        _num(entry, 'eval_t1_t3_credit'),
        _num(entry, 'eval_t4_credit'),
        _num(entry, 'eval_rem_credit'),
        _txt(entry, 'answerbook_showing_description'),
        _num(entry, 'answerbook_showing_credit'),
        _txt(entry, 'verified_description'),
        _num(entry, 'verified_t1_t3_count'),
        _num(entry, 'verified_t4_count'),
        float(bd.get('theory') or 0),
        _txt(entry, 'practical_description'),
        _txt(entry, 'ipe_eval_description'),
        _num(entry, 'ipe_eval_credit'),
        _txt(entry, 'ipe_coord_description'),
        _num(entry, 'ipe_coord_credit'),
        float(bd.get('practical') or 0),
        _txt(entry, 'ewh_description'),
        _num(entry, 'ewh_hours'),
        float(bd.get('ewh') or 0),
        _txt(entry, 'defined_stayback_description'),
        _num(entry, 'defined_stayback_hours'),
        float(bd.get('defined_stayback') or 0),
        _num(entry, 'hod_leave_count'),
        _txt(entry, 'hod_leave_taken'),
        _num(entry, 'hod_leave_credit'),
        _txt(entry, 'hod_error_desc'),
        _num(entry, 'hod_error_credit'),
        _txt(entry, 'hod_delay_desc'),
        _num(entry, 'hod_delay_days'),
        _num(entry, 'hod_delay_credit'),
        _txt(entry, 'hod_comment_desc'),
        _num(entry, 'hod_comment_credit'),
        _txt(entry, 'hod_extra_desc'),
        _num(entry, 'hod_extra_credit'),
        _txt(entry, 'hod_refusal_desc'),
        _num(entry, 'hod_refusal_credit'),
        _num(entry, 'hod_argument_credit'),
        _txt(entry, 'hod_other_hod_initials'),
        _num(entry, 'hod_other_minus'),
        _num(entry, 'hod_other_plus'),
        _attributed_hod_label(entry),
        float(hod_net),
        float(own_total),
        float(hod_positive),
        float(final_total),
        getattr(fac, 'short_name', '') or '',
    ]


def _paint_merged_band(ws, row: int, ranges, fill_map, font, *, upper=False):
    for a, b, text, key in ranges:
        label = text.upper() if upper else text
        fill = fill_map.get(key, FILLS['fac'])
        use_font = font
        if key == 'theory_tot' and font is SUB_HDR:
            use_font = SUB_HDR_WHITE
        _cell(ws, row, a, label, fill, use_font, merge=(row, b) if a != b else None)
        for c in range(a, b + 1):
            cell = ws.cell(row, c)
            cell.fill = fill
            cell.border = THIN
            cell.font = use_font
            cell.alignment = WRAP


def _write_header_rows(ws, title: str, subtitle: str = '') -> int:
    _cell(ws, 1, 1, title, FILLS['title'], WHITE_LG, merge=(1, NCOLS))
    ws.row_dimensions[1].height = 32

    sub_text = subtitle or (
        'L.J. Institute of Engineering and Technology  ·  Credits as per IMP RULES  ·  '
        'Descriptions + full HOD section  ·  TOTAL row at bottom'
    )
    _cell(ws, 2, 1, sub_text, FILLS['sub'], WHITE_MD, merge=(2, NCOLS))
    ws.row_dimensions[2].height = 22

    _paint_merged_band(ws, 3, HEADERS_MAIN, FILLS, SECTION_HDR, upper=True)
    ws.row_dimensions[3].height = 26

    _paint_merged_band(ws, 4, HEADERS_SUB, SUB_BAND, SUB_HDR)
    ws.row_dimensions[4].height = 24

    for col, text, key in COL_LABELS:
        fill = COL_BAND.get(key, FILLS['white'])
        _cell(ws, 5, col, text, fill, HDR)
    ws.row_dimensions[5].height = 44

    for col, w in COL_WIDTHS.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.freeze_panes = 'D6'
    ws.sheet_view.showGridLines = False
    ws.print_title_rows = '1:5'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    return 5


def _write_data_row(ws, r: int, vals: list, alt: bool):
    base = FILLS['alt'] if alt else FILLS['white']
    for c, v in enumerate(vals, start=1):
        if c == TOTAL_COL:
            fill, font = FILLS['total'], TOTAL_FONT
        elif c in CREDIT_COLS:
            fill, font = FILLS['credit_hi'], CREDIT_FONT
        else:
            fill, font = base, BODY_BOLD if c in (1, 2, 3) else BODY
        align = LEFT if c in LEFT_COLS else WRAP
        _cell(ws, r, c, v, fill, font, align=align)
    ws.row_dimensions[r].height = 28


def _write_total_row(ws, hdr: int, n_fac: int, *, label: str = 'TOTAL'):
    """Last row: TOTAL label + SUM formulas for numeric columns."""
    tot_row = hdr + n_fac + 1
    start_data = hdr + 1
    end_data = hdr + n_fac
    _cell(ws, tot_row, 1, label, FILLS['total'], TOTAL_FONT, merge=(tot_row, 3))
    for c in range(1, NCOLS + 1):
        cell = ws.cell(tot_row, c)
        cell.fill = FILLS['total']
        cell.border = THIN
        cell.font = TOTAL_FONT
        cell.alignment = WRAP
    if n_fac > 0:
        for c in sorted(SUM_COLS):
            letter = get_column_letter(c)
            cell = ws.cell(tot_row, c, f'=SUM({letter}{start_data}:{letter}{end_data})')
            cell.number_format = '0.0000'
            cell.font = TOTAL_FONT
            cell.fill = FILLS['total']
            cell.border = THIN
            cell.alignment = WRAP
    ws.row_dimensions[tot_row].height = 26
    return tot_row


def _join_text(parts: list[str]) -> str:
    seen = []
    for p in parts:
        p = (p or '').strip()
        if p and p not in seen:
            seen.append(p)
    return ' | '.join(seen)


def _aggregate_entry_for_compile(entries_map, fac_pk, days):
    """Sum numeric fields and join text/HOD description fields across days."""
    num: dict = {}
    text_parts: dict[str, list[str]] = {k: [] for k in TEXT_AGG_FIELDS}
    attributed_labels: list[str] = []
    for d in days:
        e = entries_map.get((fac_pk, d))
        if not e:
            continue
        vals = values_from_entry(e)
        for k, v in vals.items():
            try:
                num[k] = (num.get(k) or Decimal('0')) + Decimal(str(v or 0))
            except Exception:
                pass
        for k in NUM_AGG_FIELDS:
            if k in vals:
                continue
            try:
                num[k] = (num.get(k) or Decimal('0')) + Decimal(str(getattr(e, k, 0) or 0))
            except Exception:
                pass
        for k in TEXT_AGG_FIELDS:
            text_parts[k].append(_txt(e, k))
        lab = _attributed_hod_label(e)
        if lab:
            attributed_labels.append(lab)

    fake_kw = {k: num.get(k, 0) for k in NUM_AGG_FIELDS}
    for k in TEXT_AGG_FIELDS:
        fake_kw[k] = _join_text(text_parts[k])
    fake = SimpleNamespace(**fake_kw)
    # attributed_hod label via fake attribute used by _attributed_hod_label
    if attributed_labels:
        fake.attributed_hod = SimpleNamespace(
            short_name=_join_text(attributed_labels),
            full_name='',
        )
    else:
        fake.attributed_hod = None
    return fake, breakdown_from_values(num)


def _write_daily_sheet(
    wb,
    dept,
    d: date,
    faculties,
    entries_by_fid: dict,
    inst: str,
    attr_map: dict | None = None,
    *,
    scope_label: str | None = None,
    hod_keys: set[str] | None = None,
):
    attr_map = attr_map or {}
    name = _sheet_name_for_date(d)
    base = name
    n = 2
    while name in wb.sheetnames:
        name = f'{base}_{n}'[:31]
        n += 1
    ws = wb.create_sheet(title=name[:31])
    label = (scope_label or dept.name or '').strip() or dept.name
    title = f'EXAM CREDIT DR  ·  {d.strftime("%d %b %Y (%a)")}  ·  {label}  ·  {inst}'
    hdr = _write_header_rows(ws, title)
    for i, fac in enumerate(faculties, start=1):
        entry = entries_by_fid.get(fac.pk)
        bd = breakdown_from_values(values_from_entry(entry) if entry else {})
        plus = attr_map.get(fac.pk, Decimal('0')) or Decimal('0')
        vals = _row_values(i, fac, entry, bd, plus, hod_keys=hod_keys)
        _write_data_row(ws, hdr + i, vals, alt=(i % 2 == 0))
    _write_total_row(ws, hdr, len(faculties))


def _write_compile_sheet(
    wb,
    dept,
    week: dict,
    faculties,
    entries_map: dict,
    inst: str,
    attr_map_by_date: dict | None = None,
    *,
    sheet_title: str = 'COMPILE',
    banner_title: str | None = None,
    banner_subtitle: str | None = None,
    scope_label: str | None = None,
    hod_keys: set[str] | None = None,
):
    attr_map_by_date = attr_map_by_date or {}
    days = week.get('days') or []
    label = (scope_label or dept.name or '').strip() or dept.name
    title = banner_title or (
        f'EXAM CREDIT DR COMPILE  ·  Week {week.get("week")}  ·  {label}  ·  {inst}'
    )
    subtitle = banner_subtitle or (
        f'{days[0].strftime("%d %b %Y")} – {days[-1].strftime("%d %b %Y")}  ·  '
        'Descriptions + full HOD section  ·  TOTAL row at bottom'
        if days
        else 'Descriptions + full HOD section  ·  TOTAL row at bottom'
    )
    name = sheet_title[:31]
    n = 2
    while name in wb.sheetnames:
        name = f'{sheet_title[:28]}_{n}'[:31]
        n += 1
    ws = wb.create_sheet(title=name)
    hdr = _write_header_rows(ws, title, subtitle)

    for i, fac in enumerate(faculties, start=1):
        fake, bd = _aggregate_entry_for_compile(entries_map, fac.pk, days)
        plus = Decimal('0')
        for d in days:
            plus += attr_map_by_date.get((fac.pk, d), Decimal('0')) or Decimal('0')
        row_vals = _row_values(i, fac, fake, bd, plus, hod_keys=hod_keys)
        _write_data_row(ws, hdr + i, row_vals, alt=(i % 2 == 0))
    week_no = week.get('week') or 0
    tot_label = 'RANGE TOTAL' if week_no == 0 else 'WEEKLY TOTAL'
    _write_total_row(ws, hdr, len(faculties), label=tot_label)


def build_exam_credit_dr_workbook(
    dept,
    faculties,
    entries,
    days: list[date],
    week: dict | None = None,
    *,
    scope_label: str | None = None,
    hod_keys: set[str] | None = None,
) -> Workbook:
    inst = ''
    if getattr(dept, 'institute_semester', None):
        inst = dept.institute_semester.label
    label = (scope_label or '').strip() or None

    period = None
    try:
        from core.exam_credit_dr_hod import build_hod_attribution_for_date
        from core.models import ExamCreditDrPeriod

        period = ExamCreditDrPeriod.objects.filter(department=dept).first()
    except Exception:
        build_hod_attribution_for_date = None  # type: ignore

    entries_by_date_fid: dict[date, dict] = {}
    entries_map: dict[tuple, object] = {}
    for e in entries:
        entries_by_date_fid.setdefault(e.report_date, {})[e.faculty_id] = e
        entries_map[(e.faculty_id, e.report_date)] = e

    attr_map_by_date: dict[tuple, Decimal] = {}
    if build_hod_attribution_for_date:
        for d in days:
            day_map, _ = build_hod_attribution_for_date(dept, d, period)
            for fac_id, plus in day_map.items():
                attr_map_by_date[(fac_id, d)] = plus

    if hod_keys is None:
        from core.exam_credit_dr_hod import assigned_hod_merge_keys_for_departments

        hod_keys = assigned_hod_merge_keys_for_departments([getattr(dept, 'pk', None)])

    wb = Workbook()
    _write_rules_sheet(wb)
    for d in days:
        day_attr = {fac_id: plus for (fac_id, day), plus in attr_map_by_date.items() if day == d}
        _write_daily_sheet(
            wb,
            dept,
            d,
            faculties,
            entries_by_date_fid.get(d, {}),
            inst,
            attr_map=day_attr,
            scope_label=label,
            hod_keys=hod_keys,
        )
    if week is not None:
        _write_compile_sheet(
            wb,
            dept,
            week,
            faculties,
            entries_map,
            inst,
            attr_map_by_date=attr_map_by_date,
            scope_label=label,
            hod_keys=hod_keys,
        )
    return wb


def build_exam_credit_dr_multi_week_workbook(
    dept,
    faculties,
    entries,
    weeks: list[dict],
    *,
    scope_label: str | None = None,
    hod_keys: set[str] | None = None,
) -> Workbook:
    weeks = [w for w in (weeks or []) if w.get('days')]
    if not weeks:
        wb = Workbook()
        ws = wb.active
        ws.title = 'Compile'
        ws.cell(1, 1, 'No weeks selected.')
        return wb

    all_days: list[date] = []
    seen_days: set[date] = set()
    for w in weeks:
        for d in w['days']:
            if d not in seen_days:
                seen_days.add(d)
                all_days.append(d)
    all_days.sort()

    inst = ''
    if getattr(dept, 'institute_semester', None):
        inst = dept.institute_semester.label
    label = (scope_label or '').strip() or dept.name

    period = None
    try:
        from core.exam_credit_dr_hod import build_hod_attribution_for_date
        from core.models import ExamCreditDrPeriod

        period = ExamCreditDrPeriod.objects.filter(department=dept).first()
    except Exception:
        build_hod_attribution_for_date = None  # type: ignore

    entries_by_date_fid: dict[date, dict] = {}
    entries_map: dict[tuple, object] = {}
    for e in entries:
        entries_by_date_fid.setdefault(e.report_date, {})[e.faculty_id] = e
        entries_map[(e.faculty_id, e.report_date)] = e

    attr_map_by_date: dict[tuple, Decimal] = {}
    if build_hod_attribution_for_date:
        for d in all_days:
            day_map, _ = build_hod_attribution_for_date(dept, d, period)
            for fac_id, plus in day_map.items():
                attr_map_by_date[(fac_id, d)] = plus

    if hod_keys is None:
        from core.exam_credit_dr_hod import assigned_hod_merge_keys_for_departments

        hod_keys = assigned_hod_merge_keys_for_departments([getattr(dept, 'pk', None)])

    wb = Workbook()
    _write_rules_sheet(wb)
    used = {'IMP RULES', 'COMPILE'}
    for w in weeks:
        week_no = w.get('week') or 0
        mon = w['monday'].strftime('%d%b')
        sat = w['saturday'].strftime('%d%b')
        for d in w['days']:
            day_attr = {fac_id: plus for (fac_id, day), plus in attr_map_by_date.items() if day == d}
            _write_daily_sheet(
                wb,
                dept,
                d,
                faculties,
                entries_by_date_fid.get(d, {}),
                inst,
                attr_map=day_attr,
                scope_label=label,
                hod_keys=hod_keys,
            )
        wk_sheet = f'WK{week_no} {mon}-{sat}'[:31]
        n = 2
        while wk_sheet.upper() in {s.upper() for s in used} or wk_sheet in wb.sheetnames:
            wk_sheet = f'WK{week_no}_{n}'[:31]
            n += 1
        used.add(wk_sheet)
        _write_compile_sheet(
            wb,
            dept,
            w,
            faculties,
            entries_map,
            inst,
            attr_map_by_date=attr_map_by_date,
            sheet_title=wk_sheet,
            banner_title=(f'EXAM CREDIT DR  ·  WEEK {week_no}  ·  {label}  ·  {inst}'),
            scope_label=label,
            hod_keys=hod_keys,
        )

    grand = {
        'year': all_days[0].year,
        'week': 0,
        'monday': all_days[0],
        'saturday': all_days[-1],
        'days': all_days,
    }
    week_labels = ', '.join(f'W{w.get("week")}' for w in weeks)
    _write_compile_sheet(
        wb,
        dept,
        grand,
        faculties,
        entries_map,
        inst,
        attr_map_by_date=attr_map_by_date,
        sheet_title='COMPILE',
        banner_title=f'EXAM CREDIT DR COMPILE  ·  {label}  ·  {len(weeks)} week(s): {week_labels}',
        banner_subtitle=(
            f'{all_days[0].strftime("%d %b %Y")} – {all_days[-1].strftime("%d %b %Y")}  ·  '
            'Descriptions + full HOD section  ·  TOTAL row at bottom'
        ),
        scope_label=label,
        hod_keys=hod_keys,
    )
    return wb


def workbook_response(wb: Workbook, filename: str) -> HttpResponse:
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    resp = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{filename}"'
    return resp
