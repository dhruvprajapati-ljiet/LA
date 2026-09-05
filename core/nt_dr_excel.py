"""Excel export for Non-Teaching Daily Report (daily sheets + weekly compile)."""
from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal
from io import BytesIO

from django.http import HttpResponse
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from types import SimpleNamespace

from core.nt_dr_credits import RULES, breakdown_from_values, hod_attributed_minus, values_from_entry
from core.nt_dr_faculty import (
    dedupe_faculties_by_short_name,
    faculty_ids_by_short_name,
    faculty_merge_key,
    pick_faculty_rep,
)


def _build_attribution_map(entries: list, default_hod_id: int | None) -> dict[int, Decimal]:
    """faculty_id → plus credit earned by being the attributed HOD for other faculty's minus."""
    totals: dict[int, Decimal] = {}
    for e in entries:
        vals = values_from_entry(e)
        minus = hod_attributed_minus(vals)
        if minus <= 0:
            continue
        hod_id = getattr(e, 'attributed_hod_id', None) or default_hod_id
        if not hod_id:
            continue
        totals[hod_id] = totals.get(hod_id, Decimal('0')) + minus
    return totals


THIN = Border(
    left=Side(style='thin', color='334155'),
    right=Side(style='thin', color='334155'),
    top=Side(style='thin', color='334155'),
    bottom=Side(style='thin', color='334155'),
)
WRAP = Alignment(wrap_text=True, vertical='center', horizontal='center')
LEFT = Alignment(wrap_text=True, vertical='center', horizontal='left')

FILLS = {
    'title': PatternFill('solid', fgColor='1E293B'),
    'sub': PatternFill('solid', fgColor='334155'),
    'fac': PatternFill('solid', fgColor='FDE68A'),
    'load': PatternFill('solid', fgColor='FBCFE8'),
    'parent': PatternFill('solid', fgColor='BAE6FD'),
    'follow': PatternFill('solid', fgColor='BBF7D0'),
    'sif': PatternFill('solid', fgColor='FEF08A'),
    'ewh': PatternFill('solid', fgColor='FED7AA'),
    'aoa': PatternFill('solid', fgColor='FECACA'),
    'hod': PatternFill('solid', fgColor='FCA5A5'),
    'total': PatternFill('solid', fgColor='C4B5FD'),
    'white': PatternFill('solid', fgColor='FFFFFF'),
    'alt': PatternFill('solid', fgColor='F8FAFC'),
    'rules': PatternFill('solid', fgColor='DBEAFE'),
}

WHITE = Font(color='FFFFFF', bold=True, size=10, name='Calibri')
WHITE_LG = Font(color='FFFFFF', bold=True, size=14, name='Calibri')
HDR = Font(bold=True, size=8, name='Calibri', color='0F172A')
BODY = Font(size=9, name='Calibri', color='0F172A')
RED = Font(bold=True, size=7, name='Calibri', color='B91C1C')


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
                ws.cell(rr, cc).border = border
                if fill:
                    ws.cell(rr, cc).fill = fill
    return cell


def iso_weeks_in_range(start: date, end: date) -> list[dict]:
    weeks = []
    seen = set()
    d = start
    while d <= end:
        iso = d.isocalendar()
        key = (iso.year, iso.week)
        if key not in seen:
            seen.add(key)
            mon = d - timedelta(days=d.weekday())
            sat = mon + timedelta(days=5)
            sun = mon + timedelta(days=6)
            days = []
            cur = mon
            while cur <= sun:
                if start <= cur <= end:
                    days.append(cur)
                cur += timedelta(days=1)
            weeks.append(
                {
                    'year': iso.year,
                    'week': iso.week,
                    'label': f'Week {iso.week} ({mon.strftime("%d-%m-%Y")} to {sat.strftime("%d-%m-%Y")})',
                    'monday': mon,
                    'saturday': sat,
                    'days': days,
                }
            )
        d += timedelta(days=1)
    return weeks


def _sheet_name_for_date(d: date) -> str:
    return d.strftime('%d %b %a').upper().replace(' 0', ' ')


def _write_rules_sheet(wb: Workbook):
    ws = wb.active
    ws.title = 'IMP RULES'
    _cell(ws, 1, 1, 'IMP LJU RULES FOR DR ENTRY', FILLS['title'], WHITE_LG, merge=(1, 3))
    ws.row_dimensions[1].height = 28
    _cell(ws, 2, 1, '#', FILLS['sub'], WHITE)
    _cell(ws, 2, 2, 'Activity', FILLS['sub'], WHITE)
    _cell(ws, 2, 3, 'Credit calculation', FILLS['sub'], WHITE)
    for rule in RULES:
        r = rule['n'] + 2
        _cell(ws, r, 1, rule['n'], FILLS['rules'], HDR)
        _cell(ws, r, 2, rule['name'], FILLS['rules'], HDR, LEFT)
        _cell(ws, r, 3, rule['logic'], FILLS['white'], BODY, LEFT)
        ws.row_dimensions[r].height = 36
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 36
    ws.column_dimensions['C'].width = 88
    ws.freeze_panes = 'A3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


# Column map for daily sheet (1-based)
# 1 Sr, 2 Name, 3 DOJ, 4 Mobile, 5 Initials,
# 6 Load hours, 7 Load credit,
# 8 rolls, 9 names, 10 contacts, 11 HV mother, 12 HV father, 13 HV expired, 14 PTM, 15 Parent credit,
# 16 LA recv, 17 LA not, 18 Other recv, 19 Other not, 20 SMS, 21 Follow credit,
# 22 Counsel, 23 Hard, 24 Soft, 25 SIP hrs, 26 SIF credit,
# 27 EWH desc, 28 EWH hrs, 29 EWH credit,
# 30 AOA defined desc, 31 AOA defined cr, 32 AOA undef desc, 33 AOA undef hrs, 34 AOA credit,
# 35–50 Once in semester NT DR (BOS + EOS incl. weekly att. & daily absent report),
# 51 Leave count, 52 Leave description, 53 Leave credit, 54–66 HOD …, 67 Total NT, 68 Initials

NCOLS = 68

HEADERS_ROW3 = [
    (1, 1, 'Sr', 'fac'),
    (2, 4, 'Faculty details', 'fac'),
    (5, 5, 'Faculty initials', 'fac'),
    (6, 7, 'Load adjustment done', 'load'),
    (8, 15, 'Parent interaction', 'parent'),
    (16, 21, 'Follow up (less attendance / any other / SMS)', 'follow'),
    (22, 26, 'SIF credit', 'sif'),
    (27, 29, 'Extra working hours', 'ewh'),
    (30, 34, 'Any other activity', 'aoa'),
    (35, 50, 'Once in semester NT DR', 'once_sem'),
    (51, 66, 'HOD section', 'hod'),
    (67, 68, 'Summary', 'total'),
]

SUB_HEADERS = [
    (1, 'Sr No.'),
    (2, 'Name'),
    (3, 'DOJ'),
    (4, 'Mobile'),
    (5, 'Initials'),
    (6, 'No. of lecture\nadjustment\n(0.1 each)'),
    (7, 'Credit'),
    (8, 'Division / Roll No.\nof Home Visit / PTM'),
    (9, 'Name of student'),
    (10, 'Contact No.'),
    (11, 'Home visit\nMother (1.0)'),
    (12, 'Home visit\nFather (1.5)'),
    (13, 'Mother + Father\nexpired (1.5)'),
    (14, 'Personal discussion\nin institute (0.25)'),
    (15, 'Parent credit'),
    (16, 'Less att.\nReceived'),
    (17, 'Less att.\nNot received'),
    (18, 'Other reason\nReceived'),
    (19, 'Other reason\nNot received'),
    (20, 'SMS sent\n(/60)'),
    (21, 'Follow-up credit'),
    (22, 'Counseling\ncredit'),
    (23, 'Hardcopy SIF\ncredit'),
    (24, 'Softcopy SIF\ncredit'),
    (25, ''),
    (26, 'SIF credit'),
    (27, 'Activity description'),
    (28, 'Total hours\n(1 = 5 hrs)'),
    (29, 'Credit'),
    (30, 'Defined (LJU rules)\ndescription'),
    (31, 'Defined credit'),
    (32, 'Not defined\ndescription'),
    (33, 'Hours\n(1 = 3 hrs)'),
    (34, 'Activity credit'),
    (35, 'Practice book\ncredit'),
    (36, 'Timetable prep\ncredit (LJU)'),
    (37, 'Begin-sem credit'),
    (38, 'Individual projects\n(0.025 each)'),
    (39, 'Group projects\n(0.025 each)'),
    (40, 'Softcopy att.\neffective load'),
    (41, 'Softcopy credit\n(load × 0.02)'),
    (42, 'Daily absent\nentry value'),
    (43, 'Daily absent\ncredit (÷75)'),
    (44, 'Weekly att.\ncompile weeks'),
    (45, 'Weekly att.\ncredit (15m/wk)'),
    (46, 'Daily absent\nreport days'),
    (47, 'Daily absent\nreport credit'),
    (48, 'PhD / BE-BTech\ncredit'),
    (49, 'GTU marks\nentries'),
    (50, 'Once-in-sem\ncredit'),
    (51, 'No. of\nleave'),
    (52, 'Leave\ndescription'),
    (53, 'Leave\ncredit'),
    (54, 'Error in work\ndescription'),
    (55, 'Error minus credit'),
    (56, 'Delay description'),
    (57, 'Delay days'),
    (58, 'Delay minus credit'),
    (59, 'HOD comment'),
    (60, 'Comment minus'),
    (61, 'Extra work by HOD'),
    (62, 'Extra plus credit'),
    (63, 'Other HOD initials'),
    (64, 'Other HOD minus'),
    (65, 'Other HOD plus'),
    (66, 'HOD net credit'),
    (67, 'Total NT credit'),
    (68, 'Faculty initials'),
]

COL_WIDTHS = {
    1: 6, 2: 22, 3: 12, 4: 14, 5: 10,
    6: 12, 7: 10,
    8: 18, 9: 18, 10: 14, 11: 12, 12: 12, 13: 14, 14: 14, 15: 12,
    16: 12, 17: 12, 18: 12, 19: 12, 20: 10, 21: 12,
    22: 12, 23: 12, 24: 12, 25: 12, 26: 12,
    27: 22, 28: 12, 29: 10,
    30: 18, 31: 12, 32: 18, 33: 10, 34: 12,
    35: 12, 36: 12, 37: 12,
    38: 12, 39: 12, 40: 12, 41: 12, 42: 12, 43: 12, 44: 12, 45: 12, 46: 12, 47: 12,
    48: 12, 49: 10, 50: 12,
    51: 10, 52: 16, 53: 10, 54: 16, 55: 12, 56: 16, 57: 10, 58: 12,
    59: 16, 60: 12, 61: 16, 62: 12, 63: 12, 64: 12, 65: 12, 66: 12,
    67: 14, 68: 12,
}

FILLS['bos'] = PatternFill('solid', fgColor='FDBA74')
FILLS['eos'] = PatternFill('solid', fgColor='C4B5FD')
FILLS['once_sem'] = PatternFill('solid', fgColor='C4B5FD')

SUB_FILL_BY_COL = {}
for a, b, _t, key in HEADERS_ROW3:
    for c in range(a, b + 1):
        SUB_FILL_BY_COL[c] = FILLS[key]


_MERGE_INT_FIELDS = (
    'home_visit_mother_count',
    'home_visit_father_count',
    'home_visit_mother_father_expired_count',
    'ptm_count',
    'fu_la_received',
    'fu_la_not_received',
    'fu_other_received',
    'fu_other_not_received',
    'fu_sms_count',
    'eos_indiv_projects_count',
    'eos_group_projects_count',
    'eos_gtu_marks_count',
    'eos_weekly_attendance_weeks',
    'eos_daily_absent_report_days',
    'hod_leave_count',
    'hod_delay_days',
)
_MERGE_DEC_FIELDS = (
    'load_adj_hours',
    'sif_counseling_credit',
    'sif_hardcopy_credit',
    'sif_softcopy_credit',
    'ewh_hours',
    'aoa_defined_credit',
    'aoa_undefined_hours',
    'bos_practice_book_credit',
    'bos_timetable_prep_credit',
    'eos_softcopy_attendance_load',
    'eos_daily_absent_entry',
    'eos_phd_btech_credit',
    'hod_leave_credit',
    'hod_error_credit',
    'hod_delay_credit',
    'hod_comment_credit',
    'hod_extra_credit',
    'hod_other_minus',
    'hod_other_plus',
)
_MERGE_TEXT_FIELDS = (
    'pi_roll_nos',
    'pi_student_names',
    'pi_contacts',
    'home_visit_details',
    'ewh_description',
    'aoa_defined_desc',
    'aoa_undefined_desc',
    'hod_leave_taken',
    'hod_error_desc',
    'hod_delay_desc',
    'hod_comment_desc',
    'hod_extra_desc',
    'hod_other_hod_initials',
)


def merge_nt_dr_entries(tagged_entries: list[tuple]) -> object | None:
    """Merge NT DR rows for the same faculty across departments (tagged_entries: [(entry, dept_name), ...])."""
    tagged_entries = [(e, dn) for e, dn in tagged_entries if e]
    if not tagged_entries:
        return None
    if len(tagged_entries) == 1:
        return tagged_entries[0][0]
    merged = SimpleNamespace()
    multi = len({dn for _, dn in tagged_entries}) > 1
    for field in _MERGE_INT_FIELDS:
        setattr(merged, field, sum(int(getattr(e, field, 0) or 0) for e, _ in tagged_entries))
    for field in _MERGE_DEC_FIELDS:
        total = Decimal('0')
        for e, _ in tagged_entries:
            total += Decimal(str(getattr(e, field, 0) or 0))
        setattr(merged, field, total)
    for field in _MERGE_TEXT_FIELDS:
        parts = []
        for e, dept_name in tagged_entries:
            v = (getattr(e, field, '') or '').strip()
            if not v:
                continue
            parts.append(f'[{dept_name}] {v}' if multi else v)
        setattr(merged, field, '\n'.join(parts))
    return merged


class _DeptTitle:
    """Minimal department-like object for combined workbook titles."""

    def __init__(self, name: str, institute_semester=None):
        self.name = name
        self.institute_semester = institute_semester


def _write_daily_sheet(
    wb: Workbook,
    dept,
    report_date: date,
    faculties,
    entries_by_fid: dict,
    inst_label: str,
    attr_map: dict | None = None,
    faculty_display_names: dict | None = None,
):
    name = _sheet_name_for_date(report_date)
    used = {ws.title for ws in wb.worksheets}
    base = name[:28]
    title = base
    n = 1
    while title in used:
        n += 1
        title = f'{base[:26]}_{n}'
    ws = wb.create_sheet(title)
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '1:4'
    ws.freeze_panes = 'F5'

    _cell(
        ws,
        1,
        1,
        f'DAILY REPORT (NON-TEACHING)  ·  {dept.name}  ·  {inst_label}  ·  {report_date.strftime("%d %b %Y, %A")}',
        FILLS['title'],
        WHITE_LG,
        merge=(1, NCOLS),
    )
    ws.row_dimensions[1].height = 26
    _cell(
        ws,
        2,
        1,
        'L.J. Institute of Engineering and Technology  ·  Credits auto-calculated as per IMP RULES',
        FILLS['sub'],
        WHITE,
        merge=(2, NCOLS),
    )
    ws.row_dimensions[2].height = 18

    for a, b, text, key in HEADERS_ROW3:
        _cell(ws, 3, a, text.upper(), FILLS[key], HDR, merge=(3, b) if a != b else None)
        if a != b:
            for c in range(a, b + 1):
                ws.cell(3, c).fill = FILLS[key]
                ws.cell(3, c).border = THIN
    ws.row_dimensions[3].height = 22

    for col, text in SUB_HEADERS:
        _cell(ws, 4, col, text, SUB_FILL_BY_COL[col], HDR)
    ws.row_dimensions[4].height = 48

    for col, w in COL_WIDTHS.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    for i, fac in enumerate(faculties, start=1):
        r = 4 + i
        entry = entries_by_fid.get(fac.pk)
        bd = breakdown_from_values(values_from_entry(entry) if entry else {})
        attributed_plus = (attr_map or {}).get(fac.pk, Decimal('0'))
        total_with_hod = bd['total'] + attributed_plus
        fill = FILLS['alt'] if i % 2 == 0 else FILLS['white']
        doj = fac.date_of_joining.strftime('%d-%m-%Y') if fac.date_of_joining else ''
        display_name = (faculty_display_names or {}).get(fac.pk) or fac.full_name
        vals = {
            1: i,
            2: display_name,
            3: doj,
            4: fac.mobile_no or '',
            5: fac.short_name,
            6: float(entry.load_adj_hours) if entry else 0,
            7: float(bd['load']),
            8: (entry.pi_roll_nos if entry else '') or '',
            9: (entry.pi_student_names if entry else '') or '',
            10: (entry.pi_contacts if entry else '') or '',
            11: entry.home_visit_mother_count if entry else 0,
            12: entry.home_visit_father_count if entry else 0,
            13: entry.home_visit_mother_father_expired_count if entry else 0,
            14: entry.ptm_count if entry else 0,
            15: float(bd['parent']),
            16: entry.fu_la_received if entry else 0,
            17: entry.fu_la_not_received if entry else 0,
            18: entry.fu_other_received if entry else 0,
            19: entry.fu_other_not_received if entry else 0,
            20: entry.fu_sms_count if entry else 0,
            21: float(bd['followup']),
            22: float(entry.sif_counseling_credit) if entry else 0,
            23: float(entry.sif_hardcopy_credit) if entry else 0,
            24: float(entry.sif_softcopy_credit) if entry else 0,
            25: 0,
            26: float(bd['sif']),
            27: (entry.ewh_description if entry else '') or '',
            28: float(entry.ewh_hours) if entry else 0,
            29: float(bd['ewh']),
            30: (entry.aoa_defined_desc if entry else '') or '',
            31: float(entry.aoa_defined_credit) if entry else 0,
            32: (entry.aoa_undefined_desc if entry else '') or '',
            33: float(entry.aoa_undefined_hours) if entry else 0,
            34: float(bd['aoa']),
            35: float(entry.bos_practice_book_credit) if entry else 0,
            36: float(entry.bos_timetable_prep_credit) if entry else 0,
            37: float(bd['bos']),
            38: entry.eos_indiv_projects_count if entry else 0,
            39: entry.eos_group_projects_count if entry else 0,
            40: float(entry.eos_softcopy_attendance_load) if entry else 0,
            41: float(bd['eos_softcopy']),
            42: float(entry.eos_daily_absent_entry) if entry else 0,
            43: float(bd['eos_daily_absent']),
            44: entry.eos_weekly_attendance_weeks if entry else 0,
            45: float(bd['eos_weekly_att']),
            46: entry.eos_daily_absent_report_days if entry else 0,
            47: float(bd['eos_daily_report']),
            48: float(entry.eos_phd_btech_credit) if entry else 0,
            49: entry.eos_gtu_marks_count if entry else 0,
            50: float(bd['once_sem']),
            51: entry.hod_leave_count if entry else 0,
            52: (entry.hod_leave_taken if entry else '') or '',
            53: float(entry.hod_leave_credit) if entry else 0,
            54: (entry.hod_error_desc if entry else '') or '',
            55: float(entry.hod_error_credit) if entry else 0,
            56: (entry.hod_delay_desc if entry else '') or '',
            57: entry.hod_delay_days if entry else 0,
            58: float(entry.hod_delay_credit) if entry else 0,
            59: (entry.hod_comment_desc if entry else '') or '',
            60: float(entry.hod_comment_credit) if entry else 0,
            61: (entry.hod_extra_desc if entry else '') or '',
            62: float(entry.hod_extra_credit) if entry else 0,
            63: (entry.hod_other_hod_initials if entry else '') or '',
            64: float(entry.hod_other_minus) if entry else 0,
            65: float(entry.hod_other_plus) if entry else 0,
            66: float(bd['hod_credit']),
            67: float(total_with_hod),
            68: fac.short_name,
        }
        for c, v in vals.items():
            cell = _cell(ws, r, c, v, fill, BODY, LEFT if c in (2, 8, 9, 27, 30, 32, 52, 54, 56, 59, 61) else WRAP)
            if c in (7, 15, 21, 26, 29, 34, 37, 41, 43, 45, 47, 48, 50, 66, 67):
                cell.font = Font(bold=True, size=9, name='Calibri', color='0F172A')
                cell.number_format = '0.00'
        ws.row_dimensions[r].height = 32

    tot_row = 5 + len(faculties)
    _cell(ws, tot_row, 1, 'TOTAL', FILLS['total'], HDR, merge=(tot_row, 5))
    for c in range(1, NCOLS + 1):
        ws.cell(tot_row, c).fill = FILLS['total']
        ws.cell(tot_row, c).border = THIN
        ws.cell(tot_row, c).font = HDR
    # SUM columns: all numeric data columns (count + credit)
    _DAILY_SUM_COLS = {
        6, 7,
        11, 12, 13, 14, 15,
        16, 17, 18, 19, 20, 21,
        22, 23, 24, 25, 26,
        28, 29,
        31, 33, 34,
        35, 36, 37,
        38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50,
        53, 55, 57, 58, 60, 62, 64, 65, 66, 67,
    }
    start_data = 5
    end_data = 4 + len(faculties)
    if faculties:
        for c in sorted(_DAILY_SUM_COLS):
            letter = get_column_letter(c)
            cell = ws.cell(tot_row, c, f'=SUM({letter}{start_data}:{letter}{end_data})')
            cell.number_format = '0.00'
            cell.font = HDR
            cell.fill = FILLS['total']
            cell.border = THIN
            cell.alignment = WRAP
    ws.auto_filter.ref = f'A4:{get_column_letter(NCOLS)}{end_data if faculties else 4}'
    return ws


def _week_range_label(week: dict) -> str:
    mon = week['monday'].strftime('%d %b %Y')
    sat = week['saturday'].strftime('%d %b %Y')
    return f'{mon}  –  {sat}'


def _write_compile_sheet(
    wb: Workbook,
    dept,
    week: dict,
    faculties,
    entries_map: dict,
    inst_label: str,
    attr_map_by_date: dict | None = None,
    faculty_display_names: dict | None = None,
):
    """
    Compile sheet: same column structure as daily sheets (NCOLS=62),
    but values are summed / combined across all days in the week.
    Text fields (roll nos, descriptions) are joined with newlines.
    Numeric fields are summed. HOD text fields show the last non-empty value.
    """
    days = week['days']
    ws = wb.create_sheet(f'(WK {week["week"]}) COMPILE'[:31])
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '1:4'
    ws.freeze_panes = 'F5'

    week_label = _week_range_label(week)
    _cell(
        ws, 1, 1,
        f'NON-TEACHING DR WEEKLY COMPILE  ·  {dept.name}  ·  {inst_label}  ·  ISO Week {week["week"]}  ·  {week_label}',
        FILLS['title'], WHITE_LG, merge=(1, NCOLS),
    )
    ws.row_dimensions[1].height = 26
    _cell(
        ws, 2, 1,
        f'L.J. Institute of Engineering and Technology  ·  Week {week["week"]} combined totals  ·  {", ".join(d.strftime("%d %b %a") for d in days)}',
        FILLS['sub'], WHITE, merge=(2, NCOLS),
    )
    ws.row_dimensions[2].height = 18

    # Row 3 — section headers (same as daily)
    for a, b, text, key in HEADERS_ROW3:
        _cell(ws, 3, a, text.upper(), FILLS[key], HDR, merge=(3, b) if a != b else None)
        if a != b:
            for c in range(a, b + 1):
                ws.cell(3, c).fill = FILLS[key]
                ws.cell(3, c).border = THIN
    ws.row_dimensions[3].height = 22

    # Row 4 — sub-headers (same as daily)
    for col, text in SUB_HEADERS:
        _cell(ws, 4, col, text, SUB_FILL_BY_COL[col], HDR)
    ws.row_dimensions[4].height = 48

    for col, w in COL_WIDTHS.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    # ── Faculty data rows ────────────────────────────────────────
    for i, fac in enumerate(faculties, start=1):
        r = 4 + i
        fill = FILLS['alt'] if i % 2 == 0 else FILLS['white']
        doj = fac.date_of_joining.strftime('%d-%m-%Y') if fac.date_of_joining else ''

        # Aggregate across days
        agg = {k: Decimal('0') for k in (
            'load_adj_hours',
            'home_visit_mother_count', 'home_visit_father_count', 'home_visit_mother_father_expired_count',
            'ptm_count',
            'fu_la_received', 'fu_la_not_received', 'fu_other_received', 'fu_other_not_received', 'fu_sms_count',
            'sif_counseling_credit', 'sif_hardcopy_credit', 'sif_softcopy_credit',
            'ewh_hours', 'aoa_defined_credit', 'aoa_undefined_hours',
            'bos_practice_book_credit', 'bos_timetable_prep_credit',
            'eos_indiv_projects_count', 'eos_group_projects_count', 'eos_softcopy_attendance_load',
            'eos_daily_absent_entry', 'eos_weekly_attendance_weeks', 'eos_daily_absent_report_days',
            'eos_phd_btech_credit', 'eos_gtu_marks_count',
            'hod_leave_count', 'hod_leave_credit', 'hod_error_credit', 'hod_delay_credit', 'hod_comment_credit',
            'hod_extra_credit', 'hod_other_minus', 'hod_other_plus', 'hod_delay_days',
        )}
        txt: dict[str, list[str]] = {k: [] for k in (
            'pi_roll_nos', 'pi_student_names', 'pi_contacts', 'home_visit_details',
            'ewh_description', 'aoa_defined_desc', 'aoa_undefined_desc',
            'hod_leave_taken', 'hod_error_desc', 'hod_delay_desc',
            'hod_comment_desc', 'hod_extra_desc', 'hod_other_hod_initials',
        )}

        for d in days:
            ent = entries_map.get((fac.pk, d))
            if not ent:
                continue
            for k in agg:
                agg[k] += Decimal(str(getattr(ent, k, 0) or 0))
            for k in txt:
                v = (getattr(ent, k, '') or '').strip()
                if v:
                    txt[k].append(v)

        def t(k):
            return '\n'.join(txt[k]) if txt[k] else ''

        bd = breakdown_from_values({**{k: agg[k] for k in agg}})

        # Attributed HOD plus across the week for this faculty
        week_attr = sum(
            (attr_map_by_date or {}).get((fac.pk, d), Decimal('0')) for d in days
        )
        total_week = bd['total'] + Decimal(str(week_attr))

        display_name = (faculty_display_names or {}).get(fac.pk) or fac.full_name
        vals = {
            1: i,
            2: display_name,
            3: doj,
            4: fac.mobile_no or '',
            5: fac.short_name,
            6: float(agg['load_adj_hours']),
            7: float(bd['load']),
            8: t('pi_roll_nos'),
            9: t('pi_student_names'),
            10: t('pi_contacts'),
            11: int(agg['home_visit_mother_count']),
            12: int(agg['home_visit_father_count']),
            13: int(agg['home_visit_mother_father_expired_count']),
            14: int(agg['ptm_count']),
            15: float(bd['parent']),
            16: int(agg['fu_la_received']),
            17: int(agg['fu_la_not_received']),
            18: int(agg['fu_other_received']),
            19: int(agg['fu_other_not_received']),
            20: int(agg['fu_sms_count']),
            21: float(bd['followup']),
            22: float(agg['sif_counseling_credit']),
            23: float(agg['sif_hardcopy_credit']),
            24: float(agg['sif_softcopy_credit']),
            25: 0,
            26: float(bd['sif']),
            27: t('ewh_description'),
            28: float(agg['ewh_hours']),
            29: float(bd['ewh']),
            30: t('aoa_defined_desc'),
            31: float(agg['aoa_defined_credit']),
            32: t('aoa_undefined_desc'),
            33: float(agg['aoa_undefined_hours']),
            34: float(bd['aoa']),
            35: float(agg['bos_practice_book_credit']),
            36: float(agg['bos_timetable_prep_credit']),
            37: float(bd['bos']),
            38: int(agg['eos_indiv_projects_count']),
            39: int(agg['eos_group_projects_count']),
            40: float(agg['eos_softcopy_attendance_load']),
            41: float(bd['eos_softcopy']),
            42: float(agg['eos_daily_absent_entry']),
            43: float(bd['eos_daily_absent']),
            44: int(agg['eos_weekly_attendance_weeks']),
            45: float(bd['eos_weekly_att']),
            46: int(agg['eos_daily_absent_report_days']),
            47: float(bd['eos_daily_report']),
            48: float(agg['eos_phd_btech_credit']),
            49: int(agg['eos_gtu_marks_count']),
            50: float(bd['once_sem']),
            51: int(agg['hod_leave_count']),
            52: t('hod_leave_taken'),
            53: float(agg['hod_leave_credit']),
            54: t('hod_error_desc'),
            55: float(agg['hod_error_credit']),
            56: t('hod_delay_desc'),
            57: int(agg['hod_delay_days']),
            58: float(agg['hod_delay_credit']),
            59: t('hod_comment_desc'),
            60: float(agg['hod_comment_credit']),
            61: t('hod_extra_desc'),
            62: float(agg['hod_extra_credit']),
            63: t('hod_other_hod_initials'),
            64: float(agg['hod_other_minus']),
            65: float(agg['hod_other_plus']),
            66: float(bd['hod_credit']),
            67: float(total_week),
            68: fac.short_name,
        }

        for c, v in vals.items():
            cell = _cell(ws, r, c, v, fill, BODY, LEFT if c in (2, 8, 9, 27, 30, 32, 52, 54, 56, 59, 61) else WRAP)
            if c in (7, 15, 21, 26, 29, 34, 37, 41, 43, 45, 47, 48, 50, 66, 67):
                cell.font = Font(bold=True, size=9, name='Calibri', color='0F172A')
                cell.number_format = '0.00'
        ws.row_dimensions[r].height = 36

    # ── Totals row ───────────────────────────────────────────────
    tot_row = 5 + len(faculties)
    _cell(ws, tot_row, 1, 'WEEKLY TOTAL', FILLS['total'], HDR, merge=(tot_row, 5))
    for c in range(1, NCOLS + 1):
        ws.cell(tot_row, c).fill = FILLS['total']
        ws.cell(tot_row, c).border = THIN
        ws.cell(tot_row, c).font = HDR
    _COMPILE_SUM_COLS = {
        6, 7,
        11, 12, 13, 14, 15,
        16, 17, 18, 19, 20, 21,
        22, 23, 24, 25, 26,
        28, 29,
        31, 33, 34,
        35, 36, 37,
        38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50,
        53, 55, 57, 58, 60, 62, 64, 65, 66, 67,
    }
    start_data = 5
    end_data = 4 + len(faculties)
    if faculties:
        for c in sorted(_COMPILE_SUM_COLS):
            letter = get_column_letter(c)
            cell = ws.cell(tot_row, c, f'=SUM({letter}{start_data}:{letter}{end_data})')
            cell.number_format = '0.00'
            cell.font = HDR
            cell.fill = FILLS['total']
            cell.border = THIN
            cell.alignment = WRAP
    ws.auto_filter.ref = f'A4:{get_column_letter(NCOLS)}{end_data if faculties else 4}'
    return ws


def build_nt_dr_combined_workbook(
    departments,
    faculty_groups: list[dict],
    entries,
    days: list[date],
    week: dict | None = None,
) -> Workbook:
    """Single workbook: all departments on one sheet per day + weekly compile (faculty merged by short name)."""
    inst = ''
    if departments:
        sem = getattr(departments[0], 'institute_semester', None)
        if sem:
            inst = sem.label
    dept_title = _DeptTitle('ALL DEPARTMENTS — COMBINED', getattr(departments[0], 'institute_semester', None) if departments else None)

    entries_list = list(entries)
    entries_by_key_date: dict[tuple[str, date], list[tuple]] = {}
    for e in entries_list:
        fac = getattr(e, 'faculty', None)
        if not fac:
            continue
        key = faculty_merge_key(fac)
        dept_name = e.department.name if getattr(e, 'department', None) else ''
        entries_by_key_date.setdefault((key, e.report_date), []).append((e, dept_name))

    display_names: dict[int, str] = {}
    rep_faculties = []
    for g in faculty_groups:
        rep = g['rep']
        rep_faculties.append(rep)
        if len(g['dept_names']) > 1:
            display_names[rep.pk] = f"{rep.full_name}\n({', '.join(g['dept_names'])})"
        else:
            display_names[rep.pk] = rep.full_name

    attr_map_by_date: dict[tuple[int, date], Decimal] = {}
    try:
        from core.models import NonTeachingDrPeriod
        from core.nt_dr_hod import default_hod_faculty_id

        for dept in departments:
            period = NonTeachingDrPeriod.objects.filter(department=dept).first()
            default_hod_id = default_hod_faculty_id(dept, period)
            for d in days:
                day_entries = [e for e in entries_list if e.department_id == dept.pk and e.report_date == d]
                day_map = _build_attribution_map(day_entries, default_hod_id)
                for fac_id, plus in day_map.items():
                    fac_obj = next((f for g in faculty_groups for f in g['faculties'] if f.pk == fac_id), None)
                    if not fac_obj:
                        from core.models import Faculty as FacModel

                        fac_obj = FacModel.objects.filter(pk=fac_id).only('pk', 'short_name').first()
                        if not fac_obj:
                            continue
                    key = faculty_merge_key(fac_obj)
                    rep = next((g['rep'] for g in faculty_groups if g['key'] == key), None)
                    if not rep:
                        continue
                    attr_map_by_date[(rep.pk, d)] = attr_map_by_date.get((rep.pk, d), Decimal('0')) + plus
    except Exception:
        pass

    entries_map: dict[tuple, object] = {}
    for g in faculty_groups:
        rep = g['rep']
        for d in days:
            tagged = entries_by_key_date.get((g['key'], d), [])
            tagged = [(e, dn) for e, dn in tagged if e.faculty_id in g['faculty_ids']]
            merged = merge_nt_dr_entries(tagged)
            if merged:
                entries_map[(rep.pk, d)] = merged

    wb = Workbook()
    _write_rules_sheet(wb)
    for d in days:
        entries_by_fid = {}
        for g in faculty_groups:
            rep = g['rep']
            tagged = entries_by_key_date.get((g['key'], d), [])
            tagged = [(e, dn) for e, dn in tagged if e.faculty_id in g['faculty_ids']]
            merged = merge_nt_dr_entries(tagged)
            if merged:
                entries_by_fid[rep.pk] = merged
        day_attr = {rep_pk: plus for (rep_pk, day), plus in attr_map_by_date.items() if day == d}
        _write_daily_sheet(
            wb,
            dept_title,
            d,
            rep_faculties,
            entries_by_fid,
            inst,
            attr_map=day_attr,
            faculty_display_names=display_names,
        )
    if week is not None:
        _write_compile_sheet(
            wb,
            dept_title,
            week,
            rep_faculties,
            entries_map,
            inst,
            attr_map_by_date=attr_map_by_date,
            faculty_display_names=display_names,
        )
    return wb


def build_nt_dr_workbook(dept, faculties, entries, days: list[date], week: dict | None = None) -> Workbook:
    inst = ''
    if getattr(dept, 'institute_semester', None):
        inst = dept.institute_semester.label

    period = None
    try:
        from core.models import NonTeachingDrPeriod
        from core.nt_dr_hod import build_hod_attribution_for_date

        period = NonTeachingDrPeriod.objects.filter(department=dept).first()
    except Exception:
        build_hod_attribution_for_date = None  # type: ignore

    entries_by_date_fid: dict[date, dict] = {}
    entries_map: dict[tuple, object] = {}
    entries_by_date: dict[date, list] = {}
    for e in entries:
        entries_by_date_fid.setdefault(e.report_date, {})[e.faculty_id] = e
        entries_map[(e.faculty_id, e.report_date)] = e
        entries_by_date.setdefault(e.report_date, []).append(e)

    # Per-date attribution maps: faculty_id → attributed plus (incl. cross-dept)
    attr_map_by_date: dict[tuple, Decimal] = {}
    if build_hod_attribution_for_date:
        for d in days:
            day_map, _ = build_hod_attribution_for_date(dept, d, period)
            for fac_id, plus in day_map.items():
                attr_map_by_date[(fac_id, d)] = plus
    else:
        default_hod_id = None
        try:
            from core.nt_dr_hod import default_hod_faculty_id

            default_hod_id = default_hod_faculty_id(dept, period)
        except Exception:
            pass
        for d, day_entries in entries_by_date.items():
            day_map = _build_attribution_map(day_entries, default_hod_id)
            for fac_id, plus in day_map.items():
                attr_map_by_date[(fac_id, d)] = plus

    wb = Workbook()
    _write_rules_sheet(wb)
    for d in days:
        day_attr = {fac_id: plus for (fac_id, day), plus in attr_map_by_date.items() if day == d}
        _write_daily_sheet(wb, dept, d, faculties, entries_by_date_fid.get(d, {}), inst, attr_map=day_attr)
    if week is not None:
        _write_compile_sheet(wb, dept, week, faculties, entries_map, inst, attr_map_by_date=attr_map_by_date)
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
