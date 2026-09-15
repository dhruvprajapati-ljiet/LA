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
from core.nt_dr_extra_activity import lines_summary_text, normalize_lines, total_extra_activity_credit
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
# 6 Load adj hours (0.1), 7 Portal hours (0.01), 8 Load credit,
# 9 rolls, 10 names, 11 contacts, 12 HV mother, 13 HV father, 14 HV expired, 15 PTM, 16 Parent credit,
# 17 LA recv, 18 LA not, 19 Other recv, 20 Other not, 21 SMS, 22 Follow credit,
# 23 PR desc, 24 PR recv, 25 PR not, 26 PR SMS, 27 PR credit,
# 28 Counsel, 29 Hard, 30 Soft, 31 SIP hrs, 32 SIF credit,
# 33 EWH desc, 34 EWH hrs, 35 EWH credit,
# 36 AOA defined desc, 37 AOA defined cr, 38 AOA undef desc, 39 AOA undef hrs, 40 AOA credit,
# 41–56 Once in semester NT DR (BOS + EOS incl. weekly att. & daily absent report),
# 57 Leave count, 58 Leave description, 59 Leave credit, 60–72 HOD …,
# 73 Extra Activity details, 74 Extra Activity credit, 75 Total NT, 76 Initials

NCOLS = 76

HEADERS_ROW3 = [
    (1, 1, 'Sr', 'fac'),
    (2, 4, 'Faculty details', 'fac'),
    (5, 5, 'Faculty initials', 'fac'),
    (6, 8, 'Load adjustment done', 'load'),
    (9, 16, 'Parent interaction', 'parent'),
    (17, 22, 'Follow up (less attendance / any other / SMS)', 'follow'),
    (23, 27, 'Follow up (Poor result)', 'follow'),
    (28, 32, 'SIF credit', 'sif'),
    (33, 35, 'Stay back hours', 'ewh'),
    (36, 40, 'Any other activity', 'aoa'),
    (41, 56, 'Once in semester NT DR', 'once_sem'),
    (57, 72, 'HOD section', 'hod'),
    (73, 74, 'Extra Activity NT DR', 'extra_act'),
    (75, 76, 'Summary', 'total'),
]

SUB_HEADERS = [
    (1, 'Sr No.'),
    (2, 'Name'),
    (3, 'DOJ'),
    (4, 'Mobile'),
    (5, 'Initials'),
    (6, 'No. of lecture\nadjustment\n(load adj · 0.1)'),
    (7, 'No. of lecture\nadjustment\n(on portal · 0.01)'),
    (8, 'Credit'),
    (9, 'Division / Roll No.\nof Home Visit / PTM'),
    (10, 'Name of student'),
    (11, 'Contact No.'),
    (12, 'Home visit\nMother (credit)'),
    (13, 'Home visit\nFather (credit)'),
    (14, 'Mother + Father\nexpired (credit)'),
    (15, 'Personal discussion\nin institute (credit)'),
    (16, 'Parent credit'),
    (17, 'Less att.\nReceived'),
    (18, 'Less att.\nNot received'),
    (19, 'Other reason\nReceived'),
    (20, 'Other reason\nNot received'),
    (21, 'SMS sent\n(/60)'),
    (22, 'Follow-up credit'),
    (23, 'Phone call\ndescription\n(Poor result)'),
    (24, 'No. of phone calls\n(Poor result)\nReceived'),
    (25, 'No. of phone calls\n(Poor result)\nNot received'),
    (26, 'No. of SMS done\n(Poor result)'),
    (27, 'Poor result\nfollow-up credit'),
    (28, 'Counseling\ncredit'),
    (29, 'Hardcopy SIF\ncredit'),
    (30, 'Softcopy SIF\ncredit'),
    (31, ''),
    (32, 'SIF credit'),
    (33, 'Stay back\ndescription'),
    (34, 'Stay back hours\n(÷5)'),
    (35, 'Stay back\ncredit'),
    (36, 'Defined (LJU rules)\ndescription'),
    (37, 'Defined credit'),
    (38, 'Not defined\ndescription'),
    (39, 'Hours\n(1 = 3 hrs)'),
    (40, 'Activity credit'),
    (41, 'Practice book\ncredit'),
    (42, 'Timetable prep\ncredit (LJU)'),
    (43, 'Begin-sem credit'),
    (44, 'Individual projects\n(0.025 each)'),
    (45, 'Group projects\n(0.025 each)'),
    (46, 'Softcopy att.\neffective load'),
    (47, 'Softcopy credit\n(load × 0.02)'),
    (48, 'Daily absent\nentry value'),
    (49, 'Daily absent\ncredit (÷75)'),
    (50, 'Weekly att.\ncompile weeks'),
    (51, 'Weekly att.\ncredit (15m/wk)'),
    (52, 'Daily absent\nreport days'),
    (53, 'Daily absent\nreport credit'),
    (54, 'PhD / BE-BTech\ncredit'),
    (55, 'GTU marks\nentries'),
    (56, 'Once-in-sem\ncredit'),
    (57, 'No. of\nleave'),
    (58, 'Leave\ndescription'),
    (59, 'Leave\ncredit'),
    (60, 'Error in work\ndescription'),
    (61, 'Error minus credit'),
    (62, 'Delay description'),
    (63, 'Delay days'),
    (64, 'Delay minus credit'),
    (65, 'HOD comment'),
    (66, 'Comment minus'),
    (67, 'Extra work by HOD'),
    (68, 'Extra plus credit'),
    (69, 'Other HOD initials'),
    (70, 'Other HOD minus'),
    (71, 'Other HOD plus'),
    (72, 'HOD net credit'),
    (73, 'Extra Activity\ndetails'),
    (74, 'Extra Activity\ncredit'),
    (75, 'Total NT credit'),
    (76, 'Faculty initials'),
]

COL_WIDTHS = {
    1: 6, 2: 22, 3: 12, 4: 14, 5: 10,
    6: 12, 7: 12, 8: 10,
    9: 18, 10: 18, 11: 14, 12: 12, 13: 12, 14: 14, 15: 14, 16: 12,
    17: 12, 18: 12, 19: 12, 20: 12, 21: 10, 22: 12,
    23: 18, 24: 12, 25: 12, 26: 12, 27: 12,
    28: 12, 29: 12, 30: 12, 31: 12, 32: 12,
    33: 22, 34: 12, 35: 10,
    36: 18, 37: 12, 38: 18, 39: 10, 40: 12,
    41: 12, 42: 12, 43: 12,
    44: 12, 45: 12, 46: 12, 47: 12, 48: 12, 49: 12, 50: 12, 51: 12, 52: 12, 53: 12,
    54: 12, 55: 10, 56: 12,
    57: 10, 58: 16, 59: 10, 60: 16, 61: 12, 62: 16, 63: 10, 64: 12,
    65: 16, 66: 12, 67: 16, 68: 12, 69: 12, 70: 12, 71: 12, 72: 12,
    73: 28, 74: 12, 75: 14, 76: 12,
}

FILLS['bos'] = PatternFill('solid', fgColor='FDBA74')
FILLS['eos'] = PatternFill('solid', fgColor='C4B5FD')
FILLS['once_sem'] = PatternFill('solid', fgColor='C4B5FD')
FILLS['extra_act'] = PatternFill('solid', fgColor='99F6E4')

SUB_FILL_BY_COL = {}
for a, b, _t, key in HEADERS_ROW3:
    for c in range(a, b + 1):
        SUB_FILL_BY_COL[c] = FILLS[key]


_MERGE_INT_FIELDS = (
    'fu_la_received',
    'fu_la_not_received',
    'fu_other_received',
    'fu_other_not_received',
    'fu_sms_count',
    'fu_pr_received',
    'fu_pr_not_received',
    'fu_pr_sms_count',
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
    'load_adj_portal_hours',
    'home_visit_mother_count',
    'home_visit_father_count',
    'home_visit_mother_father_expired_count',
    'ptm_count',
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
    'fu_pr_description',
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
    ea_lines = []
    for e, _ in tagged_entries:
        ea_lines.extend(normalize_lines(getattr(e, 'extra_activity_lines', None)))
    merged.extra_activity_lines = ea_lines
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
            7: float(getattr(entry, 'load_adj_portal_hours', 0) or 0) if entry else 0,
            8: float(bd['load']),
            9: (entry.pi_roll_nos if entry else '') or '',
            10: (entry.pi_student_names if entry else '') or '',
            11: (entry.pi_contacts if entry else '') or '',
            12: float(getattr(entry, 'home_visit_mother_count', 0) or 0) if entry else 0,
            13: float(getattr(entry, 'home_visit_father_count', 0) or 0) if entry else 0,
            14: float(getattr(entry, 'home_visit_mother_father_expired_count', 0) or 0) if entry else 0,
            15: float(getattr(entry, 'ptm_count', 0) or 0) if entry else 0,
            16: float(bd['parent']),
            17: entry.fu_la_received if entry else 0,
            18: entry.fu_la_not_received if entry else 0,
            19: entry.fu_other_received if entry else 0,
            20: entry.fu_other_not_received if entry else 0,
            21: entry.fu_sms_count if entry else 0,
            22: float(bd['followup']),
            23: (getattr(entry, 'fu_pr_description', '') if entry else '') or '',
            24: getattr(entry, 'fu_pr_received', 0) if entry else 0,
            25: getattr(entry, 'fu_pr_not_received', 0) if entry else 0,
            26: getattr(entry, 'fu_pr_sms_count', 0) if entry else 0,
            27: float(bd.get('followup_pr') or 0),
            28: float(entry.sif_counseling_credit) if entry else 0,
            29: float(entry.sif_hardcopy_credit) if entry else 0,
            30: float(entry.sif_softcopy_credit) if entry else 0,
            31: 0,
            32: float(bd['sif']),
            33: (entry.ewh_description if entry else '') or '',
            34: float(entry.ewh_hours) if entry else 0,
            35: float(bd['ewh']),
            36: (entry.aoa_defined_desc if entry else '') or '',
            37: float(entry.aoa_defined_credit) if entry else 0,
            38: (entry.aoa_undefined_desc if entry else '') or '',
            39: float(entry.aoa_undefined_hours) if entry else 0,
            40: float(bd['aoa']),
            41: float(entry.bos_practice_book_credit) if entry else 0,
            42: float(entry.bos_timetable_prep_credit) if entry else 0,
            43: float(bd['bos']),
            44: entry.eos_indiv_projects_count if entry else 0,
            45: entry.eos_group_projects_count if entry else 0,
            46: float(entry.eos_softcopy_attendance_load) if entry else 0,
            47: float(bd['eos_softcopy']),
            48: float(entry.eos_daily_absent_entry) if entry else 0,
            49: float(bd['eos_daily_absent']),
            50: entry.eos_weekly_attendance_weeks if entry else 0,
            51: float(bd['eos_weekly_att']),
            52: entry.eos_daily_absent_report_days if entry else 0,
            53: float(bd['eos_daily_report']),
            54: float(entry.eos_phd_btech_credit) if entry else 0,
            55: entry.eos_gtu_marks_count if entry else 0,
            56: float(bd['once_sem']),
            57: entry.hod_leave_count if entry else 0,
            58: (entry.hod_leave_taken if entry else '') or '',
            59: float(entry.hod_leave_credit) if entry else 0,
            60: (entry.hod_error_desc if entry else '') or '',
            61: float(entry.hod_error_credit) if entry else 0,
            62: (entry.hod_delay_desc if entry else '') or '',
            63: entry.hod_delay_days if entry else 0,
            64: float(entry.hod_delay_credit) if entry else 0,
            65: (entry.hod_comment_desc if entry else '') or '',
            66: float(entry.hod_comment_credit) if entry else 0,
            67: (entry.hod_extra_desc if entry else '') or '',
            68: float(entry.hod_extra_credit) if entry else 0,
            69: (entry.hod_other_hod_initials if entry else '') or '',
            70: float(entry.hod_other_minus) if entry else 0,
            71: float(entry.hod_other_plus) if entry else 0,
            72: float(bd['hod_credit']),
            73: lines_summary_text(getattr(entry, 'extra_activity_lines', None) if entry else None),
            74: float(bd.get('extra_activity') or 0),
            75: float(total_with_hod),
            76: fac.short_name,
        }
        for c, v in vals.items():
            cell = _cell(ws, r, c, v, fill, BODY, LEFT if c in (2, 9, 10, 23, 33, 36, 38, 58, 60, 62, 65, 67, 73) else WRAP)
            if c in (8, 16, 22, 27, 32, 35, 40, 43, 47, 49, 51, 53, 54, 56, 72, 74, 75):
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
        6, 7, 8,
        12, 13, 14, 15, 16,
        17, 18, 19, 20, 21, 22,
        24, 25, 26, 27,
        28, 29, 30, 31, 32,
        34, 35,
        37, 39, 40,
        41, 42, 43,
        44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56,
        59, 61, 63, 64, 66, 68, 70, 71, 72,
        74, 75,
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
    Compile sheet: same column structure as daily sheets (NCOLS=76),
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
            'load_adj_hours', 'load_adj_portal_hours',
            'home_visit_mother_count', 'home_visit_father_count', 'home_visit_mother_father_expired_count',
            'ptm_count',
            'fu_la_received', 'fu_la_not_received', 'fu_other_received', 'fu_other_not_received', 'fu_sms_count',
            'fu_pr_received', 'fu_pr_not_received', 'fu_pr_sms_count',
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
            'fu_pr_description',
            'ewh_description', 'aoa_defined_desc', 'aoa_undefined_desc',
            'hod_leave_taken', 'hod_error_desc', 'hod_delay_desc',
            'hod_comment_desc', 'hod_extra_desc', 'hod_other_hod_initials',
        )}
        ea_all: list = []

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
            ea_all.extend(normalize_lines(getattr(ent, 'extra_activity_lines', None)))

        def t(k):
            return '\n'.join(txt[k]) if txt[k] else ''

        bd = breakdown_from_values({
            **{k: agg[k] for k in agg},
            'extra_activity_credit': total_extra_activity_credit(ea_all),
        })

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
            7: float(agg['load_adj_portal_hours']),
            8: float(bd['load']),
            9: t('pi_roll_nos'),
            10: t('pi_student_names'),
            11: t('pi_contacts'),
            12: float(agg['home_visit_mother_count']),
            13: float(agg['home_visit_father_count']),
            14: float(agg['home_visit_mother_father_expired_count']),
            15: float(agg['ptm_count']),
            16: float(bd['parent']),
            17: int(agg['fu_la_received']),
            18: int(agg['fu_la_not_received']),
            19: int(agg['fu_other_received']),
            20: int(agg['fu_other_not_received']),
            21: int(agg['fu_sms_count']),
            22: float(bd['followup']),
            23: t('fu_pr_description'),
            24: int(agg['fu_pr_received']),
            25: int(agg['fu_pr_not_received']),
            26: int(agg['fu_pr_sms_count']),
            27: float(bd.get('followup_pr') or 0),
            28: float(agg['sif_counseling_credit']),
            29: float(agg['sif_hardcopy_credit']),
            30: float(agg['sif_softcopy_credit']),
            31: 0,
            32: float(bd['sif']),
            33: t('ewh_description'),
            34: float(agg['ewh_hours']),
            35: float(bd['ewh']),
            36: t('aoa_defined_desc'),
            37: float(agg['aoa_defined_credit']),
            38: t('aoa_undefined_desc'),
            39: float(agg['aoa_undefined_hours']),
            40: float(bd['aoa']),
            41: float(agg['bos_practice_book_credit']),
            42: float(agg['bos_timetable_prep_credit']),
            43: float(bd['bos']),
            44: int(agg['eos_indiv_projects_count']),
            45: int(agg['eos_group_projects_count']),
            46: float(agg['eos_softcopy_attendance_load']),
            47: float(bd['eos_softcopy']),
            48: float(agg['eos_daily_absent_entry']),
            49: float(bd['eos_daily_absent']),
            50: int(agg['eos_weekly_attendance_weeks']),
            51: float(bd['eos_weekly_att']),
            52: int(agg['eos_daily_absent_report_days']),
            53: float(bd['eos_daily_report']),
            54: float(agg['eos_phd_btech_credit']),
            55: int(agg['eos_gtu_marks_count']),
            56: float(bd['once_sem']),
            57: int(agg['hod_leave_count']),
            58: t('hod_leave_taken'),
            59: float(agg['hod_leave_credit']),
            60: t('hod_error_desc'),
            61: float(agg['hod_error_credit']),
            62: t('hod_delay_desc'),
            63: int(agg['hod_delay_days']),
            64: float(agg['hod_delay_credit']),
            65: t('hod_comment_desc'),
            66: float(agg['hod_comment_credit']),
            67: t('hod_extra_desc'),
            68: float(agg['hod_extra_credit']),
            69: t('hod_other_hod_initials'),
            70: float(agg['hod_other_minus']),
            71: float(agg['hod_other_plus']),
            72: float(bd['hod_credit']),
            73: lines_summary_text(ea_all),
            74: float(bd.get('extra_activity') or 0),
            75: float(total_week),
            76: fac.short_name,
        }

        for c, v in vals.items():
            cell = _cell(ws, r, c, v, fill, BODY, LEFT if c in (2, 9, 10, 23, 33, 36, 38, 58, 60, 62, 65, 67, 73) else WRAP)
            if c in (8, 16, 22, 27, 32, 35, 40, 43, 47, 49, 51, 53, 54, 56, 72, 74, 75):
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
        6, 7, 8,
        12, 13, 14, 15, 16,
        17, 18, 19, 20, 21, 22,
        24, 25, 26, 27,
        28, 29, 30, 31, 32,
        34, 35,
        37, 39, 40,
        41, 42, 43,
        44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56,
        59, 61, 63, 64, 66, 68, 70, 71, 72,
        74, 75,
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
