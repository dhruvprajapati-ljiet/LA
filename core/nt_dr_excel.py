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
    left=Side(style='thin', color='FF475569'),
    right=Side(style='thin', color='FF475569'),
    top=Side(style='thin', color='FF475569'),
    bottom=Side(style='thin', color='FF475569'),
)
MED = Border(
    left=Side(style='medium', color='FF1E293B'),
    right=Side(style='medium', color='FF1E293B'),
    top=Side(style='medium', color='FF1E293B'),
    bottom=Side(style='medium', color='FF1E293B'),
)
WRAP = Alignment(wrap_text=True, vertical='center', horizontal='center')
LEFT = Alignment(wrap_text=True, vertical='center', horizontal='left')

# Section band colours (row 3) — solid, high-contrast with white labels
FILLS = {
    'title': PatternFill('solid', fgColor='FF0F172A'),
    'sub': PatternFill('solid', fgColor='FF1E3A8A'),
    'fac': PatternFill('solid', fgColor='FF1D4ED8'),
    'scope': PatternFill('solid', fgColor='FF0891B2'),
    'load': PatternFill('solid', fgColor='FFDB2777'),
    'parent': PatternFill('solid', fgColor='FF0284C7'),
    'follow': PatternFill('solid', fgColor='FF16A34A'),
    'sif': PatternFill('solid', fgColor='FFCA8A04'),
    'ewh': PatternFill('solid', fgColor='FFEA580C'),
    'aoa': PatternFill('solid', fgColor='FFDC2626'),
    'bos': PatternFill('solid', fgColor='FFD97706'),
    'eos': PatternFill('solid', fgColor='FF7C3AED'),
    'once_sem': PatternFill('solid', fgColor='FF7C3AED'),
    'hod': PatternFill('solid', fgColor='FFBE123C'),
    'extra_act': PatternFill('solid', fgColor='FF0D9488'),
    'total': PatternFill('solid', fgColor='FF4C1D95'),
    'white': PatternFill('solid', fgColor='FFFFFFFF'),
    'alt': PatternFill('solid', fgColor='FFF1F5F9'),
    'rules': PatternFill('solid', fgColor='FFDBEAFE'),
    'credit_hi': PatternFill('solid', fgColor='FFFEF3C7'),
}

# Lighter sub-header fills (row 4) — readable with dark bold text
SUB_BAND = {
    'fac': PatternFill('solid', fgColor='FFBFDBFE'),
    'scope': PatternFill('solid', fgColor='FFA5F3FC'),
    'load': PatternFill('solid', fgColor='FFFBCFE8'),
    'parent': PatternFill('solid', fgColor='FFBAE6FD'),
    'follow': PatternFill('solid', fgColor='FFBBF7D0'),
    'sif': PatternFill('solid', fgColor='FFFEF08A'),
    'ewh': PatternFill('solid', fgColor='FFFED7AA'),
    'aoa': PatternFill('solid', fgColor='FFFECACA'),
    'bos': PatternFill('solid', fgColor='FFFDE68A'),
    'eos': PatternFill('solid', fgColor='FFE9D5FF'),
    'once_sem': PatternFill('solid', fgColor='FFE9D5FF'),
    'hod': PatternFill('solid', fgColor='FFFECDD3'),
    'extra_act': PatternFill('solid', fgColor='FF99F6E4'),
    'total': PatternFill('solid', fgColor='FFDDD6FE'),
}

WHITE = Font(color='FFFFFFFF', bold=True, size=11, name='Calibri')
WHITE_LG = Font(color='FFFFFFFF', bold=True, size=16, name='Calibri')
WHITE_MD = Font(color='FFFFFFFF', bold=True, size=12, name='Calibri')
SECTION_HDR = Font(color='FFFFFFFF', bold=True, size=11, name='Calibri')
HDR = Font(bold=True, size=10, name='Calibri', color='FF0F172A')
BODY = Font(size=11, name='Calibri', color='FF0F172A')
BODY_BOLD = Font(bold=True, size=11, name='Calibri', color='FF0F172A')
CREDIT_FONT = Font(bold=True, size=11, name='Calibri', color='FF1E3A8A')
TOTAL_FONT = Font(bold=True, size=12, name='Calibri', color='FFFFFFFF')
RED = Font(bold=True, size=10, name='Calibri', color='FFB91C1C')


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
    ws.row_dimensions[1].height = 34
    _cell(ws, 2, 1, '#', FILLS['sub'], WHITE_MD)
    _cell(ws, 2, 2, 'Activity', FILLS['sub'], WHITE_MD)
    _cell(ws, 2, 3, 'Credit calculation', FILLS['sub'], WHITE_MD)
    ws.row_dimensions[2].height = 24
    for rule in RULES:
        r = rule['n'] + 2
        _cell(ws, r, 1, rule['n'], FILLS['rules'], BODY_BOLD)
        _cell(ws, r, 2, rule['name'], FILLS['rules'], BODY_BOLD, LEFT)
        _cell(ws, r, 3, rule['logic'], FILLS['white'], BODY, LEFT)
        ws.row_dimensions[r].height = 42
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 40
    ws.column_dimensions['C'].width = 92
    ws.freeze_panes = 'A3'
    ws.sheet_view.showGridLines = False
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
# 74 Extra Activity details, 75 Extra Activity credit,
# 76 Total NT as a faculty, 77 HOD positive credit, 78 Total NT as Faculty + HOD positive, 79 Initials

NCOLS = 79

HEADERS_ROW3 = [
    (1, 1, 'Sr', 'fac'),
    (2, 4, 'Faculty details', 'fac'),
    (5, 5, 'Faculty initials', 'fac'),
    (6, 8, 'Load adjustment done', 'load'),
    (9, 16, 'Parent interaction', 'parent'),
    (17, 23, 'Less attendance — Follow up / any other reason', 'follow'),
    (24, 28, 'Exam related Follow up — Poor result / any other reason', 'follow'),
    (29, 33, 'SIF credit', 'sif'),
    (34, 36, 'Stay back hours', 'ewh'),
    (37, 41, 'Any other activity', 'aoa'),
    (42, 57, 'Once in semester NT DR', 'once_sem'),
    (58, 73, 'HOD section', 'hod'),
    (74, 75, 'Extra Activity NT DR', 'extra_act'),
    (76, 79, 'Summary', 'total'),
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
    (17, 'Phone call\ndescription\n(Less att.)'),
    (18, 'Less att.\nReceived'),
    (19, 'Less att.\nNot received'),
    (20, 'Other reason\nReceived'),
    (21, 'Other reason\nNot received'),
    (22, 'SMS sent\n(/60)'),
    (23, 'Follow-up credit'),
    (24, 'Phone call\ndescription\n(Poor result)'),
    (25, 'No. of phone calls\n(Poor result)\nReceived'),
    (26, 'No. of phone calls\n(Poor result)\nNot received'),
    (27, 'No. of SMS done\n(Poor result)'),
    (28, 'Poor result\nfollow-up credit'),
    (29, 'Counseling\ncredit'),
    (30, 'Hardcopy SIF\ncredit'),
    (31, 'Softcopy SIF\ncredit'),
    (32, ''),
    (33, 'SIF credit'),
    (34, 'Stay back\ndescription'),
    (35, 'Stay back hours\n(÷5)'),
    (36, 'Stay back\ncredit'),
    (37, 'Defined (LJU rules)\ndescription'),
    (38, 'Defined credit'),
    (39, 'Not defined\ndescription'),
    (40, 'Hours\n(1 = 3 hrs)'),
    (41, 'Activity credit'),
    (42, 'Practice book\ncredit'),
    (43, 'Timetable prep\ncredit (LJU)'),
    (44, 'Begin-sem credit'),
    (45, 'Individual projects\n(0.025 each)'),
    (46, 'Group projects\n(0.025 each)'),
    (47, 'Softcopy att.\neffective load'),
    (48, 'Softcopy credit\n(load × 0.02)'),
    (49, 'Daily absent\nentry(manual)'),
    (50, 'Daily absent\ncredit (÷75)'),
    (51, 'Weekly att.\ncompile weeks'),
    (52, 'Weekly att.\ncredit (15m/wk)'),
    (53, 'Daily absent\nreport days'),
    (54, 'Daily absent\nreport credit'),
    (55, 'PhD / BE-BTech\ncredit'),
    (56, 'GTU marks\nentries'),
    (57, 'Once-in-sem\ncredit'),
    (58, 'No. of\nleave'),
    (59, 'Leave\ndescription'),
    (60, 'Leave\ncredit'),
    (61, 'Error in work\ndescription'),
    (62, 'Error minus credit'),
    (63, 'Delay description'),
    (64, 'Delay days'),
    (65, 'Delay minus credit'),
    (66, 'HOD comment'),
    (67, 'Comment minus'),
    (68, 'Extra work by HOD'),
    (69, 'Extra plus credit'),
    (70, 'Other HOD initials'),
    (71, 'Other HOD minus'),
    (72, 'Other HOD plus'),
    (73, 'HOD net credit'),
    (74, 'Extra Activity\n+ remarks'),
    (75, 'Extra Activity\ncredit'),
    (76, 'Total NT credit\nas a faculty'),
    (77, 'HOD positive\ncredit'),
    (78, 'Total NT credit as a Faculty\n+ HOD positive'),
    (79, 'Faculty initials'),
]

COL_WIDTHS = {
    1: 7, 2: 26, 3: 13, 4: 14, 5: 11,
    6: 12, 7: 12, 8: 11,
    9: 16, 10: 16, 11: 14, 12: 12, 13: 12, 14: 13, 15: 12, 16: 12,
    17: 18, 18: 12, 19: 12, 20: 12, 21: 12, 22: 10, 23: 12,
    24: 18, 25: 12, 26: 12, 27: 12, 28: 12,
    29: 12, 30: 12, 31: 12, 32: 12, 33: 12,
    34: 20, 35: 12, 36: 11,
    37: 16, 38: 12, 39: 16, 40: 11, 41: 12,
    42: 12, 43: 12, 44: 12,
    45: 12, 46: 12, 47: 13, 48: 12, 49: 13, 50: 12, 51: 12, 52: 12, 53: 12, 54: 12,
    55: 12, 56: 11, 57: 12,
    58: 10, 59: 16, 60: 11, 61: 16, 62: 12, 63: 16, 64: 11, 65: 12,
    66: 16, 67: 12, 68: 16, 69: 12, 70: 12, 71: 12, 72: 12, 73: 12,
    74: 32, 75: 13, 76: 14, 77: 14, 78: 14, 79: 12,
}

SUB_FILL_BY_COL = {}
SUB_KEY_BY_COL = {}
for a, b, _t, key in HEADERS_ROW3:
    for c in range(a, b + 1):
        SUB_FILL_BY_COL[c] = SUB_BAND.get(key, FILLS.get(key, FILLS['white']))
        SUB_KEY_BY_COL[c] = key

# Center almost everything for a clean report look (long text still wraps).
_LEFT_COLS = set()
_CREDIT_COLS = {8, 16, 23, 28, 33, 36, 41, 44, 48, 50, 52, 54, 55, 57, 73, 75, 76, 77, 78}
_DAILY_SUM_COLS = {
    6, 7, 8,
    12, 13, 14, 15, 16,
    18, 19, 20, 21, 22, 23,
    25, 26, 27, 28,
    29, 30, 31, 32, 33,
    35, 36,
    38, 40, 41,
    42, 43, 44,
    45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57,
    60, 62, 64, 65, 67, 69, 71, 72, 73,
    75, 76, 77, 78,
}
_SCOPE_OFFSET = 2


def _sheet_layout(with_scope: bool):
    """Return (ncols, headers_row3, sub_headers, col_widths, sub_fill, left_cols, credit_cols, sum_cols, id_end_col)."""
    if not with_scope:
        return (
            NCOLS,
            HEADERS_ROW3,
            SUB_HEADERS,
            COL_WIDTHS,
            SUB_FILL_BY_COL,
            _LEFT_COLS,
            _CREDIT_COLS,
            _DAILY_SUM_COLS,
            5,
        )
    off = _SCOPE_OFFSET
    headers = [
        (1, 1, 'Sr', 'fac'),
        (2, 2, 'Academic semester', 'scope'),
        (3, 3, 'Department', 'scope'),
    ]
    for a, b, text, key in HEADERS_ROW3:
        if a == 1:
            continue
        headers.append((a + off, b + off, text, key))
    subs = [
        (1, 'Sr No.'),
        (2, 'Academic semester'),
        (3, 'Department'),
    ]
    for col, text in SUB_HEADERS:
        if col == 1:
            continue
        subs.append((col + off, text))
    widths = {1: 7, 2: 24, 3: 24}
    for col, w in COL_WIDTHS.items():
        if col == 1:
            continue
        widths[col + off] = w
    sub_fill = {
        1: SUB_BAND['fac'],
        2: SUB_BAND['scope'],
        3: SUB_BAND['scope'],
    }
    for a, b, _t, key in headers:
        band = SUB_BAND.get(key, FILLS.get(key, FILLS['white']))
        for c in range(a, b + 1):
            if c not in sub_fill:
                sub_fill[c] = band
    left = {c + off for c in _LEFT_COLS}
    credit = {c + off for c in _CREDIT_COLS}
    sums = {c + off for c in _DAILY_SUM_COLS}
    return NCOLS + off, headers, subs, widths, sub_fill, left, credit, sums, 7


def _expand_vals_with_scope(vals: dict, sem_label: str, dept_label: str) -> dict:
    out = {1: vals.get(1), 2: sem_label or '', 3: dept_label or ''}
    for c, v in vals.items():
        if c == 1:
            continue
        out[c + _SCOPE_OFFSET] = v
    return out


def _merge_identical_column_runs(ws, col: int, start_row: int, end_row: int) -> None:
    """Merge consecutive cells in a column that share the same non-empty value (group headers)."""
    if end_row < start_row:
        return
    run_start = start_row
    run_val = ws.cell(start_row, col).value
    for r in range(start_row + 1, end_row + 2):
        cur = ws.cell(r, col).value if r <= end_row else object()
        if cur == run_val:
            continue
        if run_val not in (None, '') and r - 1 > run_start:
            ws.merge_cells(
                start_row=run_start,
                start_column=col,
                end_row=r - 1,
                end_column=col,
            )
            top = ws.cell(run_start, col)
            top.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
            top.font = BODY_BOLD
            for rr in range(run_start, r):
                cell = ws.cell(rr, col)
                cell.fill = SUB_BAND['scope']
                cell.border = THIN
                cell.alignment = WRAP
                cell.font = BODY_BOLD
        run_start = r
        run_val = cur if r <= end_row else None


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
    'fu_la_description',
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
    faculty_scope_meta: dict | None = None,
    hod_keys: set[str] | None = None,
):
    with_scope = bool(faculty_scope_meta)
    ncols, headers, subs, widths, sub_fill, left_cols, credit_cols, sum_cols, id_end = _sheet_layout(
        with_scope
    )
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
    ws.freeze_panes = 'H5' if with_scope else 'F5'

    _cell(
        ws,
        1,
        1,
        f'DAILY REPORT (NON-TEACHING)  ·  {dept.name}  ·  {inst_label}  ·  {report_date.strftime("%d %b %Y, %A")}',
        FILLS['title'],
        WHITE_LG,
        merge=(1, ncols),
    )
    ws.row_dimensions[1].height = 34
    _cell(
        ws,
        2,
        1,
        'L.J. Institute of Engineering and Technology  ·  Credits auto-calculated as per IMP RULES'
        + ('  ·  Grouped by Academic semester → Department → Faculty (merged cells)' if with_scope else ''),
        FILLS['sub'],
        WHITE_MD,
        merge=(2, ncols),
    )
    ws.row_dimensions[2].height = 24

    for a, b, text, key in headers:
        _cell(ws, 3, a, text.upper(), FILLS[key], SECTION_HDR, merge=(3, b) if a != b else None)
        for c in range(a, b + 1):
            cell = ws.cell(3, c)
            cell.fill = FILLS[key]
            cell.border = THIN
            cell.font = SECTION_HDR
            cell.alignment = WRAP
    ws.row_dimensions[3].height = 28

    for col, text in subs:
        _cell(ws, 4, col, text, sub_fill[col], HDR)
    ws.row_dimensions[4].height = 56

    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.sheet_view.showGridLines = False

    for i, fac in enumerate(faculties, start=1):
        r = 4 + i
        entry = entries_by_fid.get(fac.pk)
        bd = breakdown_from_values(values_from_entry(entry) if entry else {})
        attributed_plus = (attr_map or {}).get(fac.pk, Decimal('0'))
        own_total = bd['total']
        final_total = own_total + attributed_plus
        fill = FILLS['alt'] if i % 2 == 0 else FILLS['white']
        doj = fac.date_of_joining.strftime('%d-%m-%Y') if fac.date_of_joining else ''
        from core.nt_dr_hod import tag_display_name_if_hod

        raw_name = (faculty_display_names or {}).get(fac.pk) or getattr(fac, 'full_name', '') or ''
        display_name = tag_display_name_if_hod(raw_name, fac, hod_keys)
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
            17: (getattr(entry, 'fu_la_description', '') if entry else '') or '',
            18: entry.fu_la_received if entry else 0,
            19: entry.fu_la_not_received if entry else 0,
            20: entry.fu_other_received if entry else 0,
            21: entry.fu_other_not_received if entry else 0,
            22: entry.fu_sms_count if entry else 0,
            23: float(bd['followup']),
            24: (getattr(entry, 'fu_pr_description', '') if entry else '') or '',
            25: getattr(entry, 'fu_pr_received', 0) if entry else 0,
            26: getattr(entry, 'fu_pr_not_received', 0) if entry else 0,
            27: getattr(entry, 'fu_pr_sms_count', 0) if entry else 0,
            28: float(bd.get('followup_pr') or 0),
            29: float(entry.sif_counseling_credit) if entry else 0,
            30: float(entry.sif_hardcopy_credit) if entry else 0,
            31: float(entry.sif_softcopy_credit) if entry else 0,
            32: 0,
            33: float(bd['sif']),
            34: (entry.ewh_description if entry else '') or '',
            35: float(entry.ewh_hours) if entry else 0,
            36: float(bd['ewh']),
            37: (entry.aoa_defined_desc if entry else '') or '',
            38: float(entry.aoa_defined_credit) if entry else 0,
            39: (entry.aoa_undefined_desc if entry else '') or '',
            40: float(entry.aoa_undefined_hours) if entry else 0,
            41: float(bd['aoa']),
            42: float(entry.bos_practice_book_credit) if entry else 0,
            43: float(entry.bos_timetable_prep_credit) if entry else 0,
            44: float(bd['bos']),
            45: entry.eos_indiv_projects_count if entry else 0,
            46: entry.eos_group_projects_count if entry else 0,
            47: float(entry.eos_softcopy_attendance_load) if entry else 0,
            48: float(bd['eos_softcopy']),
            49: float(entry.eos_daily_absent_entry) if entry else 0,
            50: float(bd['eos_daily_absent']),
            51: entry.eos_weekly_attendance_weeks if entry else 0,
            52: float(bd['eos_weekly_att']),
            53: entry.eos_daily_absent_report_days if entry else 0,
            54: float(bd['eos_daily_report']),
            55: float(entry.eos_phd_btech_credit) if entry else 0,
            56: entry.eos_gtu_marks_count if entry else 0,
            57: float(bd['once_sem']),
            58: float(entry.hod_leave_count) if entry else 0,
            59: (entry.hod_leave_taken if entry else '') or '',
            60: float(entry.hod_leave_credit) if entry else 0,
            61: (entry.hod_error_desc if entry else '') or '',
            62: float(entry.hod_error_credit) if entry else 0,
            63: (entry.hod_delay_desc if entry else '') or '',
            64: entry.hod_delay_days if entry else 0,
            65: float(entry.hod_delay_credit) if entry else 0,
            66: (entry.hod_comment_desc if entry else '') or '',
            67: float(entry.hod_comment_credit) if entry else 0,
            68: (entry.hod_extra_desc if entry else '') or '',
            69: float(entry.hod_extra_credit) if entry else 0,
            70: (entry.hod_other_hod_initials if entry else '') or '',
            71: float(entry.hod_other_minus) if entry else 0,
            72: float(entry.hod_other_plus) if entry else 0,
            73: float(bd['hod_credit']),
            74: lines_summary_text(getattr(entry, 'extra_activity_lines', None) if entry else None),
            75: float(bd.get('extra_activity') or 0),
            76: float(own_total),
            77: float(attributed_plus),
            78: float(final_total),
            79: fac.short_name,
        }
        if with_scope:
            meta = (faculty_scope_meta or {}).get(fac.pk) or ('', '')
            vals = _expand_vals_with_scope(vals, meta[0], meta[1])
        scope_off = 2 if with_scope else 0
        final_col = 78 + scope_off
        for c, v in vals.items():
            row_fill = fill
            if with_scope and c in (2, 3):
                row_fill = SUB_BAND['scope'] if i % 2 else PatternFill('solid', fgColor='FFCFFAFE')
            # Name / initials / final: bold; credit columns: bold blue
            font = BODY
            if c in credit_cols or c in (2, 5, final_col):
                font = CREDIT_FONT if c in credit_cols else BODY_BOLD
            # Faculty name column is always bold and centered
            name_col = 4 if with_scope else 2
            if c == name_col:
                font = BODY_BOLD
            cell = _cell(ws, r, c, v, row_fill, font, WRAP)
            if c in credit_cols:
                cell.number_format = '0.00'
                if c == final_col:
                    cell.fill = FILLS['credit_hi']
                    cell.font = BODY_BOLD
        ws.row_dimensions[r].height = 28

    if with_scope and faculties:
        data_start = 5
        data_end = 4 + len(faculties)
        _merge_identical_column_runs(ws, 2, data_start, data_end)
        _merge_identical_column_runs(ws, 3, data_start, data_end)

    tot_row = 5 + len(faculties)
    _cell(ws, tot_row, 1, 'TOTAL', FILLS['total'], TOTAL_FONT, merge=(tot_row, id_end))
    for c in range(1, ncols + 1):
        cell = ws.cell(tot_row, c)
        cell.fill = FILLS['total']
        cell.border = THIN
        cell.font = TOTAL_FONT
        cell.alignment = WRAP
    start_data = 5
    end_data = 4 + len(faculties)
    if faculties:
        for c in sorted(sum_cols):
            letter = get_column_letter(c)
            cell = ws.cell(tot_row, c, f'=SUM({letter}{start_data}:{letter}{end_data})')
            cell.number_format = '0.00'
            cell.font = TOTAL_FONT
            cell.fill = FILLS['total']
            cell.border = THIN
            cell.alignment = WRAP
    ws.row_dimensions[tot_row].height = 26
    ws.auto_filter.ref = f'A4:{get_column_letter(ncols)}{end_data if faculties else 4}'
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
    faculty_scope_meta: dict | None = None,
    sheet_title: str | None = None,
    banner_title: str | None = None,
    banner_subtitle: str | None = None,
    hod_keys: set[str] | None = None,
):
    """
    Compile sheet: same column structure as daily sheets,
    but values are summed / combined across all days in the week/range.
    Text fields (roll nos, descriptions) are joined with newlines.
    Numeric fields are summed. HOD text fields show the last non-empty value.
    """
    with_scope = bool(faculty_scope_meta)
    ncols, headers, subs, widths, sub_fill, left_cols, credit_cols, sum_cols, id_end = _sheet_layout(
        with_scope
    )
    days = week['days']
    week_no = week.get('week') or 0
    if sheet_title:
        title = sheet_title[:31]
    else:
        title = 'RANGE COMPILE' if week_no == 0 else f'(WK {week_no}) COMPILE'
    ws = wb.create_sheet(title[:31])
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '1:4'
    ws.freeze_panes = 'H5' if with_scope else 'F5'

    week_label = _week_range_label(week)
    if banner_title:
        title_line = banner_title
    elif week_no == 0:
        title_line = (
            f'NON-TEACHING DR COMPILED RANGE  ·  {dept.name}  ·  {inst_label}  ·  {week_label}'
        )
    else:
        title_line = (
            f'NON-TEACHING DR WEEKLY COMPILE  ·  {dept.name}  ·  {inst_label}  ·  '
            f'ISO Week {week_no}  ·  {week_label}'
        )
    if banner_subtitle:
        sub_line = banner_subtitle
    elif week_no == 0:
        sub_line = (
            f'L.J. Institute of Engineering and Technology  ·  Combined totals for '
            f'{len(days)} day(s)  ·  Grouped Academic semester → Department → Faculty'
        )
    else:
        sub_line = (
            f'L.J. Institute of Engineering and Technology  ·  Week {week_no} combined totals  ·  '
            f'{", ".join(d.strftime("%d %b %a") for d in days)}'
        )
    _cell(ws, 1, 1, title_line, FILLS['title'], WHITE_LG, merge=(1, ncols))
    ws.row_dimensions[1].height = 34
    _cell(ws, 2, 1, sub_line, FILLS['sub'], WHITE_MD, merge=(2, ncols))
    ws.row_dimensions[2].height = 24

    for a, b, text, key in headers:
        _cell(ws, 3, a, text.upper(), FILLS[key], SECTION_HDR, merge=(3, b) if a != b else None)
        for c in range(a, b + 1):
            cell = ws.cell(3, c)
            cell.fill = FILLS[key]
            cell.border = THIN
            cell.font = SECTION_HDR
            cell.alignment = WRAP
    ws.row_dimensions[3].height = 28

    for col, text in subs:
        _cell(ws, 4, col, text, sub_fill[col], HDR)
    ws.row_dimensions[4].height = 56

    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.sheet_view.showGridLines = False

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
            'fu_la_description', 'fu_pr_description',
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
        week_attr = Decimal(str(week_attr))
        own_total = bd['total']
        final_week = own_total + week_attr

        from core.nt_dr_hod import tag_display_name_if_hod

        raw_name = (faculty_display_names or {}).get(fac.pk) or getattr(fac, 'full_name', '') or ''
        display_name = tag_display_name_if_hod(raw_name, fac, hod_keys)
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
            17: t('fu_la_description'),
            18: int(agg['fu_la_received']),
            19: int(agg['fu_la_not_received']),
            20: int(agg['fu_other_received']),
            21: int(agg['fu_other_not_received']),
            22: int(agg['fu_sms_count']),
            23: float(bd['followup']),
            24: t('fu_pr_description'),
            25: int(agg['fu_pr_received']),
            26: int(agg['fu_pr_not_received']),
            27: int(agg['fu_pr_sms_count']),
            28: float(bd.get('followup_pr') or 0),
            29: float(agg['sif_counseling_credit']),
            30: float(agg['sif_hardcopy_credit']),
            31: float(agg['sif_softcopy_credit']),
            32: 0,
            33: float(bd['sif']),
            34: t('ewh_description'),
            35: float(agg['ewh_hours']),
            36: float(bd['ewh']),
            37: t('aoa_defined_desc'),
            38: float(agg['aoa_defined_credit']),
            39: t('aoa_undefined_desc'),
            40: float(agg['aoa_undefined_hours']),
            41: float(bd['aoa']),
            42: float(agg['bos_practice_book_credit']),
            43: float(agg['bos_timetable_prep_credit']),
            44: float(bd['bos']),
            45: int(agg['eos_indiv_projects_count']),
            46: int(agg['eos_group_projects_count']),
            47: float(agg['eos_softcopy_attendance_load']),
            48: float(bd['eos_softcopy']),
            49: float(agg['eos_daily_absent_entry']),
            50: float(bd['eos_daily_absent']),
            51: int(agg['eos_weekly_attendance_weeks']),
            52: float(bd['eos_weekly_att']),
            53: int(agg['eos_daily_absent_report_days']),
            54: float(bd['eos_daily_report']),
            55: float(agg['eos_phd_btech_credit']),
            56: int(agg['eos_gtu_marks_count']),
            57: float(bd['once_sem']),
            58: float(agg['hod_leave_count']),
            59: t('hod_leave_taken'),
            60: float(agg['hod_leave_credit']),
            61: t('hod_error_desc'),
            62: float(agg['hod_error_credit']),
            63: t('hod_delay_desc'),
            64: int(agg['hod_delay_days']),
            65: float(agg['hod_delay_credit']),
            66: t('hod_comment_desc'),
            67: float(agg['hod_comment_credit']),
            68: t('hod_extra_desc'),
            69: float(agg['hod_extra_credit']),
            70: t('hod_other_hod_initials'),
            71: float(agg['hod_other_minus']),
            72: float(agg['hod_other_plus']),
            73: float(bd['hod_credit']),
            74: lines_summary_text(ea_all),
            75: float(bd.get('extra_activity') or 0),
            76: float(own_total),
            77: float(week_attr),
            78: float(final_week),
            79: fac.short_name,
        }
        if with_scope:
            meta = (faculty_scope_meta or {}).get(fac.pk) or ('', '')
            vals = _expand_vals_with_scope(vals, meta[0], meta[1])
        scope_off = 2 if with_scope else 0
        final_col = 78 + scope_off
        for c, v in vals.items():
            row_fill = fill
            if with_scope and c in (2, 3):
                row_fill = SUB_BAND['scope'] if i % 2 else PatternFill('solid', fgColor='FFCFFAFE')
            font = BODY
            name_col = 4 if with_scope else 2
            if c in credit_cols:
                font = CREDIT_FONT
            if c in (name_col, 5 + scope_off, final_col):
                font = BODY_BOLD
            cell = _cell(ws, r, c, v, row_fill, font, WRAP)
            if c in credit_cols:
                cell.number_format = '0.00'
                if c == final_col:
                    cell.fill = FILLS['credit_hi']
                    cell.font = BODY_BOLD
        ws.row_dimensions[r].height = 30

    if with_scope and faculties:
        data_start = 5
        data_end = 4 + len(faculties)
        _merge_identical_column_runs(ws, 2, data_start, data_end)
        _merge_identical_column_runs(ws, 3, data_start, data_end)

    # ── Totals row ───────────────────────────────────────────────
    tot_row = 5 + len(faculties)
    _cell(
        ws,
        tot_row,
        1,
        'RANGE TOTAL' if week_no == 0 else 'WEEKLY TOTAL',
        FILLS['total'],
        TOTAL_FONT,
        merge=(tot_row, id_end),
    )
    for c in range(1, ncols + 1):
        cell = ws.cell(tot_row, c)
        cell.fill = FILLS['total']
        cell.border = THIN
        cell.font = TOTAL_FONT
        cell.alignment = WRAP
    start_data = 5
    end_data = 4 + len(faculties)
    if faculties:
        for c in sorted(sum_cols):
            letter = get_column_letter(c)
            cell = ws.cell(tot_row, c, f'=SUM({letter}{start_data}:{letter}{end_data})')
            cell.number_format = '0.00'
            cell.font = TOTAL_FONT
            cell.fill = FILLS['total']
            cell.border = THIN
            cell.alignment = WRAP
    ws.row_dimensions[tot_row].height = 26
    ws.auto_filter.ref = f'A4:{get_column_letter(ncols)}{end_data if faculties else 4}'
    return ws


def build_nt_dr_combined_workbook(
    departments,
    faculty_groups: list[dict],
    entries,
    days: list[date],
    week: dict | None = None,
    *,
    with_scope_columns: bool = False,
    title_label: str | None = None,
    inst_label_override: str | None = None,
) -> Workbook:
    """Single workbook: all departments on one sheet per day + weekly compile (faculty merged by short name)."""
    inst = inst_label_override or ''
    if not inst and departments:
        labels = []
        for d in departments:
            sem = getattr(d, 'institute_semester', None)
            if sem and sem.label and sem.label not in labels:
                labels.append(sem.label)
        inst = ' + '.join(labels) if labels else ''
        if not inst:
            sem = getattr(departments[0], 'institute_semester', None)
            if sem:
                inst = sem.label
    dept_title = _DeptTitle(
        title_label or 'ALL DEPARTMENTS — COMBINED',
        getattr(departments[0], 'institute_semester', None) if departments else None,
    )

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
    faculty_scope_meta: dict[int, tuple[str, str]] = {}
    rep_faculties = []
    for g in faculty_groups:
        rep = g['rep']
        rep_faculties.append(rep)
        if with_scope_columns:
            display_names[rep.pk] = rep.full_name
        elif len(g['dept_names']) > 1:
            display_names[rep.pk] = f"{rep.full_name}\n({', '.join(g['dept_names'])})"
        else:
            display_names[rep.pk] = rep.full_name
        sem_lbl = ', '.join(g.get('semester_labels') or [])
        dept_lbl = ', '.join(g.get('dept_names') or [])
        faculty_scope_meta[rep.pk] = (sem_lbl, dept_lbl)

    scope_meta = faculty_scope_meta if with_scope_columns else None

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

    from core.nt_dr_hod import assigned_hod_merge_keys_for_departments, sort_faculties_hods_first

    hod_keys = assigned_hod_merge_keys_for_departments(
        [getattr(d, 'pk', None) for d in (departments or [])]
    )
    rep_faculties = sort_faculties_hods_first(rep_faculties, hod_keys)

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
            faculty_scope_meta=scope_meta,
            hod_keys=hod_keys,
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
            faculty_scope_meta=scope_meta,
            hod_keys=hod_keys,
        )
    return wb


def build_nt_dr_compiled_range_workbook(
    departments,
    faculty_groups: list[dict],
    entries,
    days: list[date],
) -> Workbook:
    """
    Compiled multi-semester/dept range workbook.
    Rows are ordered Academic semester → Department → Faculty.
    Same semester / department cells are merged so each group reads as one block.
    Faculty who teach in multiple departments appear once under each department
    (credits for that department only).
    """
    if not days:
        wb = Workbook()
        ws = wb.active
        ws.title = 'Compiled'
        ws.cell(1, 1, 'No days in the selected date range.')
        return wb

    week_meta = {
        'year': days[0].year,
        'week': 0,
        'monday': days[0],
        'saturday': days[-1],
        'days': list(days),
    }
    sem_labels = []
    for d in departments:
        sem = getattr(d, 'institute_semester', None)
        if sem and sem.label and sem.label not in sem_labels:
            sem_labels.append(sem.label)
    title = 'COMPILED NT DR — MULTI SCOPE'
    inst = ' + '.join(sem_labels) if sem_labels else 'Multi-scope'

    # One Excel row per (faculty short-name, department), sorted for grouping.
    hier_rows: list[dict] = []
    uid = 10_000_000
    for g in faculty_groups:
        by_dept = g.get('by_dept') or {}
        if not by_dept:
            # Fallback: single combined scope row
            uid += 1
            rep = g['rep']
            hier_rows.append(
                {
                    'row_pk': uid,
                    'key': g['key'],
                    'rep': rep,
                    'faculty_ids': set(g['faculty_ids']),
                    'dept_id': None,
                    'dept_name': ', '.join(g.get('dept_names') or []),
                    'semester_label': ', '.join(g.get('semester_labels') or []),
                }
            )
            continue
        for info in by_dept.values():
            uid += 1
            rep = g['rep']
            hier_rows.append(
                {
                    'row_pk': uid,
                    'key': g['key'],
                    'rep': rep,
                    'faculty_ids': set(info.get('faculty_ids') or g['faculty_ids']),
                    'dept_id': info.get('dept_id'),
                    'dept_name': info.get('dept_name') or '',
                    'semester_label': info.get('semester_label') or '',
                }
            )

    from core.nt_dr_hod import assigned_hod_merge_keys_for_departments, faculty_is_assigned_hod

    hod_keys = assigned_hod_merge_keys_for_departments(
        [getattr(d, 'pk', None) for d in (departments or [])]
    )
    hier_rows.sort(
        key=lambda r: (
            (r.get('semester_label') or '').upper(),
            (r.get('dept_name') or '').upper(),
            0 if faculty_is_assigned_hod(r['rep'], hod_keys) else 1,
            (r['rep'].short_name or '').upper(),
            (r['rep'].full_name or '').lower(),
            r['row_pk'],
        )
    )

    # Pseudo-faculty objects with unique pk so sheets can hold one row per dept block.
    row_faculties = []
    display_names: dict[int, str] = {}
    faculty_scope_meta: dict[int, tuple[str, str]] = {}
    for r in hier_rows:
        rep = r['rep']
        pseudo = SimpleNamespace(
            pk=r['row_pk'],
            full_name=rep.full_name,
            short_name=rep.short_name,
            mobile_no=getattr(rep, 'mobile_no', None) or '',
            date_of_joining=getattr(rep, 'date_of_joining', None),
        )
        row_faculties.append(pseudo)
        display_names[r['row_pk']] = rep.full_name
        faculty_scope_meta[r['row_pk']] = (r['semester_label'], r['dept_name'])

    entries_list = list(entries)
    entries_by_key_date_dept: dict[tuple[str, date, int | None], list[tuple]] = {}
    for e in entries_list:
        fac = getattr(e, 'faculty', None)
        if not fac:
            continue
        key = faculty_merge_key(fac)
        dept_name = e.department.name if getattr(e, 'department', None) else ''
        dept_id = getattr(e, 'department_id', None)
        entries_by_key_date_dept.setdefault((key, e.report_date, dept_id), []).append((e, dept_name))

    attr_map_by_date: dict[tuple[int, date], Decimal] = {}
    try:
        from core.models import NonTeachingDrPeriod
        from core.nt_dr_hod import default_hod_faculty_id

        # Map real faculty_id → list of hierarchical row_pks that include that faculty
        fac_to_rows: dict[int, list[int]] = {}
        for r in hier_rows:
            for fid in r['faculty_ids']:
                fac_to_rows.setdefault(int(fid), []).append(r['row_pk'])

        for dept in departments:
            period = NonTeachingDrPeriod.objects.filter(department=dept).first()
            default_hod_id = default_hod_faculty_id(dept, period)
            for d in days:
                day_entries = [e for e in entries_list if e.department_id == dept.pk and e.report_date == d]
                day_map = _build_attribution_map(day_entries, default_hod_id)
                for fac_id, plus in day_map.items():
                    for row_pk in fac_to_rows.get(int(fac_id), []):
                        # Only attribute onto the matching department block
                        row = next((x for x in hier_rows if x['row_pk'] == row_pk), None)
                        if row and row.get('dept_id') not in (None, dept.pk):
                            continue
                        attr_map_by_date[(row_pk, d)] = attr_map_by_date.get((row_pk, d), Decimal('0')) + plus
    except Exception:
        pass

    entries_map: dict[tuple, object] = {}
    for r in hier_rows:
        for d in days:
            tagged = entries_by_key_date_dept.get((r['key'], d, r.get('dept_id')), [])
            if r.get('dept_id') is None:
                # Fallback: any dept for this key on that day
                tagged = []
                for (k, day, _did), items in entries_by_key_date_dept.items():
                    if k == r['key'] and day == d:
                        tagged.extend(items)
            tagged = [(e, dn) for e, dn in tagged if e.faculty_id in r['faculty_ids']]
            merged = merge_nt_dr_entries(tagged)
            if merged:
                entries_map[(r['row_pk'], d)] = merged

    dept_title = _DeptTitle(title, getattr(departments[0], 'institute_semester', None) if departments else None)
    wb = Workbook()
    _write_rules_sheet(wb)
    for d in days:
        entries_by_fid = {}
        for r in hier_rows:
            ent = entries_map.get((r['row_pk'], d))
            if ent:
                entries_by_fid[r['row_pk']] = ent
        day_attr = {rpk: plus for (rpk, day), plus in attr_map_by_date.items() if day == d}
        _write_daily_sheet(
            wb,
            dept_title,
            d,
            row_faculties,
            entries_by_fid,
            inst,
            attr_map=day_attr,
            faculty_display_names=display_names,
            faculty_scope_meta=faculty_scope_meta,
            hod_keys=hod_keys,
        )
    _write_compile_sheet(
        wb,
        dept_title,
        week_meta,
        row_faculties,
        entries_map,
        inst,
        attr_map_by_date=attr_map_by_date,
        faculty_display_names=display_names,
        faculty_scope_meta=faculty_scope_meta,
        hod_keys=hod_keys,
    )
    return wb


def build_nt_dr_workbook(
    dept,
    faculties,
    entries,
    days: list[date],
    week: dict | None = None,
    *,
    attr_map_by_date: dict | None = None,
    compile_sheet_title: str | None = None,
    compile_banner_title: str | None = None,
    compile_banner_subtitle: str | None = None,
) -> Workbook:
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
    if attr_map_by_date is None:
        attr_map_by_date = {}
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

    from core.nt_dr_hod import assigned_hod_merge_keys_for_departments, sort_faculties_hods_first

    hod_keys = assigned_hod_merge_keys_for_departments([getattr(dept, 'pk', None)])
    faculties = sort_faculties_hods_first(list(faculties or []), hod_keys)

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
            sheet_title=compile_sheet_title,
            banner_title=compile_banner_title,
            banner_subtitle=compile_banner_subtitle,
            hod_keys=hod_keys,
        )
    return wb


def build_nt_dr_faculty_own_workbook(
    dept,
    faculty,
    entries,
    days: list[date],
    *,
    attr_by_date: dict | None = None,
) -> Workbook:
    """
    Faculty self-download: IMP RULES → one sheet per date that has an entry / HOD minus /
    attributed HOD plus → final COMPILE tab (same layout as HOD Excel).
    """
    days = list(days or [])
    if not days:
        wb = Workbook()
        ws = wb.active
        ws.title = 'COMPILE'
        ws.cell(1, 1, 'No Non-teaching DR dates with entries yet.')
        return wb

    attr_by_date = attr_by_date or {}
    attr_map_by_date = {
        (faculty.pk, d): plus
        for d, plus in attr_by_date.items()
        if plus
    }
    week = {
        'year': days[0].year,
        'week': 0,
        'monday': days[0],
        'saturday': days[-1],
        'days': list(days),
    }
    sn = (getattr(faculty, 'short_name', None) or 'FAC').strip() or 'FAC'
    return build_nt_dr_workbook(
        dept,
        [faculty],
        entries,
        days,
        week=week,
        attr_map_by_date=attr_map_by_date,
        compile_sheet_title='COMPILE',
        compile_banner_title=(
            f'NON-TEACHING DR COMPILE  ·  {dept.name}  ·  {sn}  ·  '
            f'{days[0].strftime("%d %b %Y")} – {days[-1].strftime("%d %b %Y")}'
        ),
        compile_banner_subtitle=(
            f'L.J. Institute of Engineering and Technology  ·  Own NT DR  ·  '
            f'{len(days)} date sheet(s) with entries'
        ),
    )


def build_nt_dr_multi_week_combined_workbook(
    departments,
    faculty_groups: list[dict],
    entries,
    weeks: list[dict],
) -> Workbook:
    """
    Multi-week Compile across multiple departments/semesters:
      IMP RULES → each selected week's date sheets → WK summary → final COMPILE.
    Same short_name appears once; credits from every selected department are merged.
    """
    raw_weeks = [w for w in (weeks or []) if w.get('days')]
    weeks = []
    seen_wk: set[tuple] = set()
    for w in raw_weeks:
        key = (w.get('year'), w.get('week'))
        if key in seen_wk:
            continue
        seen_wk.add(key)
        weeks.append(w)
    if not weeks:
        wb = Workbook()
        ws = wb.active
        ws.title = 'COMPILE'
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

    labels = []
    for d in departments or []:
        sem = getattr(d, 'institute_semester', None)
        if sem and sem.label and sem.label not in labels:
            labels.append(sem.label)
    inst = ' + '.join(labels) if labels else ''
    dept_title = _DeptTitle(
        'ALL SELECTED DEPARTMENTS — COMBINED',
        getattr(departments[0], 'institute_semester', None) if departments else None,
    )

    entries_list = list(entries)
    entries_by_key_date: dict[tuple[str, date], list[tuple]] = {}
    for e in entries_list:
        fac = getattr(e, 'faculty', None)
        if not fac:
            continue
        key = faculty_merge_key(fac)
        dept_name = e.department.name if getattr(e, 'department', None) else ''
        entries_by_key_date.setdefault((key, e.report_date), []).append((e, dept_name))

    from core.nt_dr_hod import assigned_hod_merge_keys_for_departments, sort_faculties_hods_first

    hod_keys = assigned_hod_merge_keys_for_departments(
        [getattr(d, 'pk', None) for d in (departments or [])]
    )

    display_names: dict[int, str] = {}
    faculty_scope_meta: dict[int, tuple[str, str]] = {}
    rep_faculties = []
    for g in faculty_groups:
        rep = g['rep']
        rep_faculties.append(rep)
        if len(g.get('dept_names') or []) > 1:
            display_names[rep.pk] = f"{rep.full_name}\n({', '.join(g['dept_names'])})"
        else:
            display_names[rep.pk] = rep.full_name
        faculty_scope_meta[rep.pk] = (
            ', '.join(g.get('semester_labels') or []),
            ', '.join(g.get('dept_names') or []),
        )
    rep_faculties = sort_faculties_hods_first(rep_faculties, hod_keys)

    attr_map_by_date: dict[tuple[int, date], Decimal] = {}
    try:
        from core.models import NonTeachingDrPeriod
        from core.nt_dr_hod import default_hod_faculty_id

        for dept in departments or []:
            period = NonTeachingDrPeriod.objects.filter(department=dept).first()
            default_hod_id = default_hod_faculty_id(dept, period)
            for d in all_days:
                day_entries = [
                    e for e in entries_list if e.department_id == dept.pk and e.report_date == d
                ]
                day_map = _build_attribution_map(day_entries, default_hod_id)
                for fac_id, plus in day_map.items():
                    fac_obj = next(
                        (f for g in faculty_groups for f in g['faculties'] if f.pk == fac_id),
                        None,
                    )
                    if not fac_obj:
                        from core.models import Faculty as FacModel

                        fac_obj = FacModel.objects.filter(pk=fac_id).only('pk', 'short_name').first()
                        if not fac_obj:
                            continue
                    key = faculty_merge_key(fac_obj)
                    rep = next((g['rep'] for g in faculty_groups if g['key'] == key), None)
                    if not rep:
                        continue
                    attr_map_by_date[(rep.pk, d)] = (
                        attr_map_by_date.get((rep.pk, d), Decimal('0')) + plus
                    )
    except Exception:
        pass

    entries_map: dict[tuple, object] = {}
    for g in faculty_groups:
        rep = g['rep']
        for d in all_days:
            tagged = entries_by_key_date.get((g['key'], d), [])
            tagged = [(e, dn) for e, dn in tagged if e.faculty_id in g['faculty_ids']]
            merged = merge_nt_dr_entries(tagged)
            if merged:
                entries_map[(rep.pk, d)] = merged

    wb = Workbook()
    _write_rules_sheet(wb)
    used_week_sheet_names: set[str] = {'IMP RULES', 'COMPILE'}
    n_dept = len(departments or [])
    for w in weeks:
        week_no = w.get('week') or 0
        mon = w['monday'].strftime('%d%b')
        sat = w['saturday'].strftime('%d%b')
        for d in w['days']:
            entries_by_fid = {}
            for g in faculty_groups:
                tagged = entries_by_key_date.get((g['key'], d), [])
                tagged = [(e, dn) for e, dn in tagged if e.faculty_id in g['faculty_ids']]
                merged = merge_nt_dr_entries(tagged)
                if merged:
                    entries_by_fid[g['rep'].pk] = merged
            day_attr = {
                rep_pk: plus for (rep_pk, day), plus in attr_map_by_date.items() if day == d
            }
            _write_daily_sheet(
                wb,
                dept_title,
                d,
                rep_faculties,
                entries_by_fid,
                inst,
                attr_map=day_attr,
                faculty_display_names=display_names,
                faculty_scope_meta=faculty_scope_meta,
                hod_keys=hod_keys,
            )

        wk_sheet = f'WK{week_no} {mon}-{sat}'[:31]
        n = 2
        while wk_sheet.upper() in {s.upper() for s in used_week_sheet_names} or wk_sheet in wb.sheetnames:
            wk_sheet = f'WK{week_no}_{n}'[:31]
            n += 1
        used_week_sheet_names.add(wk_sheet)
        _write_compile_sheet(
            wb,
            dept_title,
            w,
            rep_faculties,
            entries_map,
            inst,
            attr_map_by_date=attr_map_by_date,
            faculty_display_names=display_names,
            faculty_scope_meta=faculty_scope_meta,
            sheet_title=wk_sheet,
            banner_title=(
                f'NON-TEACHING DR  ·  WEEK {week_no}  ·  {n_dept} dept(s) combined  ·  {inst}  ·  '
                f'{_week_range_label(w)}'
            ),
            banner_subtitle=(
                f'All dates in Week {week_no}: '
                f'{", ".join(d.strftime("%d %b %a") for d in w["days"])}  ·  '
                f'Faculty in multiple departments appear once (credits combined)'
            ),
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
        dept_title,
        grand,
        rep_faculties,
        entries_map,
        inst,
        attr_map_by_date=attr_map_by_date,
        faculty_display_names=display_names,
        faculty_scope_meta=faculty_scope_meta,
        sheet_title='COMPILE',
        banner_title=(
            f'NON-TEACHING DR COMPILE  ·  {n_dept} dept(s) combined  ·  {inst}  ·  '
            f'{len(weeks)} week(s): {week_labels}'
        ),
        banner_subtitle=(
            f'Combined totals for all selected weeks & departments  ·  {len(all_days)} day(s)  ·  '
            f'{all_days[0].strftime("%d %b %Y")} – {all_days[-1].strftime("%d %b %Y")}  ·  '
            f'Same faculty once across departments'
        ),
        hod_keys=hod_keys,
    )
    return wb


def build_nt_dr_multi_week_workbook(dept, faculties, entries, weeks: list[dict]) -> Workbook:
    """
    Multi-week Compile NT DR workbook:
      IMP RULES → for each selected week: all daily date sheets → then WK compile sheet
      → final COMPILE sheet across all selected weeks.
    """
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

    attr_map_by_date: dict[tuple, Decimal] = {}
    if build_hod_attribution_for_date:
        for d in all_days:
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
            if d not in seen_days:
                continue
            day_map = _build_attribution_map(day_entries, default_hod_id)
            for fac_id, plus in day_map.items():
                attr_map_by_date[(fac_id, d)] = plus

    from core.nt_dr_hod import assigned_hod_merge_keys_for_departments, sort_faculties_hods_first

    hod_keys = assigned_hod_merge_keys_for_departments([getattr(dept, 'pk', None)])
    faculties = sort_faculties_hods_first(list(faculties or []), hod_keys)

    wb = Workbook()
    _write_rules_sheet(wb)

    used_week_sheet_names: set[str] = {'IMP RULES', 'COMPILE'}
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
                hod_keys=hod_keys,
            )

        wk_sheet = f'WK{week_no} {mon}-{sat}'[:31]
        n = 2
        while wk_sheet.upper() in {s.upper() for s in used_week_sheet_names} or wk_sheet in wb.sheetnames:
            wk_sheet = f'WK{week_no}_{n}'[:31]
            n += 1
        used_week_sheet_names.add(wk_sheet)
        _write_compile_sheet(
            wb,
            dept,
            w,
            faculties,
            entries_map,
            inst,
            attr_map_by_date=attr_map_by_date,
            sheet_title=wk_sheet,
            banner_title=(
                f'NON-TEACHING DR  ·  WEEK {week_no}  ·  {dept.name}  ·  {inst}  ·  '
                f'{_week_range_label(w)}'
            ),
            banner_subtitle=(
                f'All dates in Week {week_no}: '
                f'{", ".join(d.strftime("%d %b %a") for d in w["days"])}'
            ),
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
        banner_title=(
            f'NON-TEACHING DR COMPILE  ·  {dept.name}  ·  {inst}  ·  '
            f'{len(weeks)} week(s): {week_labels}'
        ),
        banner_subtitle=(
            f'Combined totals for all selected weeks  ·  {len(all_days)} day(s)  ·  '
            f'{all_days[0].strftime("%d %b %Y")} – {all_days[-1].strftime("%d %b %Y")}'
        ),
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
