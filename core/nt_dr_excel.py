"""Excel export for Non-Teaching Daily Report (daily sheets + weekly compile)."""
from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal
from io import BytesIO

from django.http import HttpResponse
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.nt_dr_credits import RULES, breakdown_from_values, hod_attributed_minus, values_from_entry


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
# 35 BOS practice book cr, 36 BOS timetable cr, 37 BOS credit,
# 38 EOS indiv projects, 39 EOS group projects,
# 40 Softcopy load, 41 Softcopy credit (×0.02),
# 42 Daily absent entry, 43 Daily absent credit (÷75),
# 44 PhD/BTech cr, 45 GTU marks count, 46 EOS credit,
# 47 Leave, 48 Error desc, 49 Error cr, 50 Delay desc, 51 Delay days, 52 Delay cr,
# 53 Comment desc, 54 Comment cr, 55 Extra desc, 56 Extra cr,
# 57 Other HOD initials, 58 Other minus, 59 Other plus, 60 HOD credit,
# 61 Total NT, 62 Faculty initials

NCOLS = 62

HEADERS_ROW3 = [
    (1, 1, 'Sr', 'fac'),
    (2, 4, 'Faculty details', 'fac'),
    (5, 5, 'Faculty initials', 'fac'),
    (6, 7, 'Load adjustment done', 'load'),
    (8, 15, 'Parent interaction', 'parent'),
    (16, 21, 'Follow up (less attendance / any other / SMS)', 'follow'),
    (22, 26, 'SIF / SIP credit', 'sif'),
    (27, 29, 'Extra working hours', 'ewh'),
    (30, 34, 'Any other activity', 'aoa'),
    (35, 37, 'Beginning of semester (first week)', 'bos'),
    (38, 46, 'End of semester (last week)', 'eos'),
    (47, 60, 'HOD section', 'hod'),
    (61, 62, 'Summary', 'total'),
]

SUB_HEADERS = [
    (1, 'Sr No.'),
    (2, 'Name'),
    (3, 'DOJ'),
    (4, 'Mobile'),
    (5, 'Initials'),
    (6, 'Hours\n(0.1 / hour)'),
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
    (22, 'Counseling\n(1 = 3)'),
    (23, 'SIF hardcopy\n(1 = 4)'),
    (24, 'SIF softcopy\n(1 = 6)'),
    (25, 'SIP office hrs\n(1 = 5 hrs)'),
    (26, 'SIF/SIP credit'),
    (27, 'Activity description'),
    (28, 'Total hours\n(1 = 5 hrs)'),
    (29, 'Credit'),
    (30, 'Defined (LJU rules)\ndescription'),
    (31, 'Defined credit'),
    (32, 'Not defined\ndescription'),
    (33, 'Hours\n(1 = 5 hrs)'),
    (34, 'Activity credit'),
    (35, 'Practice book\ncredit'),
    (36, 'Timetable prep\ncredit (LJU)'),
    (37, 'Begin-sem credit'),
    (38, 'Individual projects\n(0.025 each)'),
    (39, 'Group projects\n(0.025 each)'),
    (40, 'Softcopy att.\neffective load'),
    (41, 'Softcopy credit\n(load × 0.02)'),
    (42, 'Daily absent\nentry value'),
    (43, 'Daily absent credit\n(value ÷ 75)'),
    (44, 'PhD / BE-BTech\ncredit'),
    (45, 'GTU marks\nentries'),
    (46, 'End-sem credit'),
    (47, 'Leave taken\n+ credit (−1, 0, …)'),
    (48, 'Error in work\ndescription'),
    (49, 'Error minus credit'),
    (50, 'Delay description'),
    (51, 'Delay days'),
    (52, 'Delay minus credit'),
    (53, 'HOD comment'),
    (54, 'Comment minus'),
    (55, 'Extra work by HOD'),
    (56, 'Extra plus credit'),
    (57, 'Other HOD initials'),
    (58, 'Other HOD minus'),
    (59, 'Other HOD plus'),
    (60, 'HOD net credit'),
    (61, 'Total NT credit'),
    (62, 'Faculty initials'),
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
    38: 12, 39: 12, 40: 12, 41: 12, 42: 12, 43: 12, 44: 12, 45: 10, 46: 12,
    47: 10, 48: 16, 49: 12, 50: 16, 51: 10, 52: 12,
    53: 16, 54: 12, 55: 16, 56: 12, 57: 12, 58: 12, 59: 12, 60: 12,
    61: 14, 62: 12,
}

FILLS['bos'] = PatternFill('solid', fgColor='FDBA74')
FILLS['eos'] = PatternFill('solid', fgColor='C4B5FD')

SUB_FILL_BY_COL = {}
for a, b, _t, key in HEADERS_ROW3:
    for c in range(a, b + 1):
        SUB_FILL_BY_COL[c] = FILLS[key]


def _write_daily_sheet(wb: Workbook, dept, report_date: date, faculties, entries_by_fid: dict, inst_label: str, attr_map: dict | None = None):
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
        vals = {
            1: i,
            2: fac.full_name,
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
            22: entry.sif_counseling_count if entry else 0,
            23: entry.sif_hardcopy_count if entry else 0,
            24: entry.sif_softcopy_count if entry else 0,
            25: float(entry.sip_office_hours) if entry else 0,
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
            44: float(entry.eos_phd_btech_credit) if entry else 0,
            45: entry.eos_gtu_marks_count if entry else 0,
            46: float(bd['eos']),
            47: ((entry.hod_leave_taken if entry else '') or '') + (
                f' ({entry.hod_leave_credit})' if entry and entry.hod_leave_credit else ''
            ),
            48: (entry.hod_error_desc if entry else '') or '',
            49: float(entry.hod_error_credit) if entry else 0,
            50: (entry.hod_delay_desc if entry else '') or '',
            51: entry.hod_delay_days if entry else 0,
            52: float(entry.hod_delay_credit) if entry else 0,
            53: (entry.hod_comment_desc if entry else '') or '',
            54: float(entry.hod_comment_credit) if entry else 0,
            55: (entry.hod_extra_desc if entry else '') or '',
            56: float(entry.hod_extra_credit) if entry else 0,
            57: (entry.hod_other_hod_initials if entry else '') or '',
            58: float(entry.hod_other_minus) if entry else 0,
            59: float(entry.hod_other_plus) if entry else 0,
            60: float(bd['hod_credit']),
            61: float(total_with_hod),
            62: fac.short_name,
        }
        for c, v in vals.items():
            cell = _cell(ws, r, c, v, fill, BODY, LEFT if c in (2, 8, 9, 27, 30, 32, 48, 50, 53, 55) else WRAP)
            if c in (7, 15, 21, 26, 29, 34, 37, 41, 43, 44, 46, 60, 61):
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
        38, 39, 40, 41, 42, 43, 44, 45, 46,
        49, 51, 52, 54, 56, 58, 59, 60, 61,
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


def _write_compile_sheet(wb: Workbook, dept, week: dict, faculties, entries_map: dict, inst_label: str, attr_map_by_date: dict | None = None):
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
            'sif_counseling_count', 'sif_hardcopy_count', 'sif_softcopy_count', 'sip_office_hours',
            'ewh_hours', 'aoa_defined_credit', 'aoa_undefined_hours',
            'bos_practice_book_credit', 'bos_timetable_prep_credit',
            'eos_indiv_projects_count', 'eos_group_projects_count', 'eos_softcopy_attendance_load',
            'eos_daily_absent_entry', 'eos_phd_btech_credit', 'eos_gtu_marks_count',
            'hod_leave_credit', 'hod_error_credit', 'hod_delay_credit', 'hod_comment_credit',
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

        vals = {
            1: i,
            2: fac.full_name,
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
            22: int(agg['sif_counseling_count']),
            23: int(agg['sif_hardcopy_count']),
            24: int(agg['sif_softcopy_count']),
            25: float(agg['sip_office_hours']),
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
            44: float(agg['eos_phd_btech_credit']),
            45: int(agg['eos_gtu_marks_count']),
            46: float(bd['eos']),
            47: t('hod_leave_taken') + (f' ({float(agg["hod_leave_credit"])})' if agg['hod_leave_credit'] else ''),
            48: t('hod_error_desc'),
            49: float(agg['hod_error_credit']),
            50: t('hod_delay_desc'),
            51: int(agg['hod_delay_days']),
            52: float(agg['hod_delay_credit']),
            53: t('hod_comment_desc'),
            54: float(agg['hod_comment_credit']),
            55: t('hod_extra_desc'),
            56: float(agg['hod_extra_credit']),
            57: t('hod_other_hod_initials'),
            58: float(agg['hod_other_minus']),
            59: float(agg['hod_other_plus']),
            60: float(bd['hod_credit']),
            61: float(total_week),
            62: fac.short_name,
        }

        for c, v in vals.items():
            cell = _cell(ws, r, c, v, fill, BODY, LEFT if c in (2, 8, 9, 27, 30, 32, 48, 50, 53, 55) else WRAP)
            if c in (7, 15, 21, 26, 29, 34, 37, 41, 43, 44, 46, 60, 61):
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
        38, 39, 40, 41, 42, 43, 44, 45, 46,
        49, 51, 52, 54, 56, 58, 59, 60, 61,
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


def build_nt_dr_workbook(dept, faculties, entries, days: list[date], week: dict | None = None) -> Workbook:
    inst = ''
    if getattr(dept, 'institute_semester', None):
        inst = dept.institute_semester.label

    # Resolve default HOD id from period
    default_hod_id = None
    try:
        from core.models import NonTeachingDrPeriod
        period = NonTeachingDrPeriod.objects.filter(department=dept).first()
        default_hod_id = period.assigned_hod_id if period else None
    except Exception:
        pass

    entries_by_date_fid: dict[date, dict] = {}
    entries_map: dict[tuple, object] = {}
    entries_by_date: dict[date, list] = {}
    for e in entries:
        entries_by_date_fid.setdefault(e.report_date, {})[e.faculty_id] = e
        entries_map[(e.faculty_id, e.report_date)] = e
        entries_by_date.setdefault(e.report_date, []).append(e)

    # Per-date attribution maps: faculty_id → attributed plus for that date
    attr_map_by_date: dict[tuple, Decimal] = {}
    for d, day_entries in entries_by_date.items():
        day_map = _build_attribution_map(day_entries, default_hod_id)
        for fac_id, plus in day_map.items():
            attr_map_by_date[(fac_id, d)] = plus

    wb = Workbook()
    _write_rules_sheet(wb)
    for d in days:
        # Build per-day attr_map (faculty_id → plus) for this date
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
