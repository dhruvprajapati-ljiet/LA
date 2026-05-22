"""
Bulk import for SIF pages 34–37 (Hostel, Co-curricular, Scholarship L/R) and page 40
(Manishbhai L — friends' circle grid) from a wide student-details workbook
(e.g. formate of studenst details.xlsx). One semester band per upload, chosen in the UI.
"""
from __future__ import annotations

import re
from collections import OrderedDict
from datetime import date, datetime, time
from typing import Any

from core.sif_d2d_excel_import import normalize_enrollment, normalize_header

HOSTEL_SECTION_KEY = '39_34_hostel_data_d'
CO_CURRICULAR_SECTION_KEY = '40_35_co_curricular_r'
SCHOLARSHIP_L_SECTION_KEY = '41_36_scholarship_l'
SCHOLARSHIP_R_SECTION_KEY = '42_37_scholarship_r'
MANISHBHAI_SECTION_KEY = '45_40_manishbhai_l'

MISC_PAGE_CHOICES: list[tuple[str, str]] = [
    (
        'all',
        'All — hostel, co-curricular, scholarship & page 40 friends (one sheet)',
    ),
    ('hostel', '34 Hostel / PG data only'),
    ('co_curricular', '35 Co-curricular & extra-curricular only'),
    ('scholarship', '36–37 Scholarship only (Sem 1–4 → L, Sem 5–8 → R)'),
    ('manishbhai_friends', '40 Manishbhai L (friends circle) only'),
]

MISC_SEM_CHOICES: list[tuple[str, str]] = [
    ('sem_1', 'Sem-1'),
    ('sem_2', 'Sem-2'),
    ('sem_3', 'Sem-3'),
    ('sem_4', 'Sem-4'),
    ('sem_5', 'Sem-5'),
    ('sem_6', 'Sem-6'),
    ('sem_7', 'Sem-7'),
    ('sem_8', 'Sem-8'),
]


def misc_semester_index(sem_choice: str) -> int | None:
    m = re.match(r'^sem_(\d+)$', (sem_choice or '').strip().lower())
    if not m:
        return None
    n = int(m.group(1))
    return n if 1 <= n <= 8 else None


def scholarship_section_key_for_semester(sem_num: int) -> str | None:
    if 1 <= sem_num <= 4:
        return SCHOLARSHIP_L_SECTION_KEY
    if 5 <= sem_num <= 8:
        return SCHOLARSHIP_R_SECTION_KEY
    return None


def resolve_misc_import_target(page_kind: str, sem_choice: str) -> tuple[str | None, str | None]:
    """
    Returns (section_key, error_message).
    """
    pk = (page_kind or '').strip().lower()
    sn = misc_semester_index(sem_choice)
    if sn is None:
        return None, 'Invalid semester.'
    if pk == 'hostel':
        return HOSTEL_SECTION_KEY, None
    if pk == 'co_curricular':
        return CO_CURRICULAR_SECTION_KEY, None
    if pk == 'scholarship':
        sk = scholarship_section_key_for_semester(sn)
        if not sk:
            return None, 'Scholarship is only available for semesters 1–8.'
        return sk, None
    if pk == 'manishbhai_friends':
        return MANISHBHAI_SECTION_KEY, None
    return None, 'Invalid page type.'


def _fmt_cell(val: Any) -> str:
    if val is None:
        return ''
    if isinstance(val, bool):
        return 'Yes' if val else 'No'
    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0 and val.microsecond == 0:
            return val.strftime('%d-%m-%Y')
        return val.strftime('%d-%m-%Y %H:%M')
    if isinstance(val, date):
        return val.strftime('%d-%m-%Y')
    if isinstance(val, time):
        return val.strftime('%H:%M')
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if isinstance(val, float) and val == int(val):
            return str(int(val))
        return str(val)
    s = str(val).strip()
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s


def find_student_details_header_row(ws: Any, max_scan: int = 15) -> int | None:
    for r in range(1, max_scan + 1):
        parts: list[str] = []
        for c in range(1, 12):
            n = normalize_header(ws.cell(r, c).value)
            if n:
                parts.append(n)
        joined = ' '.join(parts)
        if 'enrollment' in joined:
            return r
    return None


def map_student_details_columns(ws: Any, header_row: int) -> dict[str, int]:
    colmap: dict[str, int] = {}
    max_c = min(ws.max_column + 1, 48)
    for c in range(1, max_c):
        n = normalize_header(ws.cell(header_row, c).value)
        if not n:
            continue
        if 'enrollment' in n:
            colmap.setdefault('enrollment', c)
        elif 'name' in n and 'scholarship' in n and 'student' not in n:
            colmap.setdefault('sch_name', c)
        elif 'scholarship' in n and 'sanction' in n and 'amount' in n:
            colmap.setdefault('sch_sanctioned', c)
        elif 'scholarship' in n and 'received' in n and 'amount' in n:
            colmap.setdefault('sch_received', c)
        elif 'student' in n and 'bank account' in n and ('no' in n or 'number' in n):
            colmap.setdefault('sch_bank_acct', c)
        elif 'student' in n and 'bank name' in n:
            colmap.setdefault('sch_bank_name', c)
        elif 'bank branch' in n:
            colmap.setdefault('sch_bank_branch', c)
        elif 'ifsc' in n:
            colmap.setdefault('sch_ifsc', c)
        elif 'student' in n and 'as per' in n:
            colmap.setdefault('sch_bank_holder', c)
        elif 'technical' in n and 'event' in n:
            colmap.setdefault('cocurr_technical', c)
        elif 'sports' in n and 'event' in n:
            colmap.setdefault('cocurr_sports', c)
        elif 'cultural' in n and 'event' in n:
            colmap.setdefault('cocurr_cultural', c)
        elif 'pg' in n and 'hostel' in n and 'address' in n:
            colmap.setdefault('hostel_address', c)
        elif 'monthly' in n and 'rent' in n:
            colmap.setdefault('hostel_rent', c)
        elif 'rector' in n and 'name' in n:
            colmap.setdefault('hostel_rector', c)
        elif 'rector' in n and 'mob' in n:
            colmap.setdefault('hostel_rector_mob', c)
        elif 'roommate' in n and 'name' in n:
            colmap.setdefault('hostel_roommate', c)
        elif 'roommate' in n and 'mob' in n:
            colmap.setdefault('hostel_roommate_mob', c)
        elif 'friend' in n and '1' in n and 'name' in n:
            colmap.setdefault('friend1_name', c)
        elif 'friend' in n and '1' in n and 'enroll' in n:
            colmap.setdefault('friend1_enroll', c)
        elif 'friend' in n and '1' in n and ('mob' in n or 'mobile' in n):
            colmap.setdefault('friend1_mob', c)
        elif 'friend' in n and '2' in n and 'name' in n:
            colmap.setdefault('friend2_name', c)
        elif 'friend' in n and '2' in n and 'enroll' in n:
            colmap.setdefault('friend2_enroll', c)
        elif 'friend' in n and '2' in n and ('mob' in n or 'mobile' in n):
            colmap.setdefault('friend2_mob', c)
        elif n == 'cpi':
            if 'friend1_cpi' not in colmap:
                colmap['friend1_cpi'] = c
            else:
                colmap.setdefault('friend2_cpi', c)
    return colmap


def _cell(ws: Any, r: int, c: int | None) -> Any:
    if not c:
        return None
    return ws.cell(r, c).value


def parse_student_misc_details_sheet(ws: Any) -> tuple[list[dict[str, Any]], str | None]:
    hr = find_student_details_header_row(ws)
    if hr is None:
        return [], 'Could not find a header row with ENROLLMENT NO.'
    cmap = map_student_details_columns(ws, hr)
    if 'enrollment' not in cmap:
        return [], 'No enrollment column in header row.'
    en_c = cmap['enrollment']
    records: list[dict[str, Any]] = []
    for r in range(hr + 1, ws.max_row + 1):
        en_key = normalize_enrollment(_cell(ws, r, en_c))
        if not en_key or not en_key.isdigit() or len(en_key) < 5:
            continue
        sch = {
            'name': _fmt_cell(_cell(ws, r, cmap.get('sch_name'))),
            'sanctioned': _fmt_cell(_cell(ws, r, cmap.get('sch_sanctioned'))),
            'received': _fmt_cell(_cell(ws, r, cmap.get('sch_received'))),
            'account': _fmt_cell(_cell(ws, r, cmap.get('sch_bank_acct'))),
            'bank_name': _fmt_cell(_cell(ws, r, cmap.get('sch_bank_name'))),
            'branch': _fmt_cell(_cell(ws, r, cmap.get('sch_bank_branch'))),
            'ifsc': _fmt_cell(_cell(ws, r, cmap.get('sch_ifsc'))),
            'bank_holder': _fmt_cell(_cell(ws, r, cmap.get('sch_bank_holder'))),
        }
        cocurr = {
            'technical': _fmt_cell(_cell(ws, r, cmap.get('cocurr_technical'))),
            'sports': _fmt_cell(_cell(ws, r, cmap.get('cocurr_sports'))),
            'cultural': _fmt_cell(_cell(ws, r, cmap.get('cocurr_cultural'))),
        }
        hostel = {
            'address': _fmt_cell(_cell(ws, r, cmap.get('hostel_address'))),
            'rent': _fmt_cell(_cell(ws, r, cmap.get('hostel_rent'))),
            'rector': _fmt_cell(_cell(ws, r, cmap.get('hostel_rector'))),
            'rector_mob': _fmt_cell(_cell(ws, r, cmap.get('hostel_rector_mob'))),
            'roommate': _fmt_cell(_cell(ws, r, cmap.get('hostel_roommate'))),
            'roommate_mob': _fmt_cell(_cell(ws, r, cmap.get('hostel_roommate_mob'))),
        }
        friends = {
            'name1': _fmt_cell(_cell(ws, r, cmap.get('friend1_name'))),
            'enroll1': _fmt_cell(_cell(ws, r, cmap.get('friend1_enroll'))),
            'mob1': _fmt_cell(_cell(ws, r, cmap.get('friend1_mob'))),
            'cpi1': _fmt_cell(_cell(ws, r, cmap.get('friend1_cpi'))),
            'name2': _fmt_cell(_cell(ws, r, cmap.get('friend2_name'))),
            'enroll2': _fmt_cell(_cell(ws, r, cmap.get('friend2_enroll'))),
            'mob2': _fmt_cell(_cell(ws, r, cmap.get('friend2_mob'))),
            'cpi2': _fmt_cell(_cell(ws, r, cmap.get('friend2_cpi'))),
        }
        records.append(
            {
                'enrollment_key': en_key,
                'scholarship': sch,
                'cocurr': cocurr,
                'hostel': hostel,
                'friends': friends,
            }
        )
    return records, None


def parse_student_misc_workbook(wb: Any) -> tuple[list[dict[str, Any]], list[str]]:
    all_recs: list[dict[str, Any]] = []
    warnings: list[str] = []
    for name in wb.sheetnames:
        ws = wb[name]
        recs, err = parse_student_misc_details_sheet(ws)
        if err:
            warnings.append(f'{name}: {err}')
            continue
        if recs:
            all_recs.extend(recs)
        elif name == wb.sheetnames[0]:
            warnings.append(f'{name}: no data rows with enrollment numbers.')
    return all_recs, warnings


def group_misc_by_enrollment(records: list[dict[str, Any]]) -> "OrderedDict[str, dict[str, Any]]":
    g: OrderedDict[str, dict[str, Any]] = OrderedDict()
    for rec in records:
        k = rec.get('enrollment_key') or ''
        if k:
            g[k] = rec
    return g


def build_hostel_semester_patch(sem_num: int, hostel: dict[str, Any]) -> dict[str, str]:
    """Semester block: two template rows; fill row 1 with Excel, clear row 2."""
    primary_row = 3 + 2 * (sem_num - 1)
    vals = [
        hostel.get('address'),
        hostel.get('rent'),
        hostel.get('rector'),
        hostel.get('rector_mob'),
        hostel.get('roommate'),
        hostel.get('roommate_mob'),
    ]
    out: dict[str, str] = {}
    for i, v in enumerate(vals):
        out[f'R{primary_row}C{i + 2}'] = _fmt_cell(v)
    for i in range(6):
        out[f'R{primary_row + 1}C{i + 2}'] = ''
    return out


def build_cocurricular_semester_patch(sem_num: int, cocurr: dict[str, Any]) -> dict[str, str]:
    tr = 3 + sem_num
    sr = 13 + sem_num
    cr = 23 + sem_num
    return {
        f'R{tr}C3': _fmt_cell(cocurr.get('technical')),
        f'R{sr}C3': _fmt_cell(cocurr.get('sports')),
        f'R{cr}C3': _fmt_cell(cocurr.get('cultural')),
    }


def build_manishbhai_friends_semester_patch(sem_num: int, friends: dict[str, Any]) -> dict[str, str]:
    """
    One semester band on page 40: two template rows; friend name on primary row (C2/C5),
    enrollment on continuation row (same columns), mob and CPI on primary row (C3–C4, C6–C7).
    """
    if not (1 <= sem_num <= 8):
        return {}
    pr = 3 + 2 * (sem_num - 1)
    f = friends or {}
    return {
        f'R{pr}C2': _fmt_cell(f.get('name1')),
        f'R{pr + 1}C2': _fmt_cell(f.get('enroll1')),
        f'R{pr}C3': _fmt_cell(f.get('mob1')),
        f'R{pr}C4': _fmt_cell(f.get('cpi1')),
        f'R{pr}C5': _fmt_cell(f.get('name2')),
        f'R{pr + 1}C5': _fmt_cell(f.get('enroll2')),
        f'R{pr}C6': _fmt_cell(f.get('mob2')),
        f'R{pr}C7': _fmt_cell(f.get('cpi2')),
    }


def build_scholarship_semester_patch(sem_num: int, sch: dict[str, Any]) -> dict[str, str]:
    sk = scholarship_section_key_for_semester(sem_num)
    if not sk:
        return {}
    if sk == SCHOLARSHIP_L_SECTION_KEY:
        block = sem_num - 1
    else:
        block = sem_num - 5
    base = 2 + 8 * block
    ordered_vals = [
        sch.get('name'),
        sch.get('sanctioned'),
        sch.get('received'),
        sch.get('account'),
        sch.get('bank_name'),
        sch.get('branch'),
        sch.get('ifsc'),
        sch.get('bank_holder'),
    ]
    out: dict[str, str] = {}
    for i, v in enumerate(ordered_vals):
        out[f'R{base + i}C3'] = _fmt_cell(v)
    return out


def build_misc_patch_for_page(page_kind: str, sem_num: int, rec: dict[str, Any]) -> dict[str, str]:
    pk = (page_kind or '').strip().lower()
    if pk == 'hostel':
        return build_hostel_semester_patch(sem_num, rec.get('hostel') or {})
    if pk == 'co_curricular':
        return build_cocurricular_semester_patch(sem_num, rec.get('cocurr') or {})
    if pk == 'scholarship':
        return build_scholarship_semester_patch(sem_num, rec.get('scholarship') or {})
    if pk == 'manishbhai_friends':
        return build_manishbhai_friends_semester_patch(sem_num, rec.get('friends') or {})
    return {}


def merge_payload_patch(existing: dict | None, patch: dict[str, str]) -> dict[str, str]:
    out = dict(existing) if isinstance(existing, dict) else {}
    out.update(patch)
    return out
