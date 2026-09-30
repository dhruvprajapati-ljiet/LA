"""Import faculty extended profile rows from fac.xlsx (match on Initial → short name)."""
from __future__ import annotations

import re
from datetime import date, datetime
from io import BytesIO
from typing import Any

from django.db.models import QuerySet
from openpyxl import load_workbook

from core.faculty_scope import portal_faculty_root
from core.models import Faculty


def _detect_short_name_from_username(username: str) -> str:
    if not username:
        return ''
    u = username.strip()
    m = re.match(r'^([A-Za-z]+)', u)
    base = (m.group(1) if m else u).strip()
    return base.upper() if len(base) <= 6 else base[:6].upper()


def _faculty_short_name(faculty: Faculty) -> str:
    stored = (faculty.short_name or '').strip()
    if stored:
        return stored
    if faculty.user_id and faculty.user:
        return _detect_short_name_from_username(faculty.user.username)
    return ''

# Canonical keys aligned to fac.xlsx (row-0 / row-1 merged headers).
FACULTY_PROFILE_FIELD_KEYS = (
    'full_name',
    'initial',
    'pan_no',
    'biometric_no',
    'employee_code',
    'qualification_degree',
    'qualification_university',
    'qualification_attained_date',
    'designation',
    'designation_norms',
    'date_designated_professor',
    'date_of_joining',
    'date_of_birth',
    'profile_department_code',
    'department_as_per_qualification',
    'ljiet_role',
    'current_hod_name',
    'specialization',
    'research_paper_publication',
    'phd_guidance',
    'faculty_receiving_phd',
    'mobile_no',
    'email',
)

_HEADER_ALIASES: dict[str, tuple[str, ...]] = {
    'full_name': ('name of the facult', 'name of faculty', 'name of the faculty'),
    'initial': ('initial',),
    'pan_no': ('pan no', 'pan no.'),
    'biometric_no': ('biometric no', 'biometric no.'),
    'employee_code': ('employee code',),
    'qualification_degree': ('degree (highest degree)', 'degree highest degree'),
    'qualification_university': ('university',),
    'qualification_attained_date': (
        'date, month and year of attaining higher qualification',
        'date month and year of attaining higher qualification',
    ),
    'designation': ('designation as per the institution',),
    'designation_norms': ('designation as per norms',),
    'date_designated_professor': (
        'date on which designated as professor/ associate professor',
        'date on which designated as professor associate professor',
    ),
    'date_of_joining': ('date of joining the institution', 'date of joining'),
    'date_of_birth': ('date of birth', 'dob', 'birth date', 'birthday'),
    'profile_department_code': (
        'currnet department as per our system',
        'current department as per our system',
        'current department as per ljiet system',
    ),
    'department_as_per_qualification': (
        'name of  department as per qualification',
        'name of department as per qualification',
    ),
    'ljiet_role': (
        'hod/ faculty/ admin (as per ljiet system)',
        'hod/ faculty /admin (as per ljiet system)',
        'hod faculty admin (as per ljiet system)',
        'hod faculty admin as per ljiet system',
    ),
    'current_hod_name': ('current hod name',),
    'specialization': ('specialization',),
    'research_paper_publication': ('research paper publication',),
    'phd_guidance': ('ph.d. guidance', 'phd guidance'),
    'faculty_receiving_phd': (
        'faculty receiving ph.d. during the assessment years',
        'faculty receiving phd during the assessment years',
    ),
    'mobile_no': ('mobile number', 'mobile no'),
    'email': ('email id', 'email'),
}


def _norm_header(v: Any) -> str:
    s = re.sub(r'\s+', ' ', str(v or '')).strip().lower()
    return re.sub(r'[^a-z0-9 /]', '', s)


def _cell_str(v: Any) -> str:
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'Yes' if v else 'No'
    if isinstance(v, (datetime, date)):
        if isinstance(v, datetime) and (v.hour or v.minute or v.second):
            return v.strftime('%d-%m-%Y')
        return v.strftime('%d-%m-%Y')
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return re.sub(r'\s+', ' ', str(v)).strip()


def _parse_flexible_date(v: Any) -> date | None:
    if v is None or v == '':
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = _cell_str(v)
    if not s or s in ('0', '-', 'NA', 'N/A', '—'):
        return None
    for fmt in ('%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y', '%d-%m-%y', '%d/%m/%y', '%m/%d/%Y'):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
  # dd/mm/yyyy with 4-digit year at end
    m = re.match(r'^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$', s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000 if y < 50 else 1900
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    return None


def _header_matches_alias(key: str, alias: str, hdr: str) -> bool:
    """Match when the normalized alias appears in the column header (not the reverse)."""
    if not alias or not hdr:
        return False
    if alias not in hdr:
        return False
    if key == 'ljiet_role' and 'ljiet system' not in hdr:
        return False
    if key == 'department_as_per_qualification' and 'qualification' not in hdr:
        return False
    if key == 'profile_department_code' and 'department' not in hdr:
        return False
    return True


def _build_column_map(ws) -> dict[str, int]:
    rows = []
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=2, values_only=True)):
        rows.append(list(row or []))
    if not rows:
        return {}
    max_cols = max(len(r) for r in rows)
    merged: list[str] = []
    for c in range(max_cols):
        parts = []
        for r in rows:
            if c < len(r) and r[c] is not None and str(r[c]).strip():
                parts.append(_norm_header(r[c]))
        merged.append(' '.join(parts).strip())

    candidates: list[tuple[int, str, int]] = []
    for key, aliases in _HEADER_ALIASES.items():
        for idx, hdr in enumerate(merged):
            if not hdr:
                continue
            best = max(
                (len(alias) for alias in aliases if _header_matches_alias(key, alias, hdr)),
                default=0,
            )
            if best:
                candidates.append((best, key, idx))

    candidates.sort(key=lambda item: (-item[0], item[1], item[2]))
    col_map: dict[str, int] = {}
    used_cols: set[int] = set()
    for _score, key, idx in candidates:
        if key in col_map or idx in used_cols:
            continue
        col_map[key] = idx
        used_cols.add(idx)

    # fac.xlsx fixed layout: fill any columns header detection missed
    if max_cols >= 2:
        for k, i in _FAC_XLSX_DEFAULT_COLUMNS.items():
            if i < max_cols and k not in col_map and i not in used_cols:
                col_map[k] = i
                used_cols.add(i)
    return col_map


_FAC_XLSX_DEFAULT_COLUMNS = {
    'full_name': 0,
    'initial': 1,
    'pan_no': 2,
    'biometric_no': 3,
    'employee_code': 4,
    'qualification_degree': 5,
    'qualification_university': 6,
    'qualification_attained_date': 7,
    'designation': 8,
    'designation_norms': 9,
    'date_designated_professor': 10,
    'date_of_joining': 11,
    'profile_department_code': 12,
    'department_as_per_qualification': 13,
    'ljiet_role': 14,
    'current_hod_name': 15,
    'specialization': 16,
    'research_paper_publication': 17,
    'phd_guidance': 18,
    'faculty_receiving_phd': 19,
    'mobile_no': 20,
    'email': 21,
}


def _row_dict_from_excel(row: tuple, col_map: dict[str, int]) -> dict[str, str]:
    out: dict[str, str] = {}
    for key, idx in col_map.items():
        if idx < len(row):
            out[key] = _cell_str(row[idx])
    return out


def _qualification_summary(row: dict[str, str]) -> str:
    parts = [
        row.get('qualification_degree', ''),
        row.get('qualification_university', ''),
        row.get('qualification_attained_date', ''),
    ]
    return ', '.join(p for p in parts if p)[:300]


def apply_profile_row_to_faculty(faculty: Faculty, row: dict[str, str]) -> list[str]:
    """Apply parsed Excel row to faculty; returns list of updated field names."""
    updated: list[str] = []

    def set_char(field: str, val: str, max_len: int | None = None):
        val = (val or '').strip()
        if max_len:
            val = val[:max_len]
        if val and getattr(faculty, field) != val:
            setattr(faculty, field, val)
            updated.append(field)

    if row.get('full_name'):
        set_char('full_name', row['full_name'], 200)
    if row.get('initial'):
        set_char('short_name', row['initial'].upper(), 30)
    set_char('pan_no', row.get('pan_no', ''), 20)
    set_char('biometric_no', row.get('biometric_no', ''), 30)
    set_char('employee_code', row.get('employee_code', ''), 40)
    set_char('qualification_degree', row.get('qualification_degree', ''), 120)
    set_char('qualification_university', row.get('qualification_university', ''), 200)
    set_char('qualification_attained_date', row.get('qualification_attained_date', ''), 80)
    qual_summary = _qualification_summary(row)
    if qual_summary:
        set_char('qualification', qual_summary, 300)
    set_char('designation', row.get('designation', ''), 200)
    set_char('designation_norms', row.get('designation_norms', ''), 200)
    set_char('profile_department_code', row.get('profile_department_code', ''), 50)
    set_char('department_as_per_qualification', row.get('department_as_per_qualification', ''), 100)
    set_char('ljiet_role', row.get('ljiet_role', ''), 80)
    set_char('current_hod_name', row.get('current_hod_name', ''), 30)
    set_char('specialization', row.get('specialization', ''), 200)
    research_text = (row.get('research_paper_publication') or '').strip()
    if research_text:
        set_char('research_paper_publication', research_text, 300)
        papers = [
            {
                'title': research_text[:300],
                'journal': '',
                'issn_isbn': '',
                'publication_link': '',
                'year': '',
                'h_index': '',
                'i_index': '',
            }
        ]
        if faculty.research_papers != papers:
            faculty.research_papers = papers
            updated.append('research_papers')
    set_char('phd_guidance', row.get('phd_guidance', ''), 50)
    set_char('faculty_receiving_phd', row.get('faculty_receiving_phd', ''), 50)
    set_char('email', row.get('email', ''), 254)
    set_char('mobile_no', row.get('mobile_no', ''), 20)

    doj = _parse_flexible_date(row.get('date_of_joining'))
    if doj and faculty.date_of_joining != doj:
        faculty.date_of_joining = doj
        updated.append('date_of_joining')
    dob = _parse_flexible_date(row.get('date_of_birth'))
    if dob and faculty.date_of_birth != dob:
        faculty.date_of_birth = dob
        updated.append('date_of_birth')
    dprof = _parse_flexible_date(row.get('date_designated_professor'))
    if dprof and faculty.date_designated_professor != dprof:
        faculty.date_designated_professor = dprof
        updated.append('date_designated_professor')

    return updated


def match_faculty_by_initial(qs: QuerySet[Faculty], initial: str) -> Faculty | None:
    key = re.sub(r'\s+', '', (initial or '')).upper()
    if not key:
        return None
    matches: list[Faculty] = []
    seen: set[int] = set()
    for fac in qs:
        root = portal_faculty_root(fac)
        if root.pk in seen:
            continue
        seen.add(root.pk)
        sn = _faculty_short_name(root).upper()
        if not sn and root.user_id and root.user:
            sn = _detect_short_name_from_username(root.user.username)
        if sn == key:
            matches.append(root)
    if len(matches) == 1:
        return matches[0]
    return None


class FacultyProfileImportResult:
    __slots__ = ('updated', 'skipped', 'not_found', 'errors')

    def __init__(self):
        self.updated: list[tuple[str, str]] = []
        self.skipped: list[str] = []
        self.not_found: list[str] = []
        self.errors: list[str] = []


def import_faculty_profiles_from_excel(
    uploaded_file,
    faculty_qs: QuerySet[Faculty],
) -> FacultyProfileImportResult:
    result = FacultyProfileImportResult()
    try:
        raw = uploaded_file.read()
        wb = load_workbook(BytesIO(raw), read_only=True, data_only=True)
    except Exception as exc:
        result.errors.append(f'Could not read Excel file: {exc}')
        return result

    ws = wb.active
    col_map = _build_column_map(ws)
    if 'initial' not in col_map:
        result.errors.append(
            'Missing “Initial” column. Use fac.xlsx layout (Initial = faculty short name in the system).'
        )
        return result

    data_start = 3
    for row_idx, row in enumerate(ws.iter_rows(min_row=data_start, values_only=True), start=data_start):
        if not row or not any(c is not None and str(c).strip() for c in row):
            continue
        parsed = _row_dict_from_excel(row, col_map)
        initial = parsed.get('initial', '')
        if not initial:
            result.skipped.append(f'Row {row_idx}: no Initial — skipped.')
            continue
        fac = match_faculty_by_initial(faculty_qs, initial)
        if not fac:
            label = parsed.get('full_name') or initial
            result.not_found.append(f'{initial} ({label})')
            continue
        updated_fields = apply_profile_row_to_faculty(fac, parsed)
        if updated_fields:
            fac.save(update_fields=sorted(set(updated_fields)))
            result.updated.append((initial.upper(), fac.full_name))
        else:
            result.skipped.append(f'{initial.upper()}: no changes.')
    wb.close()
    return result
