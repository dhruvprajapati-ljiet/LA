"""
Bulk upload: Student Name + Application No + Enrollment No + ABC ID
→ Student.enrollment_no + SIF page 1 (PERSONAL INFO1 L) cells R17C3 / R23C3.
"""
from __future__ import annotations

from io import BytesIO
from typing import Any

from openpyxl import Workbook, load_workbook

from core.sif_d2d_excel_import import normalize_enrollment, normalize_header

SIF_PAGE1_SECTION_KEY = '1_personal_info1_l'
SIF_ENROLLMENT_FIELD_KEY = 'R17C3'
SIF_ABC_ID_FIELD_KEY = 'R23C3'
SIF_FULL_NAME_FIELD_KEY = 'R16C3'

TEMPLATE_HEADERS = (
    'Student Name',
    'Application No',
    'Enrollment No',
    'ABC ID',
)

# Normalized header → column role
_HEADER_ALIASES: dict[str, str] = {
    'student name': 'name',
    'name': 'name',
    'name of student': 'name',
    'students name': 'name',
    'student s name': 'name',
    'full name': 'name',
    'application no': 'application',
    'application number': 'application',
    'application no ': 'application',
    'acpc application number': 'application',
    'acpc application no': 'application',
    'merit number': 'application',
    'merit no': 'application',
    'merit': 'application',
    'app no': 'application',
    'enrollment no': 'enrollment',
    'enrollment number': 'enrollment',
    'enrollment': 'enrollment',
    'lju enrollment no': 'enrollment',
    'l j u enrollment no': 'enrollment',
    'enrolment no': 'enrollment',
    'enrolment number': 'enrollment',
    'abc id': 'abc_id',
    'abcid': 'abc_id',
    'student s abc id': 'abc_id',
    'students abc id': 'abc_id',
    'abc': 'abc_id',
}


def build_template_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Enrollment ABC'
    ws.append(list(TEMPLATE_HEADERS))
    ws.append(['Example Student Name', '261190905261', '21001234567', '123456789012'])
    for col, width in enumerate((28, 18, 18, 18), start=1):
        ws.column_dimensions[chr(64 + col)].width = width
    return wb


def template_bytes() -> bytes:
    wb = build_template_workbook()
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _cell_text(val: Any) -> str:
    if val is None:
        return ''
    if isinstance(val, bool):
        return ''
    if isinstance(val, float):
        if val != val:
            return ''
        if abs(val) < 1e15 and val == int(val):
            return str(int(val))
    return str(val).strip()


def _map_headers(header_cells: list[Any]) -> dict[str, int]:
    """Return role → 0-based column index."""
    colmap: dict[str, int] = {}
    for i, h in enumerate(header_cells):
        n = normalize_header(h)
        if not n:
            continue
        role = _HEADER_ALIASES.get(n)
        if role is None:
            # Fuzzy: contains keywords
            if 'application' in n or n in ('merit', 'merit no', 'merit number'):
                role = 'application'
            elif 'enrollment' in n or 'enrolment' in n:
                role = 'enrollment'
            elif 'abc' in n:
                role = 'abc_id'
            elif n == 'name' or n.endswith(' name') or n.startswith('name '):
                role = 'name'
        if role and role not in colmap:
            colmap[role] = i
    return colmap


def find_header_row(ws, max_scan: int = 15) -> int | None:
    for r in range(1, max_scan + 1):
        vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column, 20) + 1)]
        colmap = _map_headers(vals)
        if 'application' in colmap and 'enrollment' in colmap:
            return r
        if 'enrollment' in colmap and 'abc_id' in colmap:
            return r
        if 'name' in colmap and 'enrollment' in colmap and ('application' in colmap or 'abc_id' in colmap):
            return r
    return None


def parse_enrollment_abc_sheet(ws) -> tuple[list[dict], list[str]]:
    """
    Parse worksheet into row dicts:
      name, application, enrollment, abc_id (all normalized strings where applicable)
    Returns (rows, warnings).
    """
    warnings: list[str] = []
    header_row = find_header_row(ws)
    if not header_row:
        warnings.append(
            'Could not find header row. Expected columns: Student Name, Application No, Enrollment No, ABC ID.'
        )
        return [], warnings

    header_vals = [ws.cell(header_row, c).value for c in range(1, min(ws.max_column, 20) + 1)]
    colmap = _map_headers(header_vals)
    if 'enrollment' not in colmap and 'abc_id' not in colmap:
        warnings.append('Need at least Enrollment No or ABC ID column.')
        return [], warnings
    if 'application' not in colmap and 'name' not in colmap and 'enrollment' not in colmap:
        warnings.append('Need Application No, Student Name, or existing Enrollment to match students.')
        return [], warnings

    rows_out: list[dict] = []
    for r in range(header_row + 1, ws.max_row + 1):
        def _get(role: str) -> Any:
            idx = colmap.get(role)
            if idx is None:
                return None
            return ws.cell(r, idx + 1).value

        name = _cell_text(_get('name'))
        application = normalize_enrollment(_get('application'))
        enrollment = normalize_enrollment(_get('enrollment'))
        abc_id = normalize_enrollment(_get('abc_id')) or _cell_text(_get('abc_id'))
        if not name and not application and not enrollment and not abc_id:
            continue
        if name.lower().startswith('example'):
            continue
        rows_out.append(
            {
                'name': name,
                'application': application,
                'enrollment': enrollment,
                'abc_id': abc_id,
                'excel_row': r,
            }
        )
    return rows_out, warnings


def parse_enrollment_abc_workbook(file_bytes: bytes, sheet_name: str = '') -> tuple[list[dict], list[str]]:
    wb = load_workbook(BytesIO(file_bytes), data_only=True)
    try:
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb[wb.sheetnames[0]]
        return parse_enrollment_abc_sheet(ws)
    finally:
        wb.close()


def build_student_lookup(students) -> dict[str, dict]:
    """
    Build lookup maps for matching.
    Returns {
      'by_merit': {norm_merit: student},
      'by_enrollment': {norm_en: student},
      'by_name': {name_cf: [student, ...]},
    }
    """
    by_merit: dict = {}
    by_enrollment: dict = {}
    by_name: dict = {}
    for stu in students:
        m = normalize_enrollment(getattr(stu, 'merit_number', None) or '')
        if m and m not in by_merit:
            by_merit[m] = stu
        e = normalize_enrollment(getattr(stu, 'enrollment_no', None) or '')
        if e and e not in by_enrollment:
            by_enrollment[e] = stu
        n = (stu.name or '').strip().casefold()
        if n:
            by_name.setdefault(n, []).append(stu)
    return {'by_merit': by_merit, 'by_enrollment': by_enrollment, 'by_name': by_name}


def match_student(row: dict, lookup: dict):
    """
    Prefer Application No (merit), then existing Enrollment, then unique Name.
    Returns (student | None, match_how, warning).
    """
    app = row.get('application') or ''
    en = row.get('enrollment') or ''
    name = (row.get('name') or '').strip()

    if app and app in lookup['by_merit']:
        return lookup['by_merit'][app], 'application', ''
    if en and en in lookup['by_enrollment']:
        return lookup['by_enrollment'][en], 'enrollment', ''
    if name:
        cands = lookup['by_name'].get(name.casefold()) or []
        if len(cands) == 1:
            return cands[0], 'name', ''
        if len(cands) > 1:
            return None, '', f'Multiple students named "{name}" — use Application No'
    if app:
        return None, '', f'No student with Application No {app}'
    if en:
        return None, '', f'No student with Enrollment {en} (and no Application No match)'
    if name:
        return None, '', f'No student named "{name}"'
    return None, '', 'Empty row — need Application No, Name, or Enrollment'


def page1_payload_updates(row: dict) -> dict[str, str]:
    """Cells to merge into SIF page 1 payload."""
    out: dict[str, str] = {}
    en = (row.get('enrollment') or '').strip()
    abc = (row.get('abc_id') or '').strip()
    name = (row.get('name') or '').strip()
    if en:
        out[SIF_ENROLLMENT_FIELD_KEY] = en
    if abc:
        out[SIF_ABC_ID_FIELD_KEY] = abc
    if name:
        out[SIF_FULL_NAME_FIELD_KEY] = name
    return out
