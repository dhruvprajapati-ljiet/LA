"""
Admission ERP Excel export.

Uses ``core/ERP FORMAT WITH R-SIF & E-SIF COLUMN  NAME.xlsx`` as the column
template:

- Row 4 black headers = ERP output columns
- Row 1 R-SIF / E-SIF = data source (pages 1–4 vs Extra information / page 6)
- Row 2 yellow = serial number(s) as in Download Excel / Extra information Excel
- Row 3 yellow = source field label (documentation only)
- No mapping → blank cell
- ``14+15+16+17`` → concatenate those R-SIF/E-SIF columns
- ``Call from column M of this sheet`` → copy another ERP column (e.g. address)
"""
from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass
from functools import lru_cache
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core import sif_template
from core.admission_analytics import ADMISSION_BRANCH_FIELD_KEY, ADMISSION_BRANCH_SECTION_KEY
from core.admission_extra_info_excel_export import _resolve_personal_reference_columns
from core.admission_extra_page6 import ADMISSION_EXTRA_PAGE6_FIELDS, ADMISSION_EXTRA_PAGE6_KEY
from core.admission_sif_excel_export import (
    AdmissionExportColumn,
    build_admission_personal_four_page_columns,
)

ERP_FORMAT_FILENAME = 'ERP FORMAT WITH R-SIF & E-SIF COLUMN  NAME.xlsx'
APPLICATION_NUMBER_HEADER = 'Application Number'


def _erp_format_path() -> Path:
    return Path(__file__).resolve().parent / ERP_FORMAT_FILENAME


@dataclass(frozen=True)
class ErpColumnSpec:
    col_index: int  # 1-based
    header: str
    source: str  # '', 'R-SIF', 'E-SIF'
    serial_raw: str
    source_label: str
    call_from_col: int | None  # 1-based ERP column to copy, if any
    serial_parts: tuple[int, ...]  # empty if call-from or blank
    is_application_number: bool = False


def _col_letters_to_index(letters: str) -> int | None:
    letters = (letters or '').strip().upper()
    if not letters or not re.fullmatch(r'[A-Z]+', letters):
        return None
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n


def _parse_call_from(text: str) -> int | None:
    """Parse 'Call from column M of this sheet' → 13."""
    m = re.search(r'call\s+from\s+column\s+([A-Za-z]+)', (text or ''), re.I)
    if not m:
        return None
    return _col_letters_to_index(m.group(1))


def _parse_serial_parts(raw) -> tuple[int, ...]:
    if raw is None or raw == '':
        return ()
    if isinstance(raw, (int, float)):
        return (int(raw),)
    text = str(raw).strip()
    if not text or not re.search(r'\d', text):
        return ()
    # e.g. 14+15+16+17 or "14 + 15"
    parts = re.findall(r'\d+', text)
    return tuple(int(p) for p in parts)


def _cell_str(ws, row: int, col: int) -> str:
    v = ws.cell(row=row, column=col).value
    if v is None:
        return ''
    return str(v).strip()


@lru_cache(maxsize=1)
def _load_erp_column_specs(_stamp: str) -> tuple[ErpColumnSpec, ...]:
    path = _erp_format_path()
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.active
    max_col = ws.max_column or 1
    specs: list[ErpColumnSpec] = []
    for col in range(1, max_col + 1):
        header = _cell_str(ws, 4, col)
        if not header:
            continue
        source = _cell_str(ws, 1, col).upper().replace(' ', '')
        if source not in ('R-SIF', 'E-SIF'):
            source = ''
        serial_raw = ws.cell(row=2, column=col).value
        source_label = _cell_str(ws, 3, col)
        call_from = _parse_call_from(source_label)
        serial_parts = () if call_from else _parse_serial_parts(serial_raw)
        # Yellow serial present but source omitted → treat as R-SIF (pages 1–4).
        if not source and serial_parts and not call_from:
            source = 'R-SIF'
        specs.append(
            ErpColumnSpec(
                col_index=col,
                header=header,
                source=source,
                serial_raw='' if serial_raw is None else str(serial_raw).strip(),
                source_label=source_label,
                call_from_col=call_from,
                serial_parts=serial_parts,
            )
        )
    wb.close()
    return tuple(specs)


def load_erp_column_specs() -> list[ErpColumnSpec]:
    path = _erp_format_path()
    stamp = f'{path.stat().st_mtime_ns}:{path.stat().st_size}' if path.exists() else 'missing'
    return list(_load_erp_column_specs(stamp))


def _specs_with_application_number_first(specs: list[ErpColumnSpec]) -> list[ErpColumnSpec]:
    """
    Insert Application Number as column A and shift template columns right by 1.
    Call-from references are adjusted to the new column indexes.
    """
    app_col = ErpColumnSpec(
        col_index=1,
        header=APPLICATION_NUMBER_HEADER,
        source='',
        serial_raw='',
        source_label='ACPC Application Number / merit_number',
        call_from_col=None,
        serial_parts=(),
        is_application_number=True,
    )
    shifted: list[ErpColumnSpec] = []
    for s in specs:
        shifted.append(
            ErpColumnSpec(
                col_index=s.col_index + 1,
                header=s.header,
                source=s.source,
                serial_raw=s.serial_raw,
                source_label=s.source_label,
                call_from_col=(s.call_from_col + 1) if s.call_from_col else None,
                serial_parts=s.serial_parts,
                is_application_number=False,
            )
        )
    return [app_col, *shifted]


def _rsif_value(payloads: dict, cols: list[AdmissionExportColumn], serial: int) -> str:
    if serial < 1 or serial > len(cols):
        return ''
    col = cols[serial - 1]
    sec = payloads.get(col.section_key)
    if not isinstance(sec, dict):
        return ''
    raw = sec.get(col.field_key, '')
    return sif_template.format_sif_payload_value_for_display(raw)


def _esif_value(
    payloads: dict,
    serial: int,
    *,
    col_aadhar: AdmissionExportColumn | None,
    col_abc: AdmissionExportColumn | None,
    col_father_email: AdmissionExportColumn | None,
) -> str:
    """
    Extra-information Excel numbering:
    1=Aadhar, 2=ABC, 3=Father e-mail, 4+=Page 6 fields in order.
    """
    if serial == 1:
        if col_aadhar is None:
            return ''
        sec = payloads.get(col_aadhar.section_key)
        if not isinstance(sec, dict):
            return ''
        return sif_template.format_sif_payload_value_for_display(sec.get(col_aadhar.field_key, ''))
    if serial == 2:
        if col_abc is None:
            return ''
        sec = payloads.get(col_abc.section_key)
        if not isinstance(sec, dict):
            return ''
        return sif_template.format_sif_payload_value_for_display(sec.get(col_abc.field_key, ''))
    if serial == 3:
        if col_father_email is None:
            return ''
        sec = payloads.get(col_father_email.section_key)
        if not isinstance(sec, dict):
            return ''
        return sif_template.format_sif_payload_value_for_display(
            sec.get(col_father_email.field_key, '')
        )
    p6_index = serial - 4  # 0-based into page-6 fields
    if p6_index < 0 or p6_index >= len(ADMISSION_EXTRA_PAGE6_FIELDS):
        return ''
    p6 = payloads.get(ADMISSION_EXTRA_PAGE6_KEY)
    if not isinstance(p6, dict):
        p6 = {}
    key = ADMISSION_EXTRA_PAGE6_FIELDS[p6_index]['key']
    return str(p6.get(key) or '').strip()


def _join_parts(parts: list[str]) -> str:
    cleaned = [p.strip() for p in parts if (p or '').strip()]
    return ', '.join(cleaned)


_MONTH_MAP = {
    'jan': 1,
    'january': 1,
    'feb': 2,
    'february': 2,
    'mar': 3,
    'march': 3,
    'apr': 4,
    'april': 4,
    'may': 5,
    'jun': 6,
    'june': 6,
    'jul': 7,
    'july': 7,
    'aug': 8,
    'august': 8,
    'sep': 9,
    'sept': 9,
    'september': 9,
    'oct': 10,
    'october': 10,
    'nov': 11,
    'november': 11,
    'dec': 12,
    'december': 12,
}


def _format_birthdate_ddmmyyyy(raw: str) -> str:
    """Convert SIF DOB (e.g. 09-Sept-1998) to ERP ddmmyyyy."""
    v = (raw or '').strip()
    if not v:
        return ''
    digits = re.sub(r'\D', '', v)
    if len(digits) == 8:
        return digits
    m = re.match(r'^(\d{1,2})[-/\s]+([A-Za-z]{3,9})[-/\s]+(\d{4})$', v)
    if m:
        d = int(m.group(1))
        mon = _MONTH_MAP.get(m.group(2).lower())
        y = int(m.group(3))
        if mon:
            return f'{d:02d}{mon:02d}{y:04d}'
    m2 = re.match(r'^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$', v)
    if m2:
        d, mo, y = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
        return f'{d:02d}{mo:02d}{y:04d}'
    return v


def _lookup_source_value(
    spec: ErpColumnSpec,
    payloads: dict,
    rsif_cols: list[AdmissionExportColumn],
    *,
    col_aadhar,
    col_abc,
    col_father_email,
) -> str:
    if not spec.serial_parts:
        return ''
    parts: list[str] = []
    for serial in spec.serial_parts:
        if spec.source == 'E-SIF':
            parts.append(
                _esif_value(
                    payloads,
                    serial,
                    col_aadhar=col_aadhar,
                    col_abc=col_abc,
                    col_father_email=col_father_email,
                )
            )
        else:
            parts.append(_rsif_value(payloads, rsif_cols, serial))
    if len(parts) == 1:
        return parts[0]
    return _join_parts(parts)


def _apply_erp_header_style(ws, specs: list[ErpColumnSpec]) -> None:
    """Write only the black ERP header row (no R-SIF/E-SIF mapping instruction rows)."""
    thin = Border(
        left=Side(style='thin', color='FF64748B'),
        right=Side(style='thin', color='FF64748B'),
        top=Side(style='thin', color='FF64748B'),
        bottom=Side(style='thin', color='FF64748B'),
    )
    fill_black = PatternFill('solid', fgColor='FF000000')
    font_header_white = Font(bold=True, size=10, color='FFFFFFFF')
    font_header_red = Font(bold=True, size=10, color='FFFF0000')
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Required-looking headers (red in the format template)
    red_headers = {
        APPLICATION_NUMBER_HEADER,
        'Board',
        'Medium',
        'Standard',
        'Division',
        'FirstName',
        'LastName',
        'Gender',
        'BirthDate (ddmmyyyy)',
        'ContactNo',
        'FatherFirsntName',
        'FatherLastName',
        'FatherContactNo',
        'MotherFirsntName',
        'MotherLastName',
        'MotherContactNo',
    }

    max_col = max(s.col_index for s in specs)
    for col in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col)
        cell.border = thin
        cell.alignment = center

    for spec in specs:
        cell = ws.cell(row=1, column=spec.col_index, value=spec.header)
        cell.fill = fill_black
        cell.font = font_header_red if spec.header in red_headers else font_header_white
        cell.border = thin
        cell.alignment = center

    ws.row_dimensions[1].height = 28

    for spec in specs:
        width = 14
        if spec.is_application_number:
            width = 18
        if 'Address' in spec.header or 'Name' in spec.header:
            width = 22
        if 'Birth' in spec.header or 'Date' in spec.header:
            width = 16
        ws.column_dimensions[get_column_letter(spec.col_index)].width = width


def admission_erp_excel_bytes(drafts: Iterable[object]) -> bytes:
    if not _erp_format_path().exists():
        raise FileNotFoundError(f'ERP format file missing: {ERP_FORMAT_FILENAME}')

    specs = _specs_with_application_number_first(load_erp_column_specs())
    rsif_cols = build_admission_personal_four_page_columns()
    col_aadhar, col_abc, col_father_email = _resolve_personal_reference_columns(rsif_cols)

    wb = Workbook()
    ws = wb.active
    ws.title = 'ERP Export'
    _apply_erp_header_style(ws, specs)

    thin = Border(
        left=Side(style='thin', color='FF64748B'),
        right=Side(style='thin', color='FF64748B'),
        top=Side(style='thin', color='FF64748B'),
        bottom=Side(style='thin', color='FF64748B'),
    )
    fill_a = PatternFill('solid', fgColor='FFF8FAFC')
    fill_b = PatternFill('solid', fgColor='FFEFF6FF')
    font_data = Font(size=10, color='FF0F172A')
    al = Alignment(horizontal='left', vertical='center', wrap_text=True)

    ordered = sorted(specs, key=lambda s: s.col_index)

    for row_i, draft in enumerate(drafts, start=2):
        raw_pl = getattr(draft, 'payloads', None)
        payloads = raw_pl if isinstance(raw_pl, dict) else {}
        computed: dict[int, str] = {}
        app_no = str(getattr(draft, 'merit_number', None) or '').strip()

        # First pass: mapped values (not call-from)
        for spec in ordered:
            if spec.is_application_number:
                computed[spec.col_index] = app_no
                continue
            if spec.call_from_col:
                continue
            if not spec.serial_parts:
                computed[spec.col_index] = ''
                continue
            val = _lookup_source_value(
                spec,
                payloads,
                rsif_cols,
                col_aadhar=col_aadhar,
                col_abc=col_abc,
                col_father_email=col_father_email,
            )
            if 'birthdate' in spec.header.lower():
                val = _format_birthdate_ddmmyyyy(val)
            computed[spec.col_index] = val

        # Inject Engineering Branch into the Medium column
        medium_spec = next((s for s in ordered if s.header.strip().lower() == 'medium'), None)
        if medium_spec:
            sec = payloads.get(ADMISSION_BRANCH_SECTION_KEY)
            branch = str(sec.get(ADMISSION_BRANCH_FIELD_KEY) or '').strip() if isinstance(sec, dict) else ''
            computed[medium_spec.col_index] = branch

        # Second pass: call-from columns (AddressLine1 → father/mother address copies)
        for spec in ordered:
            if not spec.call_from_col:
                continue
            computed[spec.col_index] = computed.get(spec.call_from_col, '')

        stripe = fill_a if row_i % 2 else fill_b
        for spec in ordered:
            cell = ws.cell(row=row_i, column=spec.col_index, value=computed.get(spec.col_index, ''))
            cell.border = thin
            cell.fill = stripe
            cell.font = font_data
            cell.alignment = al

    max_col_letter = get_column_letter(max(s.col_index for s in specs))
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{max_col_letter}1'

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
