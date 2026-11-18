"""Leave Application Form PDF — exact layout from official Excel template."""
from __future__ import annotations

import os
import shutil
import tempfile
from datetime import datetime
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.leave_apply import LEAVE_TYPES, format_days_token, normalize_balances

# Official LJIET Leave Application Form (same layout as the sample xlsx/pdf).
TEMPLATE_PATH = Path(__file__).resolve().parent / 'templates_data' / 'leave_application_form.xlsx'

# Leave-type columns on the form (row 8 headers).
_TYPE_COL = {
    'CL': 6,  # F
    'SD': 7,  # G
    'Ex.L': 8,  # H
    'EL': 9,  # I
    'SL': 10,  # J
    'RH': 11,  # K
    'LWP': 12,  # L
    'VL': 13,  # M
    'DL': 14,  # N
}

_YELLOW = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
_RED = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
_CLEAR = PatternFill(fill_type=None)
_FONT_RED = 'FFFF0000'
_PRINT_AREA = 'A1:N34'


def _d_num(val):
    try:
        d = Decimal(str(val or 0))
        if d == d.to_integral_value():
            return int(d)
        return float(d)
    except Exception:
        return 0


def _as_datetime(d):
    if d is None:
        return None
    if isinstance(d, datetime):
        return d
    return datetime(d.year, d.month, d.day)


def _half_note(app) -> str:
    half = (app.half_label or '').strip()
    if not half:
        return ''
    d = app.from_date
    if not d:
        return half
    return f"{d.strftime('%d-%b-%y')} ({half} {format_days_token(app.days)})"


def _fit_font_size(text: str, *, base: float = 14.0, min_size: float = 9.0) -> float:
    """Shrink Times New Roman so long names/dept fit inside merged cells."""
    n = len((text or '').strip())
    if n <= 18:
        return base
    if n <= 24:
        return max(min_size, base - 2)
    if n <= 32:
        return max(min_size, base - 3)
    if n <= 42:
        return max(min_size, base - 4)
    return min_size


def _set_identity_cell(cell, text: str, *, base_size: float = 14.0):
    """Write name/dept/position so text is fully visible (wrap + shrink + center)."""
    text = (text or '').strip()
    cell.value = text
    size = _fit_font_size(text, base=base_size)
    cell.font = Font(name='Times New Roman', size=size, color=_FONT_RED, bold=True)
    cell.alignment = Alignment(
        horizontal='center',
        vertical='center',
        wrap_text=True,
        shrink_to_fit=True,
    )


def _ensure_merge(ws, range_str: str) -> None:
    """Merge a range if not already covered (safe for re-fills)."""
    target = range_str.upper()
    for existing in ws.merged_cells.ranges:
        if str(existing).upper() == target:
            return
    # Unmerge any overlapping merges first
    overlap = []
    from openpyxl.utils import range_boundaries

    min_col, min_row, max_col, max_row = range_boundaries(target)
    for existing in list(ws.merged_cells.ranges):
        if not (
            existing.max_row < min_row
            or existing.min_row > max_row
            or existing.max_col < min_col
            or existing.min_col > max_col
        ):
            overlap.append(str(existing))
    for r in overlap:
        try:
            ws.unmerge_cells(r)
        except Exception:
            pass
    ws.merge_cells(target)


def _apply_page_fit(ws) -> None:
    """Fit form to one A4 portrait page with tight margins so the footer is not clipped."""
    ws.print_area = _PRINT_AREA
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    try:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    except Exception:
        pass
    try:
        ws.page_setup.scale = None
    except Exception:
        pass
    # Tight margins = more printable area → less vertical squeeze / bottom cut-off.
    ws.page_margins.left = 0.2
    ws.page_margins.right = 0.2
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25
    ws.page_margins.header = 0.05
    ws.page_margins.footer = 0.05
    try:
        ws.print_options.horizontalCentered = True
        ws.print_options.verticalCentered = False
    except Exception:
        pass


def fill_leave_application_workbook(app):
    """Return openpyxl Workbook filled like the official leave form."""
    if not TEMPLATE_PATH.is_file():
        raise FileNotFoundError(f'Leave form template missing: {TEMPLATE_PATH}')

    wb = load_workbook(str(TEMPLATE_PATH))
    ws = wb.active

    before = normalize_balances(app.balances_before)
    after = normalize_balances(app.balances_after)
    leave_type = (app.leave_type or '').strip()
    name = (app.faculty.full_name or '').strip()
    dept = (app.department_label or getattr(app.department, 'name', '') or '').strip()
    position = (app.position_snapshot or '').strip()
    short = (getattr(app.faculty, 'short_name', None) or '').strip()

    # Header identity — wrap + shrink so names are not cut off
    _set_identity_cell(ws['B4'], name, base_size=15)
    _set_identity_cell(ws['G4'], dept, base_size=13)
    _set_identity_cell(ws['J4'], position, base_size=13)
    # Give the name/dept/position row enough height when text wraps
    ws.row_dimensions[4].height = max(float(ws.row_dimensions[4].height or 20), 30)

    # Days / dates
    ws['B6'] = _d_num(app.days)
    ws['B6'].font = Font(name='Times New Roman', size=13, color=_FONT_RED, bold=True)
    ws['B6'].alignment = Alignment(horizontal='center', vertical='center')
    ws['D6'] = _as_datetime(app.from_date)
    ws['G6'] = _as_datetime(app.to_date)
    for coord in ('D6', 'G6'):
        ws[coord].font = Font(name='Times New Roman', size=12, color=_FONT_RED, bold=True)
        ws[coord].alignment = Alignment(horizontal='center', vertical='center')
    ws['J6'] = _half_note(app)
    ws['J6'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws['J6'].font = Font(name='Times New Roman', size=11, color=_FONT_RED, bold=True)

    # Clear previous balance cells + fills for all leave types
    for t, col in _TYPE_COL.items():
        for row in (8, 9, 10):
            cell = ws.cell(row=row, column=col)
            if row in (9, 10):
                cell.value = None
            cell.fill = _CLEAR
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for t in LEAVE_TYPES:
        col = _TYPE_COL[t]
        c9 = ws.cell(row=9, column=col)
        c10 = ws.cell(row=10, column=col)
        c9.value = _d_num(before.get(t))
        c10.value = _d_num(after.get(t))
        c9.alignment = Alignment(horizontal='center', vertical='center')
        c10.alignment = Alignment(horizontal='center', vertical='center')
        c9.font = Font(name='Times New Roman', size=12, bold=True)
        c10.font = Font(name='Times New Roman', size=12, bold=True)

    # Applied leave type: entire column (type + before + after) in RED so it is fully visible
    if leave_type in _TYPE_COL:
        col = _TYPE_COL[leave_type]
        for row in (8, 9, 10):
            cell = ws.cell(row=row, column=col)
            cell.fill = _RED
            # white bold text on red for readability
            prev_size = cell.font.size or 11
            cell.font = Font(
                name='Times New Roman',
                size=prev_size,
                bold=True,
                color='FFFFFFFF',
            )
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Alternate load arrangement (Excel rows 19–25)
    # "Sign" belongs in the header row beside Staff (N18), not inside data rows.
    ws['N18'] = 'Sign'
    ws['N18'].font = Font(name='Times New Roman', size=11, bold=True)
    ws['N18'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for row in range(19, 26):
        for col in (1, 2, 4, 5, 7, 14):  # A date, B subject, D sem, E time, G staff, N sign
            cell = ws.cell(row=row, column=col)
            cell.value = None
            cell.font = Font(name='Times New Roman', size=11)

    load_cat = (app.load_category or '')
    load_lines = list(getattr(app, 'load_lines', None) or [])
    if load_cat == 'NO_LOAD' or not load_lines:
        ws['G21'] = 'NO LOAD'
        ws['G21'].font = Font(name='Times New Roman', bold=True, size=14)
        ws['G21'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        # Still put leave date under Date column for reference
        ws['A19'] = _as_datetime(app.from_date)
        ws['A19'].number_format = 'DD-MMM-YY'
        ws['A19'].font = Font(name='Times New Roman', size=11)
        ws['A19'].alignment = Alignment(horizontal='center', vertical='center')
    else:
        for i, line in enumerate(load_lines[:7]):
            row = 19 + i
            date_raw = (line.get('date') or '').strip()
            d_obj = None
            if date_raw:
                try:
                    d_obj = datetime.strptime(date_raw[:10], '%Y-%m-%d')
                except ValueError:
                    d_obj = None
            ws.cell(row=row, column=1).value = d_obj or date_raw or None
            if d_obj:
                ws.cell(row=row, column=1).number_format = 'DD-MMM-YY'
            ws.cell(row=row, column=2).value = (line.get('subject') or '').strip() or None
            ws.cell(row=row, column=4).value = (line.get('semester') or '').strip() or None
            ws.cell(row=row, column=5).value = (line.get('time') or '').strip() or None
            ws.cell(row=row, column=7).value = (line.get('staff') or '').strip() or None
            for col in (1, 2, 4, 5, 7):
                c = ws.cell(row=row, column=col)
                c.font = Font(name='Times New Roman', size=11)
                c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Category footer — slightly larger type so labels stay readable after Fit-to-Page
    ws['A33'] = leave_type or 'CL'
    ws['A33'].font = Font(name='Times New Roman', size=16, bold=True, color=_FONT_RED)
    ws['A33'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Row 33 marks the selected category cell:
    #   NO_LOAD → B33 under "( 0 )"
    #   LOAD    → D33 under "Load adjusted by Faculty" with -days (0.5 → -0.5, 1 → -1)
    for coord in ('B33', 'C33', 'D33', 'E33'):
        ws[coord].value = None
    days_token = format_days_token(app.days)
    cat_font = Font(name='Times New Roman', size=12, bold=True, color=_FONT_RED)
    cat_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    if (app.load_category or '') == 'NO_LOAD':
        ws['B33'] = 0
        ws['B33'].font = Font(name='Times New Roman', size=12, bold=True)
        ws['B33'].alignment = cat_align
    else:
        # Negative of leave days under Load adjusted by Faculty (before taking leave)
        ws['D33'] = f'-{days_token}'
        ws['D33'].font = cat_font
        ws['D33'].alignment = cat_align
    ws['A34'] = 'Date'
    ws['A34'].font = Font(name='Times New Roman', size=12, bold=True)
    ws['A34'].alignment = Alignment(horizontal='center', vertical='center')
    # Footer Date = Apply date (form submission date), not leave-from date
    footer_date = getattr(app, 'apply_date', None) or app.from_date
    ws['B34'] = _as_datetime(footer_date)
    ws['B34'].font = Font(name='Times New Roman', size=12, bold=True)
    ws['B34'].alignment = Alignment(horizontal='center', vertical='center')

    # Signature cells need merged width or the text is clipped in PDF export
    _ensure_merge(ws, 'D34:H34')
    _ensure_merge(ws, 'I34:N34')
    sig_text = f'{short} (Signature of Applicant)' if short else 'Signature of Applicant'
    ws['D34'] = sig_text
    ws['D34'].font = Font(name='Times New Roman', size=11, bold=True)
    ws['D34'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws['I34'] = 'HOD Sign with Date'
    ws['I34'].font = Font(name='Times New Roman', size=11, bold=True)
    ws['I34'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[33].height = max(float(ws.row_dimensions[33].height or 0), 32)
    ws.row_dimensions[34].height = max(float(ws.row_dimensions[34].height or 0), 36)

    # Department-use matrix labels — wrap so Fit-to-Page does not cut words
    for row in range(26, 33):
        for col in range(1, 15):
            cell = ws.cell(row=row, column=col)
            if cell.value is None:
                continue
            prev = cell.font
            size = max(float(prev.size or 9), 10.0)
            kwargs = {
                'name': prev.name or 'Times New Roman',
                'size': size,
                'bold': bool(prev.bold),
                'italic': bool(prev.italic),
            }
            if prev.color is not None and getattr(prev.color, 'rgb', None):
                kwargs['color'] = prev.color.rgb
            cell.font = Font(**kwargs)
            cell.alignment = Alignment(
                horizontal=cell.alignment.horizontal or 'center',
                vertical='center',
                wrap_text=True,
                shrink_to_fit=True,
            )

    for coord in ('D6', 'G6', 'B19', 'B34'):
        ws[coord].number_format = 'DD-MMM-YY'

    # Ensure leave-type columns are wide enough that values are not clipped
    for col in _TYPE_COL.values():
        letter = get_column_letter(col)
        cur = ws.column_dimensions[letter].width or 9
        ws.column_dimensions[letter].width = max(float(cur), 10.5)

    _apply_page_fit(ws)
    return wb


def workbook_to_xlsx_bytes(wb) -> bytes:
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _excel_com_to_pdf(xlsx_path: str, pdf_path: str) -> bool:
    try:
        import win32com.client  # type: ignore
    except ImportError:
        return False
    excel = None
    try:
        excel = win32com.client.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(os.path.abspath(xlsx_path))
        try:
            ws = wb.Worksheets(1)
            ws.PageSetup.PrintArea = _PRINT_AREA
            ws.PageSetup.Orientation = 1  # xlPortrait
            ws.PageSetup.PaperSize = 9  # xlPaperA4
            ws.PageSetup.Zoom = False
            ws.PageSetup.FitToPagesWide = 1
            ws.PageSetup.FitToPagesTall = 1
            ws.PageSetup.LeftMargin = excel.InchesToPoints(0.2)
            ws.PageSetup.RightMargin = excel.InchesToPoints(0.2)
            ws.PageSetup.TopMargin = excel.InchesToPoints(0.25)
            ws.PageSetup.BottomMargin = excel.InchesToPoints(0.25)
            ws.PageSetup.HeaderMargin = excel.InchesToPoints(0.05)
            ws.PageSetup.FooterMargin = excel.InchesToPoints(0.05)
            ws.PageSetup.CenterHorizontally = True
            ws.PageSetup.CenterVertically = False
            # 0=xlTypePDF, 0=xlQualityStandard
            wb.ExportAsFixedFormat(
                0,
                os.path.abspath(pdf_path),
                0,  # quality
                True,  # IncludeDocProperties
                False,  # IgnorePrintAreas -> use our PrintArea / FitToPage
            )
        finally:
            wb.Close(False)
        return os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0
    except Exception:
        return False
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


def _soffice_to_pdf(xlsx_path: str, out_dir: str) -> str | None:
    """LibreOffice headless convert; returns pdf path or None."""
    import subprocess

    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice:
        for p in ('/usr/bin/soffice', '/usr/bin/libreoffice'):
            if os.path.isfile(p):
                soffice = p
                break
    if not soffice:
        return None
    try:
        subprocess.run(
            [
                soffice,
                '--headless',
                '--nologo',
                '--nofirststartwizard',
                '--convert-to',
                'pdf:calc_pdf_Export',
                '--outdir',
                out_dir,
                xlsx_path,
            ],
            check=True,
            timeout=120,
            capture_output=True,
        )
    except Exception:
        return None
    base = Path(xlsx_path).with_suffix('.pdf').name
    pdf = os.path.join(out_dir, base)
    if os.path.isfile(pdf) and os.path.getsize(pdf) > 0:
        return pdf
    return None


def leave_application_pdf_bytes(app) -> bytes | None:
    """
    Build the official leave form PDF (same layout as the Excel/PDF sample).

    Uses Excel template fill, then:
      1) Microsoft Excel COM export (Windows), or
      2) LibreOffice headless, or
      3) None (caller should show error)
    """
    try:
        wb = fill_leave_application_workbook(app)
    except Exception:
        return None

    tmp = tempfile.mkdtemp(prefix='leave_form_')
    try:
        xlsx_path = os.path.join(tmp, 'leave_form.xlsx')
        pdf_path = os.path.join(tmp, 'leave_form.pdf')
        wb.save(xlsx_path)

        if _excel_com_to_pdf(xlsx_path, pdf_path):
            with open(pdf_path, 'rb') as f:
                return f.read()

        soffice_pdf = _soffice_to_pdf(xlsx_path, tmp)
        if soffice_pdf:
            with open(soffice_pdf, 'rb') as f:
                return f.read()

        return None
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def leave_application_xlsx_bytes(app) -> bytes | None:
    """Exact Excel form (same as PDF source)."""
    try:
        wb = fill_leave_application_workbook(app)
        return workbook_to_xlsx_bytes(wb)
    except Exception:
        return None
