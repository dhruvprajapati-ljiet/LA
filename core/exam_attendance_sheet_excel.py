"""Build exam attendance sheets matching the official LJ block template layout."""
from __future__ import annotations

import re
from copy import copy
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.properties import PageSetupProperties

DEFAULT_TEMPLATE_PATH = Path(__file__).resolve().parent / 'exam_attendance_default_template.xlsx'

# Official template layout (same as PYTHON-1_T1 CE-IT1_Attendance Sheet sample).
STUDENT_START_ROW = 13
DEFAULT_STUDENT_SLOTS = 13  # rows 13..25


def _copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst.font = copy(src.font)
        dst.border = copy(src.border)
        dst.fill = copy(src.fill)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)
        dst.alignment = copy(src.alignment)


def _safe_sheet_title(block_no: int) -> str:
    return f'BLOCK_{block_no}'[:31]


def _pick_prototype_sheet(wb):
    for ws in wb.worksheets:
        if ws.title.strip().upper() in {'BLOCK_1', 'BLOCK1', 'BLOCK 1'}:
            return ws
    return wb.worksheets[0]


def _load_base_workbook(template_file=None):
    if template_file:
        try:
            return load_workbook(template_file)
        except Exception:
            pass
    if DEFAULT_TEMPLATE_PATH.exists():
        return load_workbook(DEFAULT_TEMPLATE_PATH)
    raise FileNotFoundError('Default attendance template is missing.')


def _set_cell_value(ws, row: int, col: int, value) -> None:
    """Set value only on writable cells (skip non-top-left merged cells)."""
    cell = ws.cell(row, col)
    if isinstance(cell, MergedCell):
        return
    cell.value = value


def _find_footer_row(ws) -> int:
    for r in range(STUDENT_START_ROW, ws.max_row + 5):
        val = ws.cell(r, 1).value
        if isinstance(val, str) and 'Supplementary Used' in val:
            return r
    return STUDENT_START_ROW + DEFAULT_STUDENT_SLOTS


def _find_label_master_cell(
    ws,
    fragment: str,
    min_row: int,
    max_row: int,
    min_col: int = 1,
    max_col: int = 20,
):
    needle = fragment.lower()
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell):
                continue
            val = cell.value
            if isinstance(val, str) and needle in val.lower():
                return cell
    return None


def _capture_sheet_layout(ws) -> dict:
    """Read merge/column structure from the uploaded template."""
    footer_row = _find_footer_row(ws)

    # Prefer the real table width from header / print area, ignore stray merges (e.g. T13:T14).
    max_col = 13
    for c in range(1, 21):
        if ws.cell(11, c).value not in (None, ''):
            max_col = max(max_col, c)
        for merged_range in ws.merged_cells.ranges:
            if merged_range.min_row <= 12 and merged_range.max_row >= 11:
                if merged_range.min_col <= c <= merged_range.max_col:
                    max_col = max(max_col, merged_range.max_col)
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_row == 1 and merged_range.min_col == 1:
            max_col = max(max_col, merged_range.max_col)
            break
    if ws.print_area:
        try:
            # Example: 'BLOCK_14'!$A$1:$N$35
            area = str(ws.print_area).split('!')[-1].replace('$', '')
            end = area.split(':')[-1]
            letters = ''.join(ch for ch in end if ch.isalpha())
            if letters:
                from openpyxl.utils import column_index_from_string

                max_col = max(max_col, column_index_from_string(letters))
        except Exception:
            pass

    footer_merge_specs: list[list[tuple[int, int]]] = []
    for offset in range(3):
        row = footer_row + offset
        specs = [
            (m.min_col, m.max_col)
            for m in ws.merged_cells.ranges
            if m.min_row == row and m.max_row == row and m.max_col <= max_col
        ]
        footer_merge_specs.append(sorted(specs, key=lambda x: x[0]))

    student_supp_specs = [
        (m.min_col, m.max_col)
        for m in ws.merged_cells.ranges
        if m.min_row == STUDENT_START_ROW
        and m.max_row == STUDENT_START_ROW
        and m.min_col >= 8
        and m.max_col <= max_col
    ]
    student_supp_specs.sort(key=lambda x: x[0])
    if not student_supp_specs:
        student_supp_specs = [(8, 9), (10, 11)]

    return {
        'max_col': max_col,
        'footer_row': footer_row,
        'footer_merge_specs': footer_merge_specs,
        'student_supp_specs': student_supp_specs,
    }


def _unmerge_ranges_from_row(ws, start_row: int) -> None:
    """Remove merged ranges that start at or below start_row."""
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row >= start_row:
            ws.unmerge_cells(str(merged_range))


def _master_cell(ws, row: int, col: int):
    """Return writable top-left cell when target is inside a merge."""
    cell = ws.cell(row, col)
    if not isinstance(cell, MergedCell):
        return cell
    for merged_range in ws.merged_cells.ranges:
        if (
            merged_range.min_row <= row <= merged_range.max_row
            and merged_range.min_col <= col <= merged_range.max_col
        ):
            return ws.cell(merged_range.min_row, merged_range.min_col)
    return cell


def _unmerge_row_range(ws, row: int, start_col: int = 1, end_col: int = 20) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        if (
            merged_range.min_row == row
            and merged_range.max_row == row
            and merged_range.min_col >= start_col
            and merged_range.max_col <= end_col
        ):
            ws.unmerge_cells(str(merged_range))


def _apply_student_row_merges(ws, row: int, specs: list[tuple[int, int]]) -> None:
    _unmerge_row_range(ws, row, 8, 20)
    for start_col, end_col in specs:
        ws.merge_cells(
            start_row=row,
            start_column=start_col,
            end_row=row,
            end_column=end_col,
        )


def _apply_footer_merges(ws, footer_row: int, specs_list: list[list[tuple[int, int]]]) -> None:
    for offset, specs in enumerate(specs_list):
        row = footer_row + offset
        _unmerge_row_range(ws, row, 1, 20)
        for start_col, end_col in specs:
            ws.merge_cells(
                start_row=row,
                start_column=start_col,
                end_row=row,
                end_column=end_col,
            )


def _write_footer_labels(ws, footer_row: int, labels: list[str]) -> None:
    default_labels = (
        'Total Count of  Supplementary Used',
        'Name Initial & Sign of Jr. Supervisor',
        'Name Initial & Sign of Sr. Supervisor',
    )
    for offset in range(3):
        label = (labels[offset] if offset < len(labels) else '') or default_labels[offset]
        _set_cell_value(ws, footer_row + offset, 1, label)


def _snapshot_footer_writable_styles(ws, footer_row: int, max_col: int) -> list[dict]:
    """Capture styles only from writable cells (skip MergedCell stubs)."""
    snapshot = []
    for offset in range(3):
        src_row = footer_row + offset
        cells = {}
        for c in range(1, max_col + 1):
            src = ws.cell(src_row, c)
            if isinstance(src, MergedCell):
                continue
            cells[c] = {
                'font': copy(src.font),
                'border': copy(src.border),
                'fill': copy(src.fill),
                'number_format': src.number_format,
                'protection': copy(src.protection),
                'alignment': copy(src.alignment),
                'value': src.value,
            }
        snapshot.append(
            {
                'height': ws.row_dimensions[src_row].height or 30,
                'cells': cells,
            }
        )
    return snapshot


def _restore_footer_writable_styles(
    ws,
    footer_row: int,
    snapshot: list[dict],
    merge_specs: list[list[tuple[int, int]]],
) -> None:
    """Rebuild footer merges/styles like BLOCK 1/2 after row insertion."""
    if merge_specs:
        _apply_footer_merges(ws, footer_row, merge_specs)

    for offset, snap in enumerate(snapshot):
        dst_row = footer_row + offset
        ws.row_dimensions[dst_row].height = snap['height']
        for c, style in snap['cells'].items():
            dst = ws.cell(dst_row, c)
            if isinstance(dst, MergedCell):
                continue
            dst.font = style['font']
            dst.border = style['border']
            dst.fill = style['fill']
            dst.number_format = style['number_format']
            dst.protection = style['protection']
            dst.alignment = style['alignment']

    # Force label cells to match the official footer look used in BLOCK 1/2.
    labels = [snap['cells'].get(1, {}).get('value') for snap in snapshot]
    _write_footer_labels(ws, footer_row, [v if isinstance(v, str) else '' for v in labels])
    label_font = Font(name='Times New Roman', size=14, bold=False)
    label_align = Alignment(horizontal='left', vertical='center', wrap_text=False, shrink_to_fit=False)
    for offset in range(3):
        cell = ws.cell(footer_row + offset, 1)
        if isinstance(cell, MergedCell):
            continue
        cell.font = label_font
        cell.alignment = label_align


def _style_prototype_row(ws) -> int:
    """Prefer a filled Times New Roman student row with full answer/sign borders."""
    best = STUDENT_START_ROW
    for r in range(STUDENT_START_ROW, STUDENT_START_ROW + DEFAULT_STUDENT_SLOTS):
        if not ws.cell(r, 6).value:
            continue
        fonts = []
        ok = True
        for c in range(1, 7):
            font = _master_cell(ws, r, c).font
            name = (font.name or '').strip().lower()
            if 'times' not in name:
                ok = False
                break
            fonts.append((font.size or 0, bool(font.bold)))
        if not ok:
            continue
        has_supp = any(
            m.min_row == r and m.min_col >= 8
            for m in ws.merged_cells.ranges
        )
        if has_supp and len(set(fonts)) == 1 and fonts[0][0] >= 14 and not fonts[0][1]:
            return r
        best = r
    return best


def _force_student_data_font(ws, row: int) -> None:
    """Keep all student text identical even for long names / inserted rows."""
    font = Font(name='Times New Roman', size=14, bold=False)
    for c in range(1, 7):
        cell = _master_cell(ws, row, c)
        cell.font = font
        cell.alignment = Alignment(
            horizontal='center' if c != 6 else 'left',
            vertical='center',
            wrap_text=c == 6,
            shrink_to_fit=False,
        )


def _apply_student_row_style(
    ws,
    row: int,
    style_src_row: int,
    layout: dict,
) -> None:
    """Clone full student-row look (borders + merges), never from MergedCell stubs."""
    max_col = layout['max_col']
    src_height = ws.row_dimensions[style_src_row].height or 30
    ws.row_dimensions[row].height = src_height

    _unmerge_row_range(ws, row, 1, max_col)

    for c in range(1, max_col + 1):
        src = _master_cell(ws, style_src_row, c)
        dst = ws.cell(row, c)
        _copy_cell_style(src, dst)

    _apply_student_row_merges(ws, row, layout['student_supp_specs'])
    _force_student_data_font(ws, row)


def _normalize_student_row_styles(ws, first_row: int, last_row: int, layout: dict) -> None:
    style_src = _style_prototype_row(ws)
    for r in range(first_row, last_row + 1):
        _apply_student_row_style(ws, r, style_src, layout)


def _clear_student_area(ws, first_row: int, last_row: int, max_col: int) -> None:
    for r in range(first_row, last_row + 1):
        for c in range(1, max_col + 1):
            _set_cell_value(ws, r, c, None)


def _ensure_student_row_capacity(ws, needed: int, layout: dict) -> int:
    """Ensure student grid has enough rows before footer. Returns first footer row."""
    footer_row = layout['footer_row']
    available = footer_row - STUDENT_START_ROW
    if needed <= available:
        return footer_row

    insert_count = needed - available
    style_src = _style_prototype_row(ws)
    max_col = layout['max_col']
    footer_merge_specs = layout['footer_merge_specs']
    footer_style_snapshot = _snapshot_footer_writable_styles(ws, footer_row, max_col)

    _unmerge_ranges_from_row(ws, footer_row)
    ws.insert_rows(footer_row, amount=insert_count)

    new_footer_row = footer_row + insert_count

    for offset in range(insert_count):
        r = footer_row + offset
        _apply_student_row_style(ws, r, style_src, layout)
        for c in range(1, max_col + 1):
            _set_cell_value(ws, r, c, None)

    _restore_footer_writable_styles(
        ws,
        new_footer_row,
        footer_style_snapshot,
        footer_merge_specs,
    )
    layout['footer_row'] = new_footer_row
    return new_footer_row


def _clear_header_duplicates(ws, layout: dict, keep_cells: set) -> None:
    """Remove stray TOTAL / Block labels written outside merged header boxes."""
    max_col = layout['max_col']
    for r in range(4, 8):
        col_start = 7 if r < 7 else 10
        for c in range(col_start, max_col + 1):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell):
                continue
            if cell in keep_cells:
                continue
            val = cell.value
            if not isinstance(val, str):
                continue
            upper = val.upper()
            if any(token in upper for token in ('TOTAL', 'BLOCK NO', 'ROOM NO')):
                cell.value = None


def _fill_header(
    ws,
    layout: dict,
    *,
    department_label: str,
    exam_name: str,
    exam_option: str,
    semester_label: str,
    subject_code: str,
    subject_name: str,
    exam_date,
    exam_timing: str,
    block_no: int,
    room_no: str,
    total_students: int,
) -> None:
    max_col = layout['max_col']

    if not (ws['A1'].value or '').strip():
        ws['A1'] = 'L. J. Institute of Engineering & Technology, Ahmedabad'

    dept = (department_label or '').strip()
    ws['A2'] = (
        f'{dept} Department'
        if dept and not dept.lower().endswith('department')
        else (dept or ws['A2'].value)
    )

    exam_bits = [p for p in [(exam_name or '').strip(), (exam_option or '').strip()] if p]
    ws['A3'] = f"Examination: {' '.join(exam_bits)}" if exam_bits else 'Examination: '

    sem = (semester_label or '').strip()
    ws['A4'] = f'Semester & Branch: {sem}' if sem else 'Semester & Branch: '

    subj_bits = [p for p in [(subject_code or '').strip(), (subject_name or '').strip()] if p]
    ws['A5'] = (
        f"Subject Name with Code: {' - '.join(subj_bits)}"
        if subj_bits
        else 'Subject Name with Code:  '
    )

    total_cell = _find_label_master_cell(ws, 'TOTAL NO. OF STUDENTS', 4, 6, 7, max_col)
    present_cell = _find_label_master_cell(ws, 'TOTAL STUDENTS PRESENT', 4, 6, 7, max_col)
    absent_cell = _find_label_master_cell(ws, 'TOTAL STUDENT ABSENT', 4, 6, 7, max_col)
    block_cell = _find_label_master_cell(ws, 'Block No.', 7, 7, 10, max_col)

    keep_cells = {c for c in (total_cell, present_cell, absent_cell, block_cell) if c}
    _clear_header_duplicates(ws, layout, keep_cells)

    if total_cell:
        total_cell.value = f'TOTAL NO. OF STUDENTS -  {total_students}'
    if present_cell:
        present_cell.value = 'TOTAL STUDENTS PRESENT - '
    if absent_cell:
        absent_cell.value = 'TOTAL STUDENT ABSENT-\n'

    date_txt = exam_date.strftime('%d-%m-%Y') if exam_date else ''
    time_txt = (exam_timing or '').strip()
    ws['A7'] = f'Date: {date_txt}\nTime: {time_txt}'.rstrip()

    room = (room_no or '').strip()
    if block_cell:
        block_cell.value = f'Block No.:       {block_no}           Room No.: {room}'.rstrip()

    if not (ws['A8'].value or '').strip():
        ws['A8'] = 'Name of Jr. Supervisor:'
    if not (ws['A9'].value or '').strip():
        ws['A9'] = 'Roll Nos of Students who are absent:'


def _fill_students(ws, students, footer_row: int, layout: dict) -> None:
    last_data_row = footer_row - 1
    max_col = layout['max_col']
    _normalize_student_row_styles(ws, STUDENT_START_ROW, last_data_row, layout)
    _clear_student_area(ws, STUDENT_START_ROW, last_data_row, max_col)

    for idx, student in enumerate(students):
        r = STUDENT_START_ROW + idx
        if r >= footer_row:
            break
        batch_name = student.batch.name if getattr(student, 'batch_id', None) else ''
        enroll = (student.enrollment_no or '').strip()
        roll = (student.roll_no or '').strip()
        roll_val: object = roll
        if roll.isdigit():
            roll_val = int(roll)
        enroll_val: object = enroll
        if enroll.isdigit():
            enroll_val = int(enroll)

        _set_cell_value(ws, r, 1, idx + 1)
        _set_cell_value(ws, r, 2, batch_name)
        _set_cell_value(ws, r, 3, roll_val)
        _set_cell_value(ws, r, 4, enroll_val)
        _set_cell_value(ws, r, 5, (student.branch or '').strip().upper())
        _set_cell_value(ws, r, 6, (student.name or '').strip())


def _row_height(ws, row: int, default: float = 15.0) -> float:
    h = ws.row_dimensions[row].height
    return float(h) if h else default


def _estimate_sheet_width_points(ws, max_col: int) -> float:
    """Approximate printed width in points from Excel column widths."""
    total = 0.0
    for c in range(1, max_col + 1):
        letter = get_column_letter(c)
        width = ws.column_dimensions[letter].width
        if width is None:
            width = 8.43
        # Excel: ~7px per character width unit; convert px→pt at 96dpi.
        total += float(width) * 7.0 * (72.0 / 96.0)
    return max(total, 1.0)


def _expand_rows_to_fill_a4(ws, end_row: int, footer_row: int, student_count: int, max_col: int) -> None:
    """
    Stretch student + footer rows so fit-to-page fills almost the full A4 height.

    Fit Sheet on One Page scales by the tighter dimension. Attendance sheets are usually
    width-limited, which leaves bottom whitespace. Increasing row heights until the
    height/width ratio matches A4 removes that gap.
    """
    margin_lr = 0.3 + 0.25
    margin_tb = 0.3 + 0.3
    a4_width_pt = (210.0 / 25.4 - margin_lr) * 72.0
    a4_height_pt = (297.0 / 25.4 - margin_tb) * 72.0

    content_width = _estimate_sheet_width_points(ws, max_col)
    width_scale = min(1.0, a4_width_pt / content_width)
    # After width scaling, content height should nearly equal A4 usable height.
    target_total = (a4_height_pt / max(width_scale, 0.01)) * 0.98

    current_total = sum(_row_height(ws, r) for r in range(1, end_row + 1))
    if current_total >= target_total:
        return

    extra = target_total - current_total
    student_end = max(STUDENT_START_ROW, footer_row - 1)
    student_rows = list(range(STUDENT_START_ROW, student_end + 1))
    footer_rows = list(range(footer_row, min(end_row, footer_row + 2) + 1))
    header_rows = list(range(1, STUDENT_START_ROW))

    weights: dict[int, float] = {}
    for r in student_rows:
        weights[r] = 4.0
    for r in footer_rows:
        weights[r] = 2.5
    for r in header_rows:
        weights[r] = 0.45
    # Keep thin spacer row 10 from ballooning if present.
    if 10 in weights:
        weights[10] = 0.15

    weight_sum = sum(weights.values()) or 1.0
    # Allow taller rows for fewer students; still grow for dense blocks.
    if student_count <= 15:
        max_student, max_footer, max_header = 58.0, 48.0, 34.0
    elif student_count <= 20:
        max_student, max_footer, max_header = 48.0, 42.0, 30.0
    elif student_count <= 28:
        max_student, max_footer, max_header = 38.0, 36.0, 26.0
    else:
        max_student, max_footer, max_header = 30.0, 32.0, 24.0

    for r, weight in weights.items():
        add = extra * (weight / weight_sum)
        cur = _row_height(ws, r)
        if r in student_rows:
            ws.row_dimensions[r].height = min(max_student, cur + add)
        elif r in footer_rows:
            ws.row_dimensions[r].height = min(max_footer, cur + add)
        else:
            ws.row_dimensions[r].height = min(max_header, cur + add)

    # Distribute any leftover (hit caps) evenly across student rows.
    current_total = sum(_row_height(ws, r) for r in range(1, end_row + 1))
    leftover = target_total - current_total
    if leftover > 2 and student_rows:
        bump = leftover / len(student_rows)
        for r in student_rows:
            ws.row_dimensions[r].height = _row_height(ws, r) + bump


def _configure_print_layout(
    ws,
    end_row: int,
    layout: dict,
    student_count: int = 0,
    footer_row: int | None = None,
) -> None:
    """Force direct-print A4 layout matching the official LJ attendance sheets."""
    last_col = get_column_letter(layout['max_col'])
    ws.print_area = f'A1:{last_col}{end_row}'
    ws.sheet_view.showGridLines = False
    ws.page_breaks = []
    ws.col_breaks = []

    footer = footer_row or layout.get('footer_row') or (end_row - 2)
    _expand_rows_to_fill_a4(
        ws,
        end_row,
        footer,
        max(student_count, 1),
        layout['max_col'],
    )

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.scale = None
    if ws.sheet_properties.pageSetUpPr is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties()
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.pageSetUpPr.autoPageBreaks = False

    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = True

    ws.page_margins = PageMargins(
        left=0.3,
        right=0.25,
        top=0.3,
        bottom=0.3,
        header=0.08,
        footer=0.08,
    )


def _normalize_workbook_sheets(wb, required: int):
    proto = _pick_prototype_sheet(wb)
    for ws in list(wb.worksheets):
        if ws.title != proto.title:
            wb.remove(ws)
    proto.title = _safe_sheet_title(1)
    while len(wb.worksheets) < required:
        wb.copy_worksheet(proto)
    while len(wb.worksheets) > required:
        wb.remove(wb.worksheets[-1])
    for i, ws in enumerate(wb.worksheets, start=1):
        ws.title = _safe_sheet_title(i)
    return wb


def build_exam_attendance_workbook(
    *,
    allocations: list,
    department_label: str,
    exam_name: str,
    exam_option: str,
    semester_label: str,
    subject_code: str,
    subject_name: str,
    exam_date,
    exam_timing: str,
    template_file=None,
):
    wb = _load_base_workbook(template_file)
    wb = _normalize_workbook_sheets(wb, max(1, len(allocations)))

    for idx, (block, students) in enumerate(allocations, start=1):
        ws = wb.worksheets[idx - 1]
        layout = _capture_sheet_layout(ws)
        needed = max(len(students), 1)
        footer_row = _ensure_student_row_capacity(ws, needed, layout)
        _fill_header(
            ws,
            layout,
            department_label=department_label,
            exam_name=exam_name,
            exam_option=exam_option,
            semester_label=semester_label,
            subject_code=subject_code,
            subject_name=subject_name,
            exam_date=exam_date,
            exam_timing=exam_timing,
            block_no=getattr(block, 'block_no', idx),
            room_no=getattr(block, 'room_no', '') or '',
            total_students=len(students),
        )
        _fill_students(ws, students, footer_row, layout)
        end_row = footer_row + 2
        _configure_print_layout(
            ws,
            end_row,
            layout,
            student_count=len(students),
            footer_row=footer_row,
        )

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def sanitize_attendance_filename_piece(value: str, fallback: str) -> str:
    txt = re.sub(r'[^A-Za-z0-9 _().-]+', '', (value or '').strip())
    txt = re.sub(r'\s+', ' ', txt).strip()
    return txt or fallback
