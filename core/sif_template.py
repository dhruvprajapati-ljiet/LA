from __future__ import annotations

import copy
import re
from datetime import date, datetime, time
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook

SIF_WORKBOOK_NAME = 'SIF 2025_9-JUL-25.xlsx'

# Portal shows the eight “…Marksheet…” tabs (Sem-1 … Sem-8) only. The workbook also has
# Sem-1–2 option grids and Sem-3–4 / Sem-5–6 / Sem-7–8 summary sheets — hide those in UI/PDF
# so navigation matches the circulated marksheet sequence (storage keys stay valid if data exists).
SIF_PORTAL_EXCLUDED_SHEET_LABELS = frozenset(
    {
        '6 Sem-1-2 Option1',
        '6 Sem-1-2 Option 2',
        '7 Sem-3-4',
        '8 Sem-5-6',
        '9 Sem-7-8',
    }
)

_SIF_PORTAL_EXCLUDED_NORMALIZED = frozenset(
    re.sub(r'\s+', ' ', x.strip()) for x in SIF_PORTAL_EXCLUDED_SHEET_LABELS
)


def sif_section_in_portal(sec: dict) -> bool:
    lab = re.sub(r'\s+', ' ', (sec.get('label') or '').strip())
    return lab not in _SIF_PORTAL_EXCLUDED_NORMALIZED


def filter_sif_sections_for_portal(sections: list[dict]) -> list[dict]:
    return [s for s in sections if sif_section_in_portal(s)]


def _workbook_path() -> Path:
    return Path(__file__).resolve().parent.parent / SIF_WORKBOOK_NAME


def _workbook_cache_stamp(path: Path | None = None) -> str:
    """
    Lightweight workbook signature used by cache keys.
    Auto-invalidates parsed sections when Excel file changes on disk.
    """
    wb_path = path or _workbook_path()
    try:
        st = wb_path.stat()
        return f'{int(st.st_mtime_ns)}:{int(st.st_size)}'
    except OSError:
        return 'missing'


def _sheet_key(sheet_name: str, idx: int) -> str:
    base = re.sub(r'[^a-z0-9]+', '_', (sheet_name or '').lower()).strip('_')
    return f'{idx + 1}_{base[:80]}' if base else f'{idx + 1}_sheet'


def _clean_text(v):
    """Normalize Excel cell values for labels and template text (not saved payload)."""
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'Yes' if v else 'No'
    if isinstance(v, datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0 and v.microsecond == 0:
            return v.strftime('%d-%m-%Y')
        return v.strftime('%d-%m-%Y %H:%M')
    if isinstance(v, date):
        return v.strftime('%d-%m-%Y')
    if isinstance(v, time):
        return v.strftime('%H:%M')
    s = re.sub(r'\s+', ' ', str(v)).strip()
    if s.startswith('#'):
        return ''
    return s


def _template_cell_treats_as_empty_for_editable(txt: str) -> bool:
    """Bordered template cells that only show a dash/em dash are still fillable in Excel."""
    t = (txt or '').strip()
    if not t:
        return True
    return t in ('-', '–', '—', '―')


def sif_cell_value_is_blank(value) -> bool:
    """True for empty / dash placeholders (not real user data)."""
    return _template_cell_treats_as_empty_for_editable('' if value is None else str(value))


def sif_normalize_posted_field_raw(raw: str) -> str:
    """Strip POST values; treat dash-only placeholders as empty so they are not saved."""
    s = (raw or '').strip()
    if sif_cell_value_is_blank(s):
        return ''
    return s


def format_sif_payload_value_for_display(value) -> str:
    """
    Format JSON-stored field strings for HTML/PDF view: ISO datetimes, Excel bool strings,
    scientific floats — avoids one-character-per-line wrapping in narrow columns.
    """
    if value is None:
        return ''
    if isinstance(value, bool):
        return 'Yes' if value else 'No'
    if not isinstance(value, str):
        value = str(value)
    s = value.strip()
    if not s or sif_cell_value_is_blank(s):
        return ''
    low = s.lower()
    if low in ('true', 'false'):
        return 'Yes' if low == 'true' else 'No'
    if len(s) >= 10 and s[4] == '-' and s[7] == '-':
        for fmt, n in (
            ('%Y-%m-%d %H:%M:%S.%f', 26),
            ('%Y-%m-%d %H:%M:%S', 19),
            ('%Y-%m-%d', 10),
        ):
            if len(s) >= n:
                try:
                    dt = datetime.strptime(s[:n], fmt)
                    if dt.hour or dt.minute or dt.second:
                        return dt.strftime('%d-%m-%Y %H:%M')
                    return dt.strftime('%d-%m-%Y')
                except ValueError:
                    continue
    if re.match(r'^-?\d+(\.\d+)?[eE][+-]?\d+$', s):
        try:
            f = float(s)
            if f == int(f):
                return str(int(f))
            out = f'{f:.8f}'.rstrip('0').rstrip('.')
            return out or '0'
        except ValueError:
            pass
    return s


def _looks_like_editable_placeholder(txt: str, col_idx: int) -> bool:
    t = (txt or '').strip()
    if not t:
        return False
    if col_idx == 1 and re.match(r'^Sub\.?\s*\d+\s*[-–]', t, flags=re.IGNORECASE):
        return True
    return False


def _text_extends_sif_table_right_edge(txt: str) -> bool:
    """
    Excel often has extra columns to the right (e.g. 'Analyze Dept', 'Analyze Roots') that
    are tooling / notes and must not widen the student grid.
    """
    low = (txt or '').lower()
    if 'analyze' in low and any(x in low for x in ('dept', 'department', 'root', 'roots')):
        return False
    return True


def _sheet_logical_max_col(
    ws,
    merged_top_left: dict,
    merged_skip: set,
    max_row_cap: int,
    scan_cap: int,
) -> int:
    """
    Rightmost column that belongs to the real table: any non-empty text, plus horizontal
    span of merged cells whose top-left has text. Stops phantom columns where Excel only
    drew borders / print area (no labels or values) from becoming editable inputs.
    """
    best = 0
    for r in range(1, max_row_cap + 1):
        for c in range(1, scan_cap + 1):
            if (r, c) in merged_skip:
                continue
            t = _clean_text(ws.cell(r, c).value)
            if t and _text_extends_sif_table_right_edge(t):
                best = max(best, c)
    for (r, c), (rspan, cspan) in merged_top_left.items():
        t = _clean_text(ws.cell(r, c).value)
        if t and _text_extends_sif_table_right_edge(t):
            best = max(best, c + int(cspan) - 1)
    return best


def _annotate_project_seminar_row_kinds(rows: list) -> None:
    """
    Mark title / column-header / footer rows for Excel-like black-band styling.
    Mirrors typical SIF sheets: merged title row, header row, data, footer with Page N.
    """
    if not rows:
        return
    n = len(rows)
    for row in rows:
        row['row_kind'] = ''

    def vis(i: int):
        return [c for c in rows[i]['cells'] if not c.get('skip')]

    def joined_cells(i: int) -> str:
        return ' '.join(_clean_text(c.get('text', '')) for c in vis(i))

    last_i = n - 1
    if re.search(r'page\s*\d+', joined_cells(last_i), re.I):
        rows[last_i]['row_kind'] = 'footer'

    def _row_looks_like_colhead(i: int) -> bool:
        """A column-header row has several text labels in its visible cells.

        Continuation sheets (e.g. Home Visit SY, PTM U) start with the title,
        then jump straight into data — R1 there has only the Sr.No label, so it
        must NOT be tagged as colhead (otherwise it gets the header band styling
        and the Sr.No cell loses its writing space).
        """
        cells = vis(i)
        if len(cells) < 4:
            return False
        text_count = sum(1 for c in cells if _clean_text(c.get('text', '')))
        return text_count >= max(3, len(cells) // 2)

    c0 = vis(0)
    cs0 = int(c0[0].get('colspan') or 1) if c0 else 1
    if len(c0) == 1 and cs0 >= 4:
        rows[0]['row_kind'] = 'title'
        if n >= 2 and rows[1]['row_kind'] != 'footer':
            if not re.search(r'page\s*\d+', joined_cells(1), re.I):
                if _row_looks_like_colhead(1):
                    rows[1]['row_kind'] = 'colhead'
    elif len(c0) >= 4:
        nonempty = sum(1 for c in c0 if _clean_text(c.get('text', '')))
        if nonempty >= min(4, len(c0)) and rows[0]['row_kind'] != 'footer':
            rows[0]['row_kind'] = 'colhead'

    # Second and later merged title rows (e.g. "Project and Seminar Details SEM-8" under SEM-7
    # on the same sheet). Without ``row_kind=title`` the PDF truncator treats every data row as
    # one bucket and keeps only the first N rows — SEM-8 disappears.
    def _row_looks_like_inner_title(i: int) -> bool:
        if rows[i].get('row_kind') == 'footer':
            return False
        cells = vis(i)
        if len(cells) != 1:
            return False
        cs = int(cells[0].get('colspan') or 1)
        if cs < 4:
            return False
        txt = _clean_text(cells[0].get('text', ''))
        if not txt or len(txt) < 6:
            return False
        if re.search(r'page\s*\d+', txt, re.I):
            return False
        low = txt.lower()
        return any(
            k in low
            for k in (
                'project',
                'seminar',
                'internship',
                'placement',
                'hostel',
                'scholarship',
                'co-curricular',
                'cocurricular',
                'mooc',
                'higher',
                'entrepreneur',
                'apology',
                'assurance',
            )
        )

    for i in range(1, n):
        if rows[i].get('row_kind'):
            continue
        if _row_looks_like_inner_title(i):
            rows[i]['row_kind'] = 'title'

    for i in range(n - 1):
        if rows[i].get('row_kind') != 'title':
            continue
        j = i + 1
        if rows[j].get('row_kind') in ('title', 'footer'):
            continue
        if re.search(r'page\s*\d+', joined_cells(j), re.I):
            continue
        if _row_looks_like_colhead(j):
            rows[j]['row_kind'] = 'colhead'


# Official Project & Seminar SIF sheets: Sr.No., Sem, IDP/UDP, Type, Subject, Title, Evaluated, Guide (columns A–H).
SIF_PROJECT_SEMINAR_MAX_COLS = 8
# PDF only: semester Project & Seminar grids, internship, and placement are capped to this
# many data slots so black-band + footer stay on one A4 landscape page (workbooks often
# carry 10–14 handwriting rows — too tall after form-fit typography + xhtml2pdf shrink).
SIF_PDF_SINGLE_PAGE_BAND_MAX_DATA_ROWS = 6
# Sem-7 + Sem-8 on one sheet: two stacked bands must each stay short enough for one landscape page.
SIF_PDF_PROJECT_SEM_7_8_MAX_DATA_ROWS_PER_BAND = 4
# Internship / Placement: fixed column counts from the official workbook (sheets 48–49).
SIF_INTERNSHIP_MAX_COLS = 10
SIF_PLACEMENT_MAX_COLS = 8
# Sheet 50: two stacked eight-column grids (Higher Education + Entrepreneurship).
SIF_HIGHER_EDU_ENTREPRENEURSHIP_MAX_COLS = 8
# Semester SPI/marks grids (Sem-1-2, Sem-3-4, …): trim phantom columns past real marks + Uni blocks.
SIF_SEM_MARKSHEET_MAX_COLS = 26

# Synthetic “Fees data” grid — portal + PDF only (no Excel tab).
SIF_FEES_DATA_SECTION_KEY = '_sif_fees_data'
SIF_FEES_DATA_MAX_COLS = 8


def _section_key_looks_fees_data(section_key: str) -> bool:
    return (section_key or '') == SIF_FEES_DATA_SECTION_KEY


def _section_key_looks_internship(section_key: str) -> bool:
    sk = (section_key or '').lower()
    return 'internship' in sk


def _section_key_looks_placement(section_key: str) -> bool:
    sk = (section_key or '').lower()
    return 'placement' in sk


def _sheet_is_internship(sheet_name: str, sheet_key: str) -> bool:
    if _section_key_looks_internship(sheet_key):
        return True
    sn = (sheet_name or '').lower()
    return 'internship' in sn


def _sheet_is_placement(sheet_name: str, sheet_key: str) -> bool:
    if _section_key_looks_placement(sheet_key):
        return True
    sn = (sheet_name or '').lower()
    return 'placement' in sn and 'detail' in sn


def _section_key_looks_higheredu_entrepreneurship(section_key: str) -> bool:
    sk = (section_key or '').lower()
    if 'higheredu' in sk:
        return True
    return 'higher' in sk and 'entrepreneur' in sk


def _sheet_is_higheredu_entrepreneurship(sheet_name: str, sheet_key: str) -> bool:
    if _section_key_looks_higheredu_entrepreneurship(sheet_key):
        return True
    sn = (sheet_name or '').lower()
    return 'higheredu' in sn or ('higher' in sn and 'entrepreneur' in sn)


def sif_sheet_column_cap(sheet_name: str, sheet_key: str) -> int | None:
    """Fixed-width grids: cap Excel columns so phantom print-area cells are not rendered."""
    if _sheet_is_project_seminar(sheet_name, sheet_key):
        return SIF_PROJECT_SEMINAR_MAX_COLS
    if _sheet_is_internship(sheet_name, sheet_key):
        return SIF_INTERNSHIP_MAX_COLS
    if _sheet_is_placement(sheet_name, sheet_key):
        return SIF_PLACEMENT_MAX_COLS
    if _sheet_is_higheredu_entrepreneurship(sheet_name, sheet_key):
        return SIF_HIGHER_EDU_ENTREPRENEURSHIP_MAX_COLS
    return None


def sif_fixed_grid_max_cols(section_key: str) -> int | None:
    """HTTP/view clamp: same caps as load_sif_sections (match by section key only)."""
    if _section_key_looks_fees_data(section_key):
        return SIF_FEES_DATA_MAX_COLS
    if _section_key_looks_project_seminar(section_key):
        return SIF_PROJECT_SEMINAR_MAX_COLS
    if _section_key_looks_internship(section_key):
        return SIF_INTERNSHIP_MAX_COLS
    if _section_key_looks_placement(section_key):
        return SIF_PLACEMENT_MAX_COLS
    if _section_key_looks_higheredu_entrepreneurship(section_key):
        return SIF_HIGHER_EDU_ENTREPRENEURSHIP_MAX_COLS
    return None


def _section_key_looks_project_seminar(section_key: str) -> bool:
    """Match section keys like …project_and_seminar… or …project_seminar… (slug may omit 'and')."""
    sk = (section_key or '').lower()
    if 'project' in sk and 'seminar' in sk:
        return True
    return bool(re.search(r'project.{0,40}seminar|seminar.{0,40}project', sk))


def _sheet_is_project_seminar(sheet_name: str, sheet_key: str) -> bool:
    """Detect Project & Seminar workbook sheets (~41–47) using tab name + key."""
    if _section_key_looks_project_seminar(sheet_key):
        return True
    sn = (sheet_name or '').lower()
    return 'project' in sn and 'seminar' in sn


def _sheet_is_semester_marksheet(sheet_name: str, sheet_key: str) -> bool:
    """Sem-1-2, Sem-3-4, Sem-5-6, … result option sheets (not personal / project seminar)."""
    if sheet_key in SIF_SEM_OPTION_KEYS:
        return True
    sn = (sheet_name or '').lower()
    sk = (sheet_key or '').lower()
    if re.search(r'\bsem[_\s-]*[0-9]', sn) or re.search(r'\bsem[_\s-]*[0-9]', sk):
        return True
    if 'sem-' in sn and re.search(r'\d', sn):
        return True
    return False


def _semester_marksheet_soft_column_cap(sheet_name: str, sheet_key: str) -> int | None:
    if _sheet_is_semester_marksheet(sheet_name, sheet_key):
        return SIF_SEM_MARKSHEET_MAX_COLS
    return None


def _clamp_project_seminar_colspans(rows: list, max_cols: int) -> None:
    """Ensure no <td colspan> can widen the table past the A:H grid."""
    for row in rows:
        for c in row.get('cells') or []:
            if c.get('skip'):
                continue
            ci = int(c.get('c') or 1)
            cs = int(c.get('colspan') or 1)
            cap = max_cols - ci + 1
            if cap < 1:
                cap = 1
            if cs > cap:
                c['colspan'] = cap


def is_project_seminar_section(section_key: str) -> bool:
    """Public helper for views: whether this SIF section uses the Project & Seminar A:H grid."""
    return _section_key_looks_project_seminar(section_key)


def _filter_cells_to_max_excel_col(cells: list, max_cols: int) -> list:
    """
    Drop any cell slot whose Excel column index exceeds max_cols.
    Skip cells carry `c` from the grid builder; legacy rows fall back to list index 0..max_cols-1.
    """
    out = []
    for i, cell in enumerate(cells):
        cidx = cell.get('c')
        if cidx is not None:
            try:
                if int(cidx) <= max_cols:
                    out.append(cell)
            except (TypeError, ValueError):
                if i < max_cols:
                    out.append(cell)
        elif i < max_cols:
            out.append(cell)
    return out


def _rebuild_row_cells_max_table_columns(cells: list, max_cols: int) -> list:
    """
    Rebuild one row's cell list so rendered <tr> spans at most max_cols table columns.
    Skip entries emit no <td>; each non-skip consumes min(colspan, remaining) columns.
    """
    mc = max_cols
    out: list = []
    used = 0
    for c in cells:
        if used >= mc:
            break
        if c.get('skip'):
            out.append(c)
            continue
        rem = mc - used
        if rem < 1:
            break
        cs = min(int(c.get('colspan') or 1), rem)
        if cs < 1:
            continue
        nc = dict(c)
        nc['colspan'] = cs
        out.append(nc)
        used += cs
    return out


def apply_fixed_grid_ui_row_clamp(selected_rows: list, max_cols: int) -> None:
    """
    Last line of defence at HTTP render time: cap columns, clamp colspans,
    and strip inputs from title/header/footer rows. Fixes stale lru_cache or old workbook shapes.
    Mutates selected_rows (already a per-request copy from the view).
    """
    for row in selected_rows:
        raw = row.get('cells') or []
        raw = _filter_cells_to_max_excel_col(raw, max_cols)
        row['cells'] = _rebuild_row_cells_max_table_columns(raw, max_cols)
        cells = row['cells']
        rk = (row.get('row_kind') or '').strip()
        if rk in ('title', 'colhead', 'footer'):
            for c in cells:
                if not c.get('skip') and c.get('editable'):
                    c['editable'] = False

    # Excel often marks the black header band with rowspan=2 on each <td>. The next data row
    # still lists eight cells; in HTML those must not occupy columns 1–8 while the header
    # rowspan is active — they would start at column 9+ (ghost columns). Browsers partly mask
    # this with table-layout:fixed + colgroup; xhtml2pdf draws the extra columns. These sheets
    # only use rowspan on title/colhead; a single-height header in the UI/PDF is acceptable.
    for row in selected_rows:
        for c in row.get('cells') or []:
            if c.get('skip'):
                continue
            c['rowspan'] = 1


def build_sif_view_rows_for_section(section: dict, payload: dict | None) -> list:
    """
    Build a deep-copied row list for HTTP/PDF view: fill editable cell values from payload
    and apply fixed-grid UI clamp when the section uses a capped column layout.
    """
    payload = payload or {}
    selected_rows: list = []
    for row in section.get('rows', []):
        rcells = []
        for cell in row.get('cells', []):
            if cell.get('skip'):
                rcells.append(cell)
                continue
            cc = dict(cell)
            if cc.get('editable'):
                cc['value'] = format_sif_payload_value_for_display(payload.get(cc['key'], ''))
            elif cc.get('key') in payload:
                # Allow controlled override for template text cells (e.g., marksheet
                # formula lines with dynamic bonus values imported from Excel).
                cc['text'] = format_sif_payload_value_for_display(payload.get(cc['key'], ''))
            rcells.append(cc)
        selected_rows.append(
            {'r': row['r'], 'cells': rcells, 'row_kind': row.get('row_kind') or ''}
        )
    cap = sif_fixed_grid_max_cols(section['key'])
    if cap is not None:
        apply_fixed_grid_ui_row_clamp(selected_rows, cap)
    if (section.get('key') or '') == '45_40_manishbhai_l':
        from core.student_friends_details import enrich_manishbhai_rows_with_friend_photos

        enrich_manishbhai_rows_with_friend_photos(selected_rows, payload)
    from core.sif_home_visit_signatures import (
        enrich_home_visit_rows_with_parent_signs,
        is_home_visit_or_ptm_section_key,
    )

    if is_home_visit_or_ptm_section_key(section.get('key') or ''):
        enrich_home_visit_rows_with_parent_signs(selected_rows, payload)
    return selected_rows


def _sif_norm_label(txt: str) -> str:
    return re.sub(r'\s+', ' ', (txt or '').strip()).lower()


def _is_aadhar_number_label(n: str) -> bool:
    """True only for Aadhar/Aadhaar card number fields, not names \"as per Aadhar card\"."""
    if 'aadhar card no' in n or 'aadhaar card no' in n:
        return True
    if 'full name' in n or ' as per ' in n or n.startswith('as per '):
        return False
    if 'aadhar' in n or 'aadhaar' in n:
        if "student's aadhar" in n or "student s aadhar" in n:
            return 'card no' in n or 'card number' in n
    return False


def sif_section_editable_label_map(section: dict) -> dict[str, str]:
    """Best-effort map: editable cell key -> human label text from the same row."""
    out: dict[str, str] = {}
    for row in section.get('rows', []):
        label_candidates: list[str] = []
        for cell in row.get('cells', []):
            if cell.get('skip'):
                continue
            if cell.get('editable'):
                continue
            txt = _clean_text(cell.get('text', ''))
            if txt:
                label_candidates.append(txt)
        if not label_candidates:
            continue
        # Prefer the richest human label; ignore serial numbers like "1", "6", etc.
        rich = [
            t for t in label_candidates
            if re.search(r'[A-Za-z]', t) and not re.fullmatch(r'\d+([.)-]\d+)?', t)
        ]
        label = max(rich, key=len) if rich else max(label_candidates, key=len)
        for cell in row.get('cells', []):
            if cell.get('skip'):
                continue
            if cell.get('editable') and label:
                out[cell.get('key')] = label
    return out


_SIF_IMPORTANT_LABEL_SNIPPETS = (
    'l j u enrollment no',
    'enrollment no',
    "student's first name",
    "student's middle name",
    "student's surname",
    'gender',
    "student's aadhar card no",
    "student's abc id",
    'date of birth',
    "student's mobile no",
    'residential landline no',
    "father's full name",
    "father's mobile no",
    "mother's full name",
    "student's full name ( as per hsc )",
)


def sif_section_important_field_keys(section: dict) -> list[str]:
    keys: list[str] = []
    label_map = sif_section_editable_label_map(section)
    for key, label in label_map.items():
        n = _sif_norm_label(label)
        if any(s in n for s in _SIF_IMPORTANT_LABEL_SNIPPETS):
            keys.append(key)
    return keys


_SIF_DOB_MONTH_TO_NUM = {
    'jan': 1, 'january': 1,
    'feb': 2, 'february': 2,
    'mar': 3, 'march': 3,
    'apr': 4, 'april': 4,
    'may': 5,
    'jun': 6, 'june': 6,
    'jul': 7, 'july': 7,
    'aug': 8, 'august': 8,
    'sep': 9, 'sept': 9, 'september': 9,
    'oct': 10, 'october': 10,
    'nov': 11, 'november': 11,
    'dec': 12, 'december': 12,
}
_SIF_DOB_MONTH_DISPLAY = (
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
    'Jul', 'Aug', 'Sept', 'Oct', 'Nov', 'Dec',
)


def sif_normalize_dob_value(raw: str) -> str:
    """Normalize DOB to dd-Mon-yyyy (e.g. 09-Sept-1998). Empty string if invalid."""
    v = (raw or '').strip()
    if not v:
        return ''
    m_iso = re.match(r'^(\d{4})-(\d{2})-(\d{2})$', v)
    if m_iso:
        y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            mon = _SIF_DOB_MONTH_DISPLAY[mo - 1]
            return f'{d:02d}-{mon}-{y}'
        return ''
    m_dmy = re.match(r'^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$', v)
    if m_dmy:
        d, mo, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            mon = _SIF_DOB_MONTH_DISPLAY[mo - 1]
            return f'{d:02d}-{mon}-{y}'
        return ''
    m_mon = re.match(r'^(\d{1,2})-([A-Za-z]{3,9})-(\d{4})$', v, re.IGNORECASE)
    if m_mon:
        d = int(m_mon.group(1))
        y = int(m_mon.group(3))
        mo_num = _SIF_DOB_MONTH_TO_NUM.get(m_mon.group(2).lower())
        if mo_num and 1 <= d <= 31:
            mon = _SIF_DOB_MONTH_DISPLAY[mo_num - 1]
            return f'{d:02d}-{mon}-{y}'
    return ''


def sif_normalize_field_value_for_save(label: str, raw: str) -> str:
    """Uppercase workbook answers except DOB, which is normalized to dd-Mon-yyyy."""
    n = _sif_norm_label(label)
    if 'date of birth' in n:
        normalized = sif_normalize_dob_value(raw)
        return normalized if normalized else raw.strip().upper()
    return (raw or '').strip().upper()


def sif_section_validation_rules(section: dict) -> dict[str, dict]:
    """
    Return key->rule for strict digit fields.
    rule: {"type": "digits", "count": <int>, "label": <str>}
    """
    rules: dict[str, dict] = {}
    label_map = sif_section_editable_label_map(section)
    for key, label in label_map.items():
        n = _sif_norm_label(label)
        if _is_aadhar_number_label(n):
            rules[key] = {'type': 'digits', 'count': 12, 'label': label, 'kind': 'aadhar'}
            continue
        if 'abc id' in n:
            rules[key] = {'type': 'digits', 'count': 12, 'label': label, 'kind': 'abc'}
            continue
        if "student's mobile no" in n:
            rules[key] = {'type': 'digits', 'count': 10, 'label': label, 'kind': 'mobile10'}
            continue
        if "father's mobile no" in n:
            if 'other no' not in n:
                rules[key] = {'type': 'digits', 'count': 10, 'label': label, 'kind': 'mobile10'}
            continue
        if 'mother' in n and 'mobile' in n:
            rules[key] = {'type': 'digits', 'count': 10, 'label': label, 'kind': 'mobile10'}
            continue
        if 'pin code' in n:
            rules[key] = {'type': 'digits', 'count': 6, 'label': label, 'kind': 'pin6'}
            continue
        if 'date of birth' in n:
            rules[key] = {'type': 'dob', 'label': label}
            continue
    return rules


def sif_validate_payload_for_section(section: dict, payload: dict) -> list[str]:
    """Validation error messages for entered payload."""
    errs: list[str] = []
    for key, rule in sif_section_validation_rules(section).items():
        raw = (payload.get(key) or '').strip()
        if not raw or raw == '-':
            continue
        if rule.get('type') == 'digits':
            need = int(rule.get('count') or 0)
            if not (raw.isdigit() and len(raw) == need):
                errs.append(f'{rule.get("label")}: must be exactly {need} digits.')
            continue
        if rule.get('type') == 'dob':
            if not sif_normalize_dob_value(raw):
                errs.append(
                    f'{rule.get("label")}: use dd-Mon-yyyy format (e.g. 09-Sept-1998).'
                )
    return errs


def sif_required_fields_by_serial_numbers(section: dict, serial_numbers) -> list[dict]:
    """
    Resolve workbook serial numbers (shown in first column, e.g. 1, 2, 25, 89) to
    editable field keys for the given section.

    Returns list of dicts:
      {"serial": <int>, "key": <str>, "label": <str>}
    """
    want = {int(x) for x in (serial_numbers or []) if str(x).strip().isdigit()}
    if not want:
        return []
    label_map = sif_section_editable_label_map(section)
    out: list[dict] = []
    for row in section.get('rows', []):
        cells = [c for c in (row.get('cells') or []) if not c.get('skip')]
        if not cells:
            continue
        sr_cell = next((c for c in cells if int(c.get('c') or 0) == 1), None)
        sr_txt = (sr_cell.get('text') if sr_cell else '') or ''
        sr_txt = str(sr_txt).strip()
        if not sr_txt.isdigit():
            continue
        serial = int(sr_txt)
        if serial not in want:
            continue
        editable = next((c for c in cells if c.get('editable') and c.get('key')), None)
        if not editable:
            continue
        key = editable.get('key')
        out.append(
            {
                'serial': serial,
                'key': key,
                'label': label_map.get(key, key),
            }
        )
    out.sort(key=lambda x: x['serial'])
    return out


def apply_project_seminar_ui_row_clamp(selected_rows: list) -> None:
    apply_fixed_grid_ui_row_clamp(selected_rows, SIF_PROJECT_SEMINAR_MAX_COLS)


def strip_skip_cells_for_pdf_export(rows: list) -> None:
    """
    PDF renderers (xhtml2pdf) can mis-count columns when rows mix many trailing `skip`
    placeholders with colspan. Template never outputs <td> for skip — drop them so each
    row is only real cells, then clamp can enforce A:H (or 10/8 col) grids reliably.
    """
    for row in rows:
        cells = row.get('cells') or []
        row['cells'] = [c for c in cells if not c.get('skip')]


def apply_fixed_grid_pdf_export_clamp(rows: list, max_cols: int) -> None:
    """Second pass for PDF: strip skips then re-clamp logical column width."""
    strip_skip_cells_for_pdf_export(rows)
    apply_fixed_grid_ui_row_clamp(rows, max_cols)


def _clip_project_seminar_cell_lists(rows: list, editable_keys: list, max_cols: int) -> None:
    """Last-resort: drop any per-row cell slots beyond max_cols (stale grids / bad cache)."""
    drop = set()
    for row in rows:
        cells = row.get('cells') or []
        if len(cells) <= max_cols:
            continue
        for c in cells[max_cols:]:
            if not c.get('skip') and c.get('editable'):
                drop.add(c['key'])
        row['cells'] = cells[:max_cols]
    if drop:
        editable_keys[:] = [k for k in editable_keys if k not in drop]


def _collapse_project_seminar_fragment_title_row(rows: list, editable_keys: list, max_cols: int) -> None:
    """
    Some workbooks draw the title strip as eight separate empty bordered cells instead of A1:H1 merged.
    That produces eight editable inputs in one row — remove by merging into one non-editable cell (colspan max_cols).
    """
    if not rows or max_cols < 2:
        return
    cells = rows[0]['cells']
    if len(cells) != max_cols:
        return
    nonskip = [c for c in cells if not c.get('skip')]
    if len(nonskip) != max_cols:
        return
    if not all(c.get('has_border') for c in nonskip):
        return
    texts = [_clean_text(c.get('text', '')) for c in nonskip]
    nonempty_ix = [i for i, t in enumerate(texts) if t]
    if len(nonempty_ix) > 1:
        return  # real multi-cell text row (e.g. column headers)
    title_text = texts[nonempty_ix[0]] if nonempty_ix else ''
    rnum = nonskip[0]['r']
    merged = {
        'skip': False,
        'r': rnum,
        'c': 1,
        'key': nonskip[0]['key'],
        'text': title_text,
        'has_border': True,
        'editable': False,
        'rowspan': 1,
        'colspan': max_cols,
    }
    rows[0]['cells'] = [merged] + [{'skip': True, 'c': i} for i in range(2, max_cols + 1)]
    drop = {c['key'] for c in nonskip}
    editable_keys[:] = [k for k in editable_keys if k not in drop]


def _strip_editable_from_project_seminar_bands(rows: list, editable_keys: list) -> None:
    """
    Title and column-header bands must never render as <input> — Excel often leaves
    bordered empty cells in those rows that our grid marks editable (e.g. 8 ghost boxes
    in the black header row). Strip editability using row_kind from annotation.
    """
    drop = set()
    for row in rows:
        rk = (row.get('row_kind') or '').strip()
        if rk not in ('title', 'colhead', 'footer'):
            continue
        for c in row.get('cells') or []:
            if c.get('skip'):
                continue
            if c.get('editable'):
                drop.add(c['key'])
                c['editable'] = False
    if drop:
        editable_keys[:] = [k for k in editable_keys if k not in drop]


def _strip_uni_attempt_schedule_dates_from_rows(rows: list) -> None:
    """
    Official semester templates repeat exam attempt dates under repeated 'Uni' column headers.
    Those are schedule metadata, not marks — strip so PDF/HTML do not show fake-looking data.
    """
    date_pat = re.compile(r'^\d{2}-\d{2}-\d{4}$')
    for row in rows:
        cells = row.get('cells') or []
        dated = []
        for c in cells:
            if c.get('skip'):
                continue
            t = (c.get('text') or '').strip()
            if date_pat.match(t):
                dated.append(c)
        if len(dated) < 3:
            continue
        for c in dated:
            c['text'] = ''


def _build_sheet_grid(
    ws,
    sheet_name: str = '',
    sheet_key: str = '',
    max_cols_cap: int | None = None,
):
    max_rows = min(ws.max_row, 220)
    scan_cap = min(ws.max_column, 64)
    # Merged ranges: for HTML rendering we want only the top-left cell,
    # and we use colspan/rowspan so the box looks like Excel.
    merged_top_left = {}
    merged_skip = set()
    for rng in ws.merged_cells.ranges:
        min_row, min_col, max_row, max_col = rng.min_row, rng.min_col, rng.max_row, rng.max_col
        rspan = (max_row - min_row) + 1
        cspan = (max_col - min_col) + 1
        merged_top_left[(min_row, min_col)] = (rspan, cspan)
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if r == min_row and c == min_col:
                    continue
                merged_skip.add((r, c))

    logical_max = _sheet_logical_max_col(ws, merged_top_left, merged_skip, max_rows, scan_cap)
    # Wide marksheets (semester grids) need >20 columns; cap to avoid runaway print areas.
    max_cols = min(ws.max_column, 52)
    if logical_max > 0:
        max_cols = min(max_cols, logical_max)
    soft_sem = _semester_marksheet_soft_column_cap(sheet_name, sheet_key)
    if soft_sem is not None and max_cols_cap is None:
        max_cols = min(max_cols, soft_sem)
    if max_cols_cap is not None:
        # Fixed-width sheets (e.g. Project & Seminar A–H): always use exactly that many columns.
        max_cols = max_cols_cap

    rows = []
    editable_keys = []
    srno_row_map = {}
    for r in range(1, max_rows + 1):
        row_has_any = False
        a = _clean_text(ws.cell(r, 1).value)
        b = _clean_text(ws.cell(r, 2).value)
        cells = []
        # Determine borders presence per cell for better "real input box" detection.
        for c in range(1, max_cols + 1):
            if (r, c) in merged_skip:
                cells.append({'skip': True, 'c': c})
                continue
            cv = ws.cell(r, c).value
            txt = _clean_text(cv)
            row_has_any = row_has_any or bool(txt)
            key = f'R{r}C{c}'
            bd = ws.cell(r, c).border
            # openpyxl stores side styles like bd.left.style, bd.right.style, etc.
            has_border = any(
                s for s in (bd.left.style, bd.right.style, bd.top.style, bd.bottom.style) if s not in (None, '', 'None')
            )

            rspan = None
            cspan = None
            if (r, c) in merged_top_left:
                rspan, cspan = merged_top_left[(r, c)]
            eff_cspan = int(cspan or 1)
            # Merged title rows often span the print area (e.g. A1:O1); HTML colspan must not exceed rendered columns.
            eff_cspan = min(eff_cspan, max_cols - c + 1)
            if eff_cspan < 1:
                eff_cspan = 1
            cells.append(
                {
                    'skip': False,
                    'r': r,
                    'c': c,
                    'key': key,
                    'text': txt,
                    'has_border': has_border,
                    'rowspan': rspan or 1,
                    'colspan': eff_cspan,
                }
            )
        # Continuation rows under vertical merges often have empty A/B in openpyxl; still part of the grid if any bordered input cell exists.
        row_ctx = bool(a or b)
        if not row_ctx:
            for cell in cells:
                if cell.get('skip'):
                    continue
                t = (cell.get('text') or '').strip()
                if cell.get('has_border') and (
                    _template_cell_treats_as_empty_for_editable(t) or _looks_like_editable_placeholder(t, cell['c'])
                ):
                    row_ctx = True
                    break
        for cell in cells:
            if cell.get('skip'):
                continue
            txt = cell.get('text') or ''
            editable = row_ctx and cell['has_border'] and (
                _template_cell_treats_as_empty_for_editable(txt) or _looks_like_editable_placeholder(txt, cell['c'])
            )
            cell['editable'] = editable
            if editable:
                editable_keys.append(cell['key'])

        if not any(not c.get('skip') for c in cells):
            continue
        if row_has_any or row_ctx:
            # Sr No mapping for phone-call pages (column A)
            a_val = ws.cell(r, 1).value
            try:
                if a_val is not None and str(a_val).strip() != '':
                    srno_int = int(float(a_val))
                    if srno_int >= 1:
                        srno_row_map[srno_int] = r
            except Exception:
                pass
            rows.append({'r': r, 'cells': cells})
    return rows, editable_keys, srno_row_map


def _normalize_personal_sheet_continuation_rows(rows: list) -> None:
    """
    Fold Excel continuation rows into the previous Sr.|Label|Value row.

    Some PERSONAL INFO cells merge Sr./answer across two Excel rows while the next row only
    adds option text in column B (or B plus a static hint in C). The grid builder still emits
    a separate row with one or two cells, which breaks the portal's fixed 3-column table.
    """
    i = 0
    while i < len(rows):
        row = rows[i]
        vis = [c for c in row.get('cells') or [] if not c.get('skip')]
        if i > 0 and len(vis) == 1 and int(vis[0].get('c') or 0) == 2:
            prev = rows[i - 1]
            prev_vis = [c for c in prev.get('cells') or [] if not c.get('skip')]
            lab_prev = next((c for c in prev_vis if int(c.get('c') or 0) == 2), None)
            if lab_prev is None:
                i += 1
                continue
            add = _clean_text(vis[0].get('text', ''))
            base = _clean_text(lab_prev.get('text', ''))
            lab_prev['text'] = f'{base}\n{add}'.strip() if base else add
            for c in prev_vis:
                cc = int(c.get('c') or 0)
                if cc in (1, 3) and int(c.get('rowspan') or 1) > 1:
                    c['rowspan'] = 1
            rows.pop(i)
            continue
        if (
            i > 0
            and len(vis) == 2
            and int(vis[0].get('c') or 0) == 2
            and int(vis[1].get('c') or 0) == 3
            and not vis[1].get('editable')
        ):
            prev = rows[i - 1]
            prev_vis = [c for c in prev.get('cells') or [] if not c.get('skip')]
            lab_prev = next((c for c in prev_vis if int(c.get('c') or 0) == 2), None)
            if lab_prev is None:
                i += 1
                continue
            add_l = _clean_text(vis[0].get('text', ''))
            add_c = _clean_text(vis[1].get('text', ''))
            base = _clean_text(lab_prev.get('text', ''))
            chunk = f'{add_l}\n{add_c}'.strip() if add_l and add_c else (add_l or add_c)
            lab_prev['text'] = f'{base}\n{chunk}'.strip() if base else chunk
            for c in prev_vis:
                cc = int(c.get('c') or 0)
                if cc in (1, 3) and int(c.get('rowspan') or 1) > 1:
                    c['rowspan'] = 1
            rows.pop(i)
            continue
        i += 1


# Bump when grid extraction changes so @lru_cache does not serve stale section shapes.
SIF_SECTIONS_CACHE_REVISION = 20

_SIF_FORM_TITLE_FALLBACK = (
    "Student's Information Form ( L J I E T - Regular / D2D Batch- 20__ - 20__ )"
)


def normalize_sif_form_title(text: str) -> str:
    """Normalize workbook title line (apostrophe, Regular/D2D spacing, batch placeholders)."""
    t = re.sub(r'\s+', ' ', (text or '').strip())
    if not t:
        return _SIF_FORM_TITLE_FALLBACK
    t = re.sub(
        r"Student['\u2019\u2018\u0092\uFFFD]?\s*s\s+Information",
        "Student's Information",
        t,
        count=1,
        flags=re.IGNORECASE,
    )
    t = re.sub(r'Regular\s*/\s*D2D', 'Regular / D2D', t, flags=re.IGNORECASE)
    t = re.sub(
        r'Regular / D2D Batch\s+20__\s*-\s*20__',
        'Regular / D2D Batch- 20__ - 20__',
        t,
        flags=re.IGNORECASE,
    )
    t = re.sub(
        r'L J I E T - 20__ Batch',
        'L J I E T - Regular / D2D Batch- 20__ - 20__',
        t,
        flags=re.IGNORECASE,
    )
    return t.strip()


def apply_batch_year_to_sif_form_title(title: str, batch_year: str = '') -> str:
    """Fill ``20__`` placeholders in the SIF masthead title from admission batch year."""
    t = normalize_sif_form_title(title)
    year = re.sub(r'[^0-9]', '', (batch_year or '').strip())[:4]
    if not year:
        return t
    if 'L J I E T - 20__ Batch' in t:
        return t.replace('L J I E T - 20__ Batch', f'L J I E T - {year} Batch')
    if '20__' in t:
        return t.replace('20__', year)
    return t


@lru_cache(maxsize=4)
def _sif_workbook_form_title_raw_cached(_cache_revision: int, _workbook_stamp: str) -> str:
    path = _workbook_path()
    if not path.exists():
        return ''
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        return _clean_text(ws.cell(1, 1).value)
    finally:
        wb.close()


def get_sif_workbook_form_title_template() -> str:
    """Title template from Excel row 1 (Personal Info 1), with ``20__`` placeholders."""
    raw = _sif_workbook_form_title_raw_cached(
        SIF_SECTIONS_CACHE_REVISION,
        _workbook_cache_stamp(),
    )
    return normalize_sif_form_title(raw) if raw else _SIF_FORM_TITLE_FALLBACK


def build_admission_sif_form_title(
    *,
    start_year: str = '',
    end_year: str = '',
    admission_type: str = 'regular',
) -> str:
    """Build SIF masthead title with Regular or D2D batch and start/end years."""
    start = re.sub(r'[^0-9]', '', (start_year or '').strip())[:4] or '20__'
    end = re.sub(r'[^0-9]', '', (end_year or '').strip())[:4] or '20__'
    at = (admission_type or 'regular').strip().lower()
    batch_label = 'D2D Batch' if at == 'd2d' else 'Regular Batch'
    return f"Student's Information Form ( L J I E T - {batch_label}- {start} - {end} )"


def split_admission_sif_form_title(title: str) -> tuple[str, str]:
    """Return (main line, batch line) for two-line masthead display."""
    t = (title or '').strip()
    main = "Student's Information Form"
    if t.startswith(main):
        tail = t[len(main):].strip()
        return main, tail
    return t, ''


def admission_form_title_for_batch_year(batch_year: str = '') -> str:
    """Backward-compatible wrapper when only a single year is known."""
    year = re.sub(r'[^0-9]', '', (batch_year or '').strip())[:4]
    return build_admission_sif_form_title(start_year=year, end_year=year, admission_type='regular')


def build_sif_fees_data_section() -> dict:
    """
    Eight-semester fee payment matrix (portal + PDF). Same 8-column band layout as
    placement / project-seminar sheets; stored under ``StudentSifRecord`` key
    ``SIF_FEES_DATA_SECTION_KEY``.
    """
    mc = SIF_FEES_DATA_MAX_COLS
    headers = (
        'Sem',
        'Payment Mode\n( ONLINE / OFFLINE )',
        'Amount of Payment',
        'ACCOUNT HOLDER NAME',
        'UPI / Net Banking / NEFT / RTGS / OTHER / IMPS',
        'Bank Name',
        'Transaction ID / Ref. No',
        'DATE OF PAYMENT',
    )
    field_suffixes = (
        'payment_mode',
        'amount',
        'account_holder',
        'upi_bank_channel',
        'bank_name',
        'transaction_ref',
        'payment_date',
    )
    editable_keys: list[str] = []
    rows: list[dict] = []
    rnum = 1

    rows.append(
        {
            'r': rnum,
            'cells': [
                {
                    'skip': False,
                    'r': rnum,
                    'c': 1,
                    'key': 'fees_title',
                    'text': 'Fees data',
                    'has_border': True,
                    'editable': False,
                    'rowspan': 1,
                    'colspan': mc,
                },
                *({'skip': True, 'c': c} for c in range(2, mc + 1)),
            ],
        }
    )
    rnum += 1

    rows.append(
        {
            'r': rnum,
            'cells': [
                {
                    'skip': False,
                    'r': rnum,
                    'c': ci,
                    'key': f'fees_hdr_{ci}',
                    'text': txt,
                    'has_border': True,
                    'editable': False,
                    'rowspan': 1,
                    'colspan': 1,
                }
                for ci, txt in enumerate(headers, start=1)
            ],
        }
    )
    rnum += 1

    for sem in range(1, 9):
        cells: list[dict] = [
            {
                'skip': False,
                'r': rnum,
                'c': 1,
                'key': f'fees_sem{sem}_rowlabel',
                'text': f'Sem {sem}',
                'has_border': True,
                'editable': False,
                'rowspan': 1,
                'colspan': 1,
            }
        ]
        for col_i, sfx in enumerate(field_suffixes, start=2):
            fk = f'fees_sem{sem}_{sfx}'
            editable_keys.append(fk)
            cells.append(
                {
                    'skip': False,
                    'r': rnum,
                    'c': col_i,
                    'key': fk,
                    'text': '',
                    'has_border': True,
                    'editable': True,
                    'rowspan': 1,
                    'colspan': 1,
                }
            )
        rows.append({'r': rnum, 'cells': cells})
        rnum += 1

    rows.append(
        {
            'r': rnum,
            'cells': [
                {
                    'skip': False,
                    'r': rnum,
                    'c': 1,
                    'key': 'fees_footer',
                    'text': 'Page 1',
                    'has_border': True,
                    'editable': False,
                    'rowspan': 1,
                    'colspan': mc,
                },
                *({'skip': True, 'c': c} for c in range(2, mc + 1)),
            ],
        }
    )

    _annotate_project_seminar_row_kinds(rows)
    _strip_editable_from_project_seminar_bands(rows, editable_keys)

    return {
        'key': SIF_FEES_DATA_SECTION_KEY,
        'label': 'Fees data',
        'sheet_names': [],
        'sheet_indexes': [],
        'rows': rows,
        'editable_keys': editable_keys,
        'srno_row_map': {},
    }


@lru_cache(maxsize=4)
def _load_sif_sections_cached(_cache_revision: int, _workbook_stamp: str):
    path = _workbook_path()
    if not path.exists():
        return []
    wb = load_workbook(path, data_only=True)
    out = []
    for idx, sheet_name in enumerate(wb.sheetnames):
        ws = wb[sheet_name]
        sheet_key = _sheet_key(sheet_name, idx)
        cols_cap = sif_sheet_column_cap(sheet_name, sheet_key)
        rows, editable_keys, srno_row_map = _build_sheet_grid(
            ws, sheet_name=sheet_name, sheet_key=sheet_key, max_cols_cap=cols_cap
        )
        if not rows:
            continue
        if _sheet_is_semester_marksheet(sheet_name, sheet_key):
            _strip_uni_attempt_schedule_dates_from_rows(rows)
        if sheet_key in SIF_WIDE_FIELD_LAYOUT_KEYS_PERSONAL:
            _normalize_personal_sheet_continuation_rows(rows)
        if sheet_key == SIF_WIDE_FIELD_LAYOUT_KEY_MENTOR:
            _apply_mentor_details_grid_fixes(rows, editable_keys)
        if cols_cap:
            _collapse_project_seminar_fragment_title_row(rows, editable_keys, cols_cap)
            _annotate_project_seminar_row_kinds(rows)
            _strip_editable_from_project_seminar_bands(rows, editable_keys)
            _clamp_project_seminar_colspans(rows, cols_cap)
            _clip_project_seminar_cell_lists(rows, editable_keys, cols_cap)
        elif _section_key_looks_home_visit_or_ptm(sheet_key):
            # Home Visit / PTM: same band detection (title / colhead / footer) so the
            # PDF + on-screen view can render them as a stretched landscape form.
            _annotate_project_seminar_row_kinds(rows)
            _strip_editable_from_project_seminar_bands(rows, editable_keys)
        elif sheet_key in sif_phone_pdf_merge_keys_flat():
            # Phone Call sheets (less attendance / poor result / other reasons):
            # annotate title / colhead / footer rows so the PDF chunks built by
            # build_sif_pdf_sections_with_phone_merge can render the same
            # full-page handwriting-form bands as Home Visit / PTM.
            _annotate_project_seminar_row_kinds(rows)
            _strip_editable_from_project_seminar_bands(rows, editable_keys)
        elif _section_key_uses_pdf_form_fit(sheet_key):
            # MOOC / Apology / Assurance / Hostel etc. — annotate the title /
            # column-header / footer bands so the PDF can render them as a
            # full-page landscape handwriting form (white colhead + tall rows).
            _annotate_project_seminar_row_kinds(rows)
            _strip_editable_from_project_seminar_bands(rows, editable_keys)
        out.append(
            {
                'key': sheet_key,
                'label': sheet_name,
                'sheet_names': [sheet_name],
                'sheet_indexes': [idx],
                'rows': rows,
                'editable_keys': editable_keys,
                'srno_row_map': srno_row_map,
            }
        )
    if out:
        if not any(s.get('key') == SIF_FEES_DATA_SECTION_KEY for s in out):
            out.append(build_sif_fees_data_section())
    return out


def load_sif_sections(_cache_revision: int = SIF_SECTIONS_CACHE_REVISION):
    return _load_sif_sections_cached(_cache_revision, _workbook_cache_stamp())


def portal_sif_section_count() -> int:
    """
    Portal section count for list badges.

    Uses a cheap read_only sheet-name pass (not full grid parse). Shared across
    workers via Django FileBasedCache so mentee list pages stay fast on PA.
    """
    from django.core.cache import cache

    stamp = _workbook_cache_stamp()
    key = f'sif_portal_sec_count:v2:r{SIF_SECTIONS_CACHE_REVISION}:{stamp}'
    cached = cache.get(key)
    if cached is not None:
        try:
            return int(cached)
        except (TypeError, ValueError):
            pass

    path = _workbook_path()
    if not path.exists():
        cache.set(key, 0, timeout=60 * 60)
        return 0
    wb = load_workbook(path, read_only=True, keep_links=False)
    try:
        names = list(wb.sheetnames)
    finally:
        wb.close()
    n = 0
    for name in names:
        lab = re.sub(r'\s+', ' ', (name or '').strip())
        if lab not in _SIF_PORTAL_EXCLUDED_NORMALIZED:
            n += 1
    # Synthetic fees section is appended when workbook has any sheets (see loader).
    if n:
        n += 1
    cache.set(key, n, timeout=60 * 60 * 24)
    return n


# First five SIF workbook sheets: wide label + full-width inputs (not marksheet / phone / poor-result grids).
SIF_WIDE_FIELD_LAYOUT_KEYS_PERSONAL = frozenset(
    {
        '1_personal_info1_l',
        '2_personal_info2_r',
        '3_personal_info3_l',
        '4_personal_info4_r',
    }
)
SIF_WIDE_FIELD_LAYOUT_KEY_MENTOR = '5_5_mentor_details_u'
MENTOR_TELEPHONIC_DATE_COL_LABEL = 'Date (DD-MM-YYYY)'
# Top-left header corner on page 5 — blank bordered cell, must not accept input.
MENTOR_NON_EDITABLE_CELL_KEYS = frozenset({'R2C1'})


def _apply_mentor_details_grid_fixes(rows: list, editable_keys: list) -> None:
    """Page 5 mentor sheet: relabel Date column; lock non-data cells (web, print, PDF, faculty SIF)."""
    drop: set[str] = set()
    for row in rows:
        for cell in row.get('cells', []):
            if cell.get('skip'):
                continue
            key = cell.get('key') or ''
            if _clean_text(cell.get('text', '')) == 'Date':
                cell['text'] = MENTOR_TELEPHONIC_DATE_COL_LABEL
            if key in MENTOR_NON_EDITABLE_CELL_KEYS and cell.get('editable'):
                cell['editable'] = False
                drop.add(key)
    if drop:
        editable_keys[:] = [k for k in editable_keys if k not in drop]


# Semester result option grids (SPI/CPI etc.) — allow horizontal scroll so right columns stay reachable.
SIF_SEM_OPTION_KEYS = frozenset(
    {
        '6_6_sem_1_2_option1',
        '7_6_sem_1_2_option_2',
    }
)

# Legacy explicit list (all such keys also match `phone_call` in sif_section_field_layout_preset).
SIF_PHONE_LESS_WIDE_KEYS = frozenset(
    {
        '28_23_phone_call_for_less_attd6_u',
        '29_24_phone_call_for_less_attd_d',
        '30_25_phone_call_for_less_attd_u',
    }
)

# Workbook order: used for Sr→row resolution (first sheet wins on duplicate Sr, e.g. 72 on 29 vs 30).
SIF_PHONE_LESS_ATTENDANCE_KEYS = (
    '23_18_phone_call_for_less_attd1_d',
    '24_19_phone_call_for_less_attd2_u',
    '25_20_phone_call_for_less_attd3_d',
    '26_21_phone_call_for_less_attd4_u',
    '27_22_phone_call_for_less_attd5_d',
    '28_23_phone_call_for_less_attd6_u',
    '29_24_phone_call_for_less_attd_d',
    '30_25_phone_call_for_less_attd_u',
)
SIF_PHONE_POOR_RESULT_KEYS = (
    '31_26_phone_call_for_poor_d',
    '32_27_phone_call_for_poor_rslt3_u',
    '33_28_phone_call_for_poor_rslt2_d',
    '34_29_phone_call_for_poor_rslt4_u',
)
SIF_PHONE_OTHER_REASON_KEYS = ('35_30_phone_call1_d',)

SIF_PHONE_PDF_MERGE_ORDER: tuple[tuple[str, tuple[str, ...], str], ...] = (
    ('less', SIF_PHONE_LESS_ATTENDANCE_KEYS, 'Phone calls for less attendance'),
    ('poor', SIF_PHONE_POOR_RESULT_KEYS, 'Phone calls for poor results'),
    ('other', SIF_PHONE_OTHER_REASON_KEYS, 'Phone call for other reasons'),
)

# Phone-call PDF: always print a fixed number of blank-form pages per category so
# the printed/downloaded SIF is a usable handwriting template even with no data.
# Each page holds SIF_PHONE_PDF_ENTRIES_PER_PAGE Sr.No slots; missing slots are
# rendered as empty rows. Slots that have data (across any of the source
# workbook sheets for the slug) are filled in.
SIF_PHONE_PDF_ENTRIES_PER_PAGE = 10
SIF_PHONE_PDF_PAGE_COUNT_BY_SLUG: dict[str, int] = {
    'less': 5,
    'poor': 3,
    'other': 2,
}

# Faculty SIF UI: one navigator card per group instead of one per workbook sheet.
SIF_MERGE_PHONE_KEY_LESS = '_sif_merge_phone_less'
SIF_MERGE_PHONE_KEY_POOR = '_sif_merge_phone_poor'
SIF_MERGE_PHONE_KEY_OTHER = '_sif_merge_phone_other'

SIF_PHONE_MERGE_UI_ORDER: tuple[tuple[str, str, tuple[str, ...], str], ...] = (
    (SIF_MERGE_PHONE_KEY_LESS, 'less', SIF_PHONE_LESS_ATTENDANCE_KEYS, 'Phone calls for less attendance'),
    (SIF_MERGE_PHONE_KEY_POOR, 'poor', SIF_PHONE_POOR_RESULT_KEYS, 'Phone calls for poor results'),
    (SIF_MERGE_PHONE_KEY_OTHER, 'other', SIF_PHONE_OTHER_REASON_KEYS, 'Phone call for other reasons'),
)

SIF_PHONE_MERGE_UI_KEYS: frozenset[str] = frozenset(m[0] for m in SIF_PHONE_MERGE_UI_ORDER)


def sif_phone_merge_ui_key_for_workbook_key(section_key: str) -> str | None:
    for merge_key, _slug, keys, _label in SIF_PHONE_MERGE_UI_ORDER:
        if section_key in keys:
            return merge_key
    return None


def sif_phone_merge_ui_meta(merge_key: str) -> tuple[str, tuple[str, ...], str] | None:
    """Return (slug, workbook_keys, label) for a merge navigator key."""
    for merge_key_def, slug, keys, label in SIF_PHONE_MERGE_UI_ORDER:
        if merge_key_def == merge_key:
            return slug, keys, label
    return None


def _sif_phone_workbook_ordered_slots(sec_by_key: dict, keys: tuple[str, ...]) -> list[tuple[str, int]]:
    """Flatten workbook phone sheets into one list: workbook order × Sr.No order.

    Each tab repeats Sr.No 1…10 — we DO NOT collapse by Sr.No (that broke global
    slot 11+ and hid rows 11–80 in the portal / PDF).
    """
    slots: list[tuple[str, int]] = []
    for k in keys:
        sec = sec_by_key.get(k)
        if not sec:
            continue
        srm = sec.get('srno_row_map') or {}
        for sr_raw in sorted(srm.keys(), key=lambda x: int(float(x))):
            slots.append((k, int(srm[sr_raw])))
    return slots


def _sif_stamp_phone_row_global_sr(row: dict, global_sr: int) -> None:
    """Force column A (Sr.No) to the global 1-based index across the merged phone group."""
    for c in row.get('cells') or []:
        if c.get('skip'):
            continue
        try:
            col = int(c.get('c') or 0)
        except (TypeError, ValueError):
            col = 0
        if col == 1:
            c['text'] = str(global_sr)
            if c.get('editable'):
                c['value'] = str(global_sr)
            break


def _sif_phone_ui_patch_group_title_row(title_row: dict, slug: str) -> None:
    if slug == 'other':
        _sif_phone_pdf_patch_other_title(title_row)
        return
    text = (
        'Phone calls for less attendance'
        if slug == 'less'
        else 'Phone calls for poor results'
        if slug == 'poor'
        else ''
    )
    if not text:
        return
    for c in title_row.get('cells') or []:
        if c.get('skip'):
            continue
        c['text'] = text
        if c.get('editable'):
            c['editable'] = False
        c['value'] = ''
        return


def build_sif_merged_phone_ui_rows(
    slug: str,
    sec_by_key: dict[str, dict],
    payload_by_key: dict[str, dict],
) -> tuple[list[dict], list[str], str]:
    """
    One combined table for editing: canonical title + header, then every Sr data row in order.
    Editable cells use ``form_name`` = ``{workbook_section_key}|{R#C#}`` for POST routing.
    """
    keys = _sif_phone_pdf_keys_for_slug(slug)
    label = ''
    for _mk, sl, _ks, lab in SIF_PHONE_MERGE_UI_ORDER:
        if sl == slug:
            label = lab
            break
    if not keys or keys[0] not in sec_by_key:
        return [], [], label or slug
    canonical = sec_by_key[keys[0]]
    ordered_slots = _sif_phone_workbook_ordered_slots(sec_by_key, keys)

    shell = build_sif_view_rows_for_section(canonical, {})
    if len(shell) < 2:
        return [], [], label

    title_row = copy.deepcopy(shell[0])
    _sif_phone_ui_patch_group_title_row(title_row, slug)
    header_row = copy.deepcopy(shell[1])
    out_rows: list[dict] = [title_row, header_row]
    composite_editable_keys: list[str] = []

    rows_cache: dict[str, list[dict]] = {}

    def view_rows(sk: str) -> list[dict]:
        if sk not in rows_cache:
            rows_cache[sk] = build_sif_view_rows_for_section(
                sec_by_key[sk], dict(payload_by_key.get(sk) or {})
            )
        return rows_cache[sk]

    for gi, (sk, er) in enumerate(ordered_slots, start=1):
        row_template = next((r for r in view_rows(sk) if int(r['r']) == int(er)), None)
        if not row_template:
            continue
        row = copy.deepcopy(row_template)
        _sif_stamp_phone_row_global_sr(row, gi)
        for c in row.get('cells') or []:
            if c.get('skip'):
                continue
            if c.get('editable'):
                c['form_name'] = f'{sk}|{c["key"]}'
                composite_editable_keys.append(c['form_name'])
        out_rows.append(row)

    if len(shell) > 2:
        footer_row = copy.deepcopy(shell[-1])
        _sif_phone_pdf_patch_footer(footer_row, 1, 1)
        out_rows.append(footer_row)

    return out_rows, composite_editable_keys, label


def sif_phone_pdf_merge_keys_flat() -> frozenset[str]:
    return frozenset(k for _, keys, _ in SIF_PHONE_PDF_MERGE_ORDER for k in keys)


def sif_phone_pdf_merge_group_for_key(section_key: str) -> tuple[str, str] | None:
    for slug, keys, label in SIF_PHONE_PDF_MERGE_ORDER:
        if section_key in keys:
            return slug, label
    return None


def _sif_phone_pdf_keys_for_slug(slug: str) -> tuple[str, ...]:
    for s, keys, _ in SIF_PHONE_PDF_MERGE_ORDER:
        if s == slug:
            return keys
    return ()


def _sif_phone_data_row_has_values(row: dict) -> bool:
    for c in row.get('cells') or []:
        if c.get('skip'):
            continue
        if c.get('editable') and not sif_cell_value_is_blank(c.get('value')):
            return True
    return False


def _sif_phone_pdf_patch_other_title(title_row: dict) -> None:
    for c in title_row.get('cells') or []:
        if c.get('skip'):
            continue
        c['text'] = 'Phone call for other reasons'
        if c.get('editable'):
            c['editable'] = False
        c['value'] = ''
        return


def _sif_phone_pdf_patch_footer(footer_row: dict, page: int, total: int) -> None:
    for c in footer_row.get('cells') or []:
        if c.get('skip'):
            continue
        raw = (c.get('text') or '').strip()
        if not raw:
            continue
        base = re.sub(r'(?i)\s+page\s*\d+\s*$', '', raw).strip()
        if not base:
            base = raw
        c['text'] = f'{base} · Page {page} of {total}'
        return


def _sif_phone_blank_data_row(canonical_data_template: dict, slot_sr: int) -> dict:
    """Clone the canonical data-row template and stamp it as a blank Sr.No slot.

    Used to pad phone-call PDF pages so every category prints a fixed number of
    handwriting-form pages even when no data has been entered yet.
    """
    blank = copy.deepcopy(canonical_data_template)
    sr_set = False
    for c in blank.get('cells') or []:
        if c.get('skip'):
            continue
        try:
            col = int(c.get('c'))
        except (TypeError, ValueError):
            col = 0
        if not sr_set and col == 1:
            c['text'] = str(slot_sr)
            c['value'] = ''
            c['editable'] = False
            sr_set = True
            continue
        if c.get('editable'):
            c['value'] = ''
        elif col != 1:
            c['text'] = ''
    return blank


def _sif_phone_pdf_merge_chunks(
    slug: str,
    sec_by_key: dict[str, dict],
    payload_by_key: dict[str, dict],
    entries_per_page: int,
    *,
    force_total_pages: int | None = None,
) -> list[tuple[list[dict], int, int]]:
    """Build the printable phone-call PDF chunks for a slug.

    When ``force_total_pages`` is given, exactly that many pages are produced
    (each of size ``entries_per_page``) regardless of how many Sr.No slots
    actually have data — missing slots become blank handwriting rows. This
    ensures the printed/downloaded SIF always carries the configured number of
    Phone Call pages (5 for less-attd, 3 for poor result, 2 for other reasons).

    When ``force_total_pages`` is None we fall back to the legacy "skip empty"
    behaviour (only filled rows produce pages).
    """
    keys = _sif_phone_pdf_keys_for_slug(slug)
    if not keys or keys[0] not in sec_by_key:
        return []
    canonical = sec_by_key[keys[0]]
    ordered_slots = _sif_phone_workbook_ordered_slots(sec_by_key, keys)

    rows_cache: dict[str, list[dict]] = {}

    def view_rows(sk: str) -> list[dict]:
        if sk not in rows_cache:
            rows_cache[sk] = build_sif_view_rows_for_section(
                sec_by_key[sk], dict(payload_by_key.get(sk) or {})
            )
        return rows_cache[sk]

    n = max(1, int(entries_per_page))
    shell = build_sif_view_rows_for_section(canonical, {})
    if len(shell) < 3:
        return []

    canonical_data_template: dict | None = None
    for r in shell:
        if (r.get('row_kind') or '').strip():
            continue
        cells = [c for c in (r.get('cells') or []) if not c.get('skip')]
        if cells:
            canonical_data_template = r
            break

    if force_total_pages is None:
        filled_rows: list[dict] = []
        for gi, (sk, er) in enumerate(ordered_slots, start=1):
            all_rows = view_rows(sk)
            row = next((r for r in all_rows if int(r['r']) == int(er)), None)
            if not row:
                continue
            if not _sif_phone_data_row_has_values(row):
                continue
            stamped = copy.deepcopy(row)
            _sif_stamp_phone_row_global_sr(stamped, gi)
            filled_rows.append(stamped)
        if not filled_rows:
            return []
        total_pages = (len(filled_rows) + n - 1) // n
        slots = filled_rows
    else:
        total_pages = max(1, int(force_total_pages))
        target_total = total_pages * n
        slots = []
        for slot_sr in range(1, target_total + 1):
            row: dict | None = None
            idx = slot_sr - 1
            if idx < len(ordered_slots):
                sk, er = ordered_slots[idx]
                all_rows = view_rows(sk)
                row = next((r for r in all_rows if int(r['r']) == int(er)), None)
            if row is not None:
                stamped = copy.deepcopy(row)
                _sif_stamp_phone_row_global_sr(stamped, slot_sr)
                slots.append(stamped)
            elif canonical_data_template is not None:
                slots.append(_sif_phone_blank_data_row(canonical_data_template, slot_sr))

    out: list[tuple[list[dict], int, int]] = []
    for pi in range(total_pages):
        chunk_data = slots[pi * n : (pi + 1) * n]
        title_row = copy.deepcopy(shell[0])
        if slug == 'other':
            _sif_phone_pdf_patch_other_title(title_row)
        header_row = copy.deepcopy(shell[1])
        footer_row = copy.deepcopy(shell[-1])
        _sif_phone_pdf_patch_footer(footer_row, pi + 1, total_pages)
        chunk_rows = [title_row, header_row, *chunk_data, footer_row]
        out.append((chunk_rows, pi + 1, total_pages))
    return out


def build_sif_pdf_sections_with_phone_merge(
    sections: list[dict],
    payload_by_key: dict[str, dict],
    *,
    phone_entries_per_page: int = 10,
    omit_section_keys: frozenset[str] | None = None,
    starting_block_index: int = 0,
) -> list[dict]:
    """
    Build the list of PDF blocks (one block = one printed section / page group).
    Phone-call workbook tabs (less attendance, poor results, other) are merged into as many
    landscape pages as needed (up to ``phone_entries_per_page`` rows per page); sheets with
    no filled rows are omitted entirely.

    ``omit_section_keys``: skip these workbook sheets (rendered separately, e.g. admission-format first five).
    ``starting_block_index``: zero-based offset so remaining sections continue numbering (e.g. 5 → first tail block is 6).
    """
    sec_by_key = {s['key']: s for s in sections}
    merge_flat = sif_phone_pdf_merge_keys_flat()
    processed_slugs: set[str] = set()
    out: list[dict] = []
    block_index = int(starting_block_index)
    omit = omit_section_keys or frozenset()

    for sec in sections:
        key = sec['key']
        if key in omit:
            continue
        meta = sif_phone_pdf_merge_group_for_key(key)
        if meta:
            slug, base_label = meta
            if slug in processed_slugs:
                continue
            processed_slugs.add(slug)
            target_pages = SIF_PHONE_PDF_PAGE_COUNT_BY_SLUG.get(slug)
            chunks = _sif_phone_pdf_merge_chunks(
                slug,
                sec_by_key,
                payload_by_key,
                phone_entries_per_page,
                force_total_pages=target_pages,
            )
            # PDF-only override: render the phone-call merge pages with the
            # same full-page-landscape "handwriting form" styling as Home
            # Visit / PTM (preset `phone_call_form` reuses that look).
            preset = 'phone_call_form'
            dense = False
            fixed = True
            for chunk_rows, page_i, page_tot in chunks:
                block_index += 1
                data_row_count = sum(
                    1 for r in chunk_rows if not (r.get('row_kind') or '').strip()
                )
                pdf_hv_data_filler_html = _sif_form_data_filler_html(
                    chunk_rows, data_row_count, preset_kind='phone_call'
                )
                out.append(
                    {
                        'key': f'_phone_merge_{slug}_{page_i}',
                        'label': f'{base_label} (part {page_i} of {page_tot})',
                        'index': block_index,
                        'rows': chunk_rows,
                        'sif_layout_preset': preset,
                        'pdf_dense': dense,
                        'pdf_table_fixed_grid': fixed,
                        'pdf_data_row_count': data_row_count,
                        'pdf_hv_data_filler_html': pdf_hv_data_filler_html,
                        'pdf_phone_slug': slug,
                    }
                )
            continue

        if key in merge_flat:
            continue

        block_index += 1
        payload = dict(payload_by_key.get(key) or {})
        rows = build_sif_view_rows_for_section(sec, payload)
        pdf_cap = sif_fixed_grid_max_cols(key)
        if pdf_cap is not None:
            apply_fixed_grid_pdf_export_clamp(rows, pdf_cap)
        preset = sif_section_field_layout_preset(key)
        # Hostel sheet has rowspan=2 on each Sem label with two underlying
        # input rows below it. The second input row (col-0 is a "skip"
        # continuation of the merged span) is almost always empty and just
        # eats vertical space, so the printed table only fills ~50 % of the
        # page. Collapse those continuation rows for the PDF render so the
        # eight Sem rows can stretch to fill the full landscape page; the
        # on-screen edit view keeps both rows so the user can still record
        # two hostel entries per semester if they need to.
        if 'hostel_data' in key.lower():
            rows = _collapse_merged_continuation_rows(rows)
        if _sif_pdf_truncate_band_data_rows_applies(key, preset):
            rows = _sif_pdf_truncate_band_data_rows_for_single_page(
                rows, _sif_pdf_band_max_data_rows(key)
            )
        data_row_count = sum(1 for r in rows if not (r.get('row_kind') or '').strip())
        pdf_form_fit = _section_key_uses_pdf_form_fit(key)
        pdf_hv_data_filler_html = ''
        if preset == 'home_visit_form':
            pdf_hv_data_filler_html = _sif_form_data_filler_html(
                rows, data_row_count, preset_kind='home_visit'
            )
        elif preset == 'sem_option':
            # Filler must stay tiny: a high floor × many editable cells blew past one page (3+ PDF pages).
            pdf_hv_data_filler_html = _sif_form_data_filler_html(
                rows,
                data_row_count,
                tight=True,
                preset_kind='sem_marksheet',
                allow_row_height_bump=False,
                sem_marksheet_br_floor=0,
                sem_marksheet_br_ceiling=2,
            )
        elif pdf_form_fit:
            # Excel-band handwriting pages (trimmed to six slots) shared a bug: with few
            # data rows ``tight=True`` allocates huge per-row mm budget and injects many
            # ``<br/>`` tags — rows became skyscrapers and the footer spilled to page two.
            # ``strict_interior_br`` caps filler for dense 8+ row sheets (Fees data, MOOC
            # course, placement, …) while Higher-Edu stacked grids stay stretchy.
            strict_interior_br = _sif_pdf_form_fit_strict_interior_br_applies(key, preset)
            geom_one_page = _sif_pdf_form_fit_geom_fill_one_page_applies(key, preset)
            mentor_pdf = key == SIF_WIDE_FIELD_LAYOUT_KEY_MENTOR
            pdf_hv_data_filler_html = _sif_form_data_filler_html(
                rows,
                data_row_count,
                tight=True,
                preset_kind='form_fit',
                allow_row_height_bump=(not strict_interior_br) and (not mentor_pdf) and (not geom_one_page),
                form_fit_interior_br_cap=(
                    0
                    if strict_interior_br
                    else (3 if mentor_pdf else None)
                ),
                form_fit_page_safe_mm=(171 if mentor_pdf else None),
                form_fit_geom_fill_one_page=geom_one_page,
            )
        # Form-fit sheets need to render full-width on a dedicated landscape
        # page; mark them as fixed-grid so the existing wrapper + table-layout:
        # fixed CSS applies even when the preset isn't project_seminar etc.
        pdf_table_fixed_grid = (
            preset
            in (
                'project_seminar',
                'internship_details',
                'placement_details',
                'fees_data',
                'home_visit_form',
            )
            or pdf_form_fit
        )
        out.append(
            {
                'key': key,
                'label': sec['label'],
                'index': block_index,
                'rows': rows,
                'sif_layout_preset': preset,
                'pdf_dense': sif_pdf_section_is_dense_grid(key),
                'pdf_table_fixed_grid': pdf_table_fixed_grid,
                'pdf_data_row_count': data_row_count,
                'pdf_hv_data_filler_html': pdf_hv_data_filler_html,
                'pdf_form_fit': pdf_form_fit,
            }
        )

    return out


def _sif_pdf_band_max_data_rows(section_key: str) -> int:
    """Max handwriting data rows per title/colhead/footer *band* on PDF export."""
    sk = (section_key or '').lower()
    if 'sem_7' in sk and 'sem_8' in sk:
        return SIF_PDF_PROJECT_SEM_7_8_MAX_DATA_ROWS_PER_BAND
    return SIF_PDF_SINGLE_PAGE_BAND_MAX_DATA_ROWS


def _sif_pdf_truncate_band_data_rows_applies(section_key: str, preset: str) -> bool:
    """PDF-only: cap handwriting rows at ``SIF_PDF_SINGLE_PAGE_BAND_MAX_DATA_ROWS`` (placement, internship, sem project)."""
    sk = section_key or ''
    if preset in ('internship_details', 'placement_details'):
        return True
    if preset != 'project_seminar':
        return False
    if _section_key_looks_higheredu_entrepreneurship(sk):
        return False
    return True


def _sif_pdf_form_fit_geom_fill_one_page_applies(section_key: str, preset: str) -> bool:
    """Stretch data rows to ~full landscape height without a second PDF page (Fees data, MOOC course)."""
    sk = (section_key or '').lower()
    if preset == 'fees_data':
        return True
    if preset == 'mooc_family':
        return 'mooc' in sk and 'apology' not in sk and 'assurance' not in sk
    return False


def _sif_pdf_form_fit_strict_interior_br_applies(section_key: str, preset: str) -> bool:
    """Use no row-height bump and ``<br/>`` cap 0 so dense capped grids stay on one PDF page."""
    if _sif_pdf_form_fit_geom_fill_one_page_applies(section_key, preset):
        return False
    sk = (section_key or '').lower()
    if preset in ('internship_details', 'placement_details'):
        return True
    if preset == 'project_seminar':
        if _section_key_looks_higheredu_entrepreneurship(section_key or ''):
            return False
        return True
    return False


def _pdf_data_row_has_saved_value(row: dict) -> bool:
    """True if any non-skip editable cell carries payload text (filled before PDF render)."""
    for c in row.get('cells') or []:
        if c.get('skip'):
            continue
        if (str(c.get('value') or '').strip()):
            return True
    return False


def _sif_pdf_truncate_band_data_rows_for_single_page(rows: list[dict], max_data_rows: int) -> list[dict]:
    """Keep title/colhead/footer; reshape data rows to at most ``max_data_rows`` (PDF only).

    Filled handwriting rows always stay first in sheet order so data is never dropped unless
    the sheet has more filled rows than ``max_data_rows`` (then only the lowest Sr lines are
    kept). Remaining quota is filled from blank placeholder rows immediately after filled rows,
    preserving workbook order among blanks.
    """
    if max_data_rows <= 0 or not rows:
        return rows
    out: list[dict] = []
    bucket: list[dict] = []
    for row in rows:
        rk = (row.get('row_kind') or '').strip()
        if rk in ('title', 'colhead', 'footer'):
            if bucket:
                filled = [r for r in bucket if _pdf_data_row_has_saved_value(r)]
                blank = [r for r in bucket if not _pdf_data_row_has_saved_value(r)]
                if len(filled) > max_data_rows:
                    keep = filled[:max_data_rows]
                else:
                    need = max_data_rows - len(filled)
                    keep = filled + blank[:need]
                out.extend(keep)
                bucket = []
            out.append(row)
        else:
            bucket.append(row)
    if bucket:
        filled = [r for r in bucket if _pdf_data_row_has_saved_value(r)]
        blank = [r for r in bucket if not _pdf_data_row_has_saved_value(r)]
        if len(filled) > max_data_rows:
            keep = filled[:max_data_rows]
        else:
            need = max_data_rows - len(filled)
            keep = filled + blank[:need]
        out.extend(keep)
    return out


def _collapse_merged_continuation_rows(rows: list[dict]) -> list[dict]:
    """For PDF render only: drop "continuation" rows that exist solely to
    fill out a column-0 ``rowspan=2`` merge.

    Used by the Hostel sheet, where each Sem label spans two workbook rows
    but the second row's input cells are almost always empty (they exist for
    the rare case of a student who changed hostels mid-semester). When the
    second row is dropped, the remaining row's column-0 ``rowspan`` is
    flattened to ``1`` so the table still renders correctly.

    Continuation rows that contain user-entered text are kept untouched so
    we don't lose data — only blank continuations are removed.
    """
    out: list[dict] = []
    for r in rows:
        row_kind = (r.get('row_kind') or '').strip()
        cells = r.get('cells') or []
        if not row_kind and cells and cells[0].get('skip'):
            # Continuation row of a merged column-0 cell. Drop it only if no
            # cell in this row carries user text — otherwise we'd silently
            # omit data the user typed in.
            has_data = any((c.get('text') or '').strip() for c in cells)
            if not has_data:
                continue
        if not row_kind and cells and cells[0].get('rowspan') == 2:
            # We removed (or might remove) the continuation row below this
            # one, so flatten the rowspan back to 1 to keep the grid sane.
            # Look ahead: if the next data row is a "skip" continuation
            # we're dropping, flatten now.
            cells[0] = dict(cells[0])  # don't mutate the shared dict
            cells[0]['rowspan'] = 1
            r = dict(r, cells=cells)
        out.append(r)
    return out


def _sif_form_data_filler_html(
    rows: list[dict],
    data_row_count: int,
    *,
    tight: bool = False,
    preset_kind: str = 'home_visit',
    allow_row_height_bump: bool = True,
    form_fit_interior_br_cap: int | None = None,
    form_fit_page_safe_mm: float | None = None,
    form_fit_geom_fill_one_page: bool = False,
    sem_marksheet_br_floor: int = 0,
    sem_marksheet_br_ceiling: int | None = None,
) -> str:
    """Compute <br/> filler so handwriting-form data rows fill the landscape page.

    Used by Home Visit / PTM (4–6 rows), Phone Call merge pages (10 rows),
    and (with ``tight=True``) the form-fit sections such as Project & Seminar /
    Internship / Placement / MOOC / Apology / Assurance / Hostel which have
    8–18 data rows — Project/Sem (per-semester grids), internship, and placement
    PDF output is capped to ``SIF_PDF_SINGLE_PAGE_BAND_MAX_DATA_ROWS`` handwriting
    slots (see `_sif_pdf_truncate_band_data_rows_for_single_page`). xhtml2pdf ignores CSS ``height`` on ``<td>``, so we push
    row heights up by stuffing ``&nbsp;`` + ``<br/>`` content into each data
    cell. The number of ``<br/>`` tags is chosen so the bands + data rows use most of the
    landscape A4 height without overflowing (see ``page_safe_mm`` per preset).

    Empirical anchors (xhtml2pdf 0.2.x, form-fit ~9 pt body):
      - printable landscape height ≈ 198 mm after margins; form-fit targets ``page_safe_mm``
        near ~179 mm so handwriting rows stretch without leaving a large blank band under the footer.
      - inner title / colhead / footer bands plus template ``<h2>`` are subtracted before dividing
        height across data rows.
      - one ``<br/>`` line step ≈ 4.2 mm at form-fit line-height

    ``tight=True`` floors the row count using ``int()`` (never overflow) and
    allows ``br_n=0`` (rows take their natural height). Used for sheets with
    many data rows where rounding up would push the table past the preset ``page_safe_mm``.

    ``tight=False`` (default) uses ``round`` and a ``br_n>=1`` floor so sparse
    pages get the maximum readable row height.

    ``form_fit_interior_br_cap`` (used with ``tight`` + ``form_fit``) hard-limits
    how many ``<br/>`` tags go into each data cell. Project/Semester internship
    and placement PDFs pass ``0`` so sparse six-row grids do not explode in
    height (footer was spilling to a second page).

    ``form_fit_page_safe_mm`` optionally lowers the landscape height budget (e.g. Mentor Details)
    so wide semester grids stay on a single PDF page.

    ``form_fit_geom_fill_one_page`` (``preset_kind='form_fit'`` + ``tight``): set ``<br/>`` count
    from the remaining mm budget so Fees data / MOOC course rows fill the page without
    overflowing (replaces the old ``strict`` cap of 0 that left a short table).

    Semester marksheets (``preset_kind='sem_marksheet'``): large ``data_row_count`` drives the
    proportional estimate toward ``br_safe=0``. ``sem_marksheet_br_floor`` / ``sem_marksheet_br_ceiling``
    clamp injected ``<br/>`` counts; the PDF template applies filler only inside **editable** cells so
    formula/instruction rows stay readable while mark columns stretch to fill the page.
    """
    if data_row_count <= 0:
        return ''
    has_title = any((r.get('row_kind') or '') == 'title' for r in rows)
    has_colhead = any((r.get('row_kind') or '') == 'colhead' for r in rows)
    has_footer = any((r.get('row_kind') or '') == 'footer' for r in rows)
    # Band heights, line-height, and chip padding are tuned per preset
    # so the formula's mm budget closely matches what xhtml2pdf actually
    # renders. The previous one-size-fits-all numbers under-counted the
    # bigger Home Visit / PTM bands (14 mm column header + 2.5 mm cell
    # padding + 0.8 pt borders) and caused 5- and 6-row sheets to spill
    # onto a second page.
    if preset_kind == 'form_fit':
        # Inner bands from CSS (title / colhead / footer rows) plus the landscape template
        # ``<h2>`` and its bottom margin — omitted from ``row_kind`` math — so filler targets the
        # real usable height without orphan footers or a large slack strip under the footer.
        heading_reserve_mm = 11
        band_mm = (
            heading_reserve_mm
            + (7 if has_title else 0)
            + (11 if has_colhead else 0)
            + (6 if has_footer else 0)
        )
        line_mm = 4.2
        chip_padding_mm = 5.0
        # Landscape A4 printable height ≈198 mm after @page margins — ``168`` left a large
        # slack band under the footer; ``~179`` fills the page while staying below shrink limits.
        page_safe_mm = 179 if form_fit_page_safe_mm is None else float(form_fit_page_safe_mm)
    elif preset_kind == 'phone_call':
        # phone_call_form CSS: title 7 mm, colhead 14 mm, footer 6 mm
        # bands; cell padding 1.6 mm × 2 + 0.7 pt borders; line-height
        # 1.35 at 8.5 pt. Phone-call sheets pack 10 columns × 10 rows,
        # so we can keep the page-safe budget close to 168 mm and avoid
        # any shrink-to-fit pass.
        band_mm = (
            (9 if has_title else 0)
            + (15 if has_colhead else 0)
            + (7 if has_footer else 0)
        )
        line_mm = 4.1
        chip_padding_mm = 4.0
        page_safe_mm = 168
    elif preset_kind == 'sem_marksheet':
        # Landscape semester SPI grids (pages 6–13): stacked column-header tiers + ``<h2>`` slot.
        n_colhead = sum(1 for r in rows if (r.get('row_kind') or '') == 'colhead')
        heading_reserve_mm = 9
        colhead_band_mm = 12 + max(0, n_colhead - 1) * 8
        band_mm = (
            heading_reserve_mm
            + (7 if has_title else 0)
            + (colhead_band_mm if has_colhead else 0)
            + (11 if has_footer else 0)
        )
        line_mm = 3.35
        chip_padding_mm = 3.0
        # Conservative — overstating ``page_safe_mm`` inflated ``br_safe`` before row-budget clamp.
        page_safe_mm = 178
    else:
        # home_visit / PTM CSS: title 7 mm, colhead 14 mm, footer 6 mm
        # bands; cell padding 2.5 mm × 2 + 0.8 pt borders; line-height
        # 1.4 at 10 pt. Use a slightly conservative page-safe budget so
        # xhtml2pdf doesn't push the footer onto a separate page when the
        # actual cell padding is a millimetre taller than estimated.
        band_mm = (
            (10 if has_title else 0)
            + (16 if has_colhead else 0)
            + (8 if has_footer else 0)
        )
        line_mm = 4.7
        chip_padding_mm = 6.0
        page_safe_mm = 162
    available_data_mm = max(60, page_safe_mm - band_mm)
    per_row_mm = available_data_mm / data_row_count
    content_lines = (per_row_mm - chip_padding_mm) / line_mm
    if tight:
        # Tight = form-fit pages 28–46 + 50 (Project/Seminar, Internship,
        # Placement, MOOC, Apology, Assurance, Hostel, HigherEdu). Pick the
        # tallest ``br_n`` that still keeps xhtml2pdf's ``-pdf-keep-in-frame-
        # mode: shrink`` above ~75 % of natural — beyond that the text gets
        # so small it becomes unreadable. So:
        #   • ``br_safe``  fits the page with no overflow (current behaviour).
        #   • ``br_bump``  adds one extra line of filler on top of that.
        # We choose ``br_bump`` only when the resulting page total stays
        # within ~133 % of safe (i.e. shrink ≥ 75 %). Mentor shares this path once
        # ``heading_reserve_mm`` accounts for the template ``<h2>`` above the grid.
        br_safe = max(0, int(content_lines - 1))
        if not allow_row_height_bump:
            br_n = br_safe
        else:
            br_bump = br_safe + 1
            bump_total_mm = (
                data_row_count * (chip_padding_mm + (br_bump + 1) * line_mm) + band_mm
            )
            if bump_total_mm <= page_safe_mm / 0.75:
                br_n = br_bump
            else:
                br_n = br_safe
    else:
        # Home Visit / PTM / Phone-call: small data rows (4–10), pick the
        # largest filler that still fits the conservative page-safe budget.
        content_lines = max(1.5, content_lines)
        br_n = max(1, int(content_lines) - 1)
    if (
        form_fit_interior_br_cap is not None
        and tight
        and preset_kind == 'form_fit'
    ):
        br_n = max(0, min(br_n, int(form_fit_interior_br_cap)))
    if preset_kind == 'sem_marksheet' and tight:
        # Clamp to one landscape page: each data row shares the same vertical budget; excess ``<br/>``
        # tags stacked in editable cells drove the grid to multiple pages.
        avail = max(0.0, float(page_safe_mm) - float(band_mm))
        per_row_budget = avail / max(1, int(data_row_count))
        max_br_geom = max(
            0,
            int((per_row_budget - float(chip_padding_mm)) / max(float(line_mm), 0.05)) - 1,
        )
        br_n = min(br_n, max_br_geom)
        if sem_marksheet_br_ceiling is not None:
            br_n = min(br_n, int(sem_marksheet_br_ceiling))
        if sem_marksheet_br_floor:
            br_n = max(br_n, min(int(sem_marksheet_br_floor), max_br_geom))
    if (
        preset_kind == 'form_fit'
        and tight
        and form_fit_geom_fill_one_page
        and data_row_count > 0
    ):
        heading_reserve_mm = 11
        band_mm_fill = (
            heading_reserve_mm
            + (7 if has_title else 0)
            + (11 if has_colhead else 0)
            + (6 if has_footer else 0)
        )
        line_g = 4.2
        chip_pad_g = 5.0
        page_g = 179 if form_fit_page_safe_mm is None else float(form_fit_page_safe_mm)
        avail_g = max(0.0, page_g - band_mm_fill)
        per_row_g = avail_g / max(1, int(data_row_count))
        # Same per-row budget as sem_marksheet clamp: one ``<br/>`` step ≈ ``line_g`` mm.
        max_br_geom_fill = max(
            0,
            int((per_row_g - chip_pad_g) / max(line_g, 0.05)) - 1,
        )
        br_n = max(0, max_br_geom_fill)
    return '<br/>' * br_n

# Apology / assurance: two-column “MOOC style” layout (see template mooc-family preset).
# Hostel sheet is a multi-column semester grid — use `hostel_grid` preset (hostel_data in key), not mooc_family.
SIF_MOOC_FAMILY_KEYS = frozenset(
    {
        '37_32_apology_d',
        '38_33_assurance_u',
    }
)


def _section_key_looks_semester_marksheet(section_key: str) -> bool:
    """Sem-1-2, Sem-3-4, … SPI / per-semester marksheet grids.

    Section keys are slugified ("6 Sem-1 Marksheet D" → ``8_6_sem_1_marksheet_d``),
    so the previous ``\\bsem`` boundary regex never matched the underscored slug.
    Match either the legacy explicit set or any ``sem_<digit>`` sub-token. Project
    & Seminar sheets are excluded so they fall through to the project_seminar
    preset further down the chain.
    """
    if section_key in SIF_SEM_OPTION_KEYS:
        return True
    sk = (section_key or '').lower()
    if 'project' in sk and 'seminar' in sk:
        return False
    return bool(re.search(r'(^|[_\s-])sem[_\s-]*\d', sk))


def _section_key_looks_home_visit_or_ptm(section_key: str) -> bool:
    """Home Visit (FY/SY) and PTM (D/U) — workbook sheets 14–17.

    These are blank handwriting-style forms; the printed/PDF/on-screen view should
    stretch the small set of data rows across the whole landscape A4 page so each
    cell has comfortable room to be filled in by hand.
    """
    sk = (section_key or '').lower()
    if 'home_visit' in sk:
        return True
    if '_ptm_' in sk or sk.endswith('_ptm'):
        return True
    return False


def _section_key_uses_pdf_form_fit(section_key: str) -> bool:
    """Workbook tabs that should print as full-page landscape "handwriting forms".

    These include MOOC / apology / assurance / hostel / mentor / project & seminar /
    internship / placement / higher-edu + entrepreneurship. They reuse the same look
    as Home Visit & PTM: black title / column-header / footer bands and data rows
    stretched toward the usable page height.

    Sheets 14–17 (Home Visit / PTM) and the phone-call merge pages use the
    `home_visit_form` / `phone_call_form` presets instead.
    """
    sk = (section_key or '').lower()
    if section_key == SIF_WIDE_FIELD_LAYOUT_KEY_MENTOR:
        return True
    if 'mooc' in sk:
        return True
    if 'apology' in sk:
        return True
    if 'assurance' in sk:
        return True
    if 'hostel_data' in sk:
        return True
    if 'project_and_seminar' in sk or 'project_seminar' in sk:
        return True
    if 'internship_details' in sk:
        return True
    if 'placement_details' in sk:
        return True
    if 'higheredu' in sk and 'entrepreneurship' in sk:
        return True
    if section_key == SIF_FEES_DATA_SECTION_KEY:
        return True
    return False


def sif_section_field_layout_preset(section_key: str) -> str:
    """
    Return a template/CSS preset for sections that need different table behaviour.
    Empty string → default layout (marksheets, etc.).
    """
    sk = (section_key or '').lower()
    if section_key in SIF_WIDE_FIELD_LAYOUT_KEYS_PERSONAL:
        return 'personal'
    if section_key == SIF_WIDE_FIELD_LAYOUT_KEY_MENTOR:
        return 'mentor'
    if _section_key_looks_semester_marksheet(section_key):
        return 'sem_option'
    if _section_key_looks_home_visit_or_ptm(section_key):
        return 'home_visit_form'
    # Every workbook "Phone Call" grid (less attendance, poor result, etc.): full-width + horizontal scroll.
    if section_key in SIF_PHONE_LESS_WIDE_KEYS or 'phone_call' in sk:
        return 'phone_wide'
    # Hostel / PG semester matrix: many columns — must not use mooc two-column % widths.
    if 'hostel_data' in sk:
        return 'hostel_grid'
    # Internship / Placement (sheets 48–49): same Excel-band layout as Project & Seminar.
    if _section_key_looks_internship(section_key):
        return 'internship_details'
    if _section_key_looks_placement(section_key):
        return 'placement_details'
    if section_key == SIF_FEES_DATA_SECTION_KEY:
        return 'fees_data'
    # Higher Education + Entrepreneurship (sheet 50): same eight-column Excel-band layout.
    if _section_key_looks_higheredu_entrepreneurship(section_key):
        return 'project_seminar'
    # Semester project/seminar grids (e.g. sheets 41–47): wide table + horizontal scroll.
    if _section_key_looks_project_seminar(section_key):
        return 'project_seminar'
    # Workbook “31 mooc …” tab: key contains ``mooc`` but is not in the small
    # apology/assurance frozenset — without this, PDF used ``dense`` + wrong
    # colgroup and skipped the nine-column MOOC course styles.
    if 'mooc' in sk or section_key in SIF_MOOC_FAMILY_KEYS:
        return 'mooc_family'
    return ''


def sif_pdf_section_is_dense_grid(section_key: str) -> bool:
    """PDF: smaller type & tighter padding for wide marksheets / phone grids."""
    preset = sif_section_field_layout_preset(section_key)
    # home_visit_form has its own large-row layout (no dense shrink)
    if preset in ('personal', 'mooc_family', 'home_visit_form', 'mentor'):
        return False
    # Excel-band handwriting forms (Sem 3 project grid, internship, placement, …):
    # use ``pdf_form_fit`` + landscape stretch; dense + narrow col‑A CSS made Sr/body unreadable.
    if preset in ('project_seminar', 'internship_details', 'placement_details', 'fees_data'):
        return False
    return True
