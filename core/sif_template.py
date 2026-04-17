from __future__ import annotations

import re
from datetime import date, datetime, time
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook

SIF_WORKBOOK_NAME = 'SIF 2025_9-JUL-25.xlsx'


def _workbook_path() -> Path:
    return Path(__file__).resolve().parent.parent / SIF_WORKBOOK_NAME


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
    if not s:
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

    c0 = vis(0)
    cs0 = int(c0[0].get('colspan') or 1) if c0 else 1
    if len(c0) == 1 and cs0 >= 4:
        rows[0]['row_kind'] = 'title'
        if n >= 2 and rows[1]['row_kind'] != 'footer':
            if not re.search(r'page\s*\d+', joined_cells(1), re.I):
                rows[1]['row_kind'] = 'colhead'
    elif len(c0) >= 4:
        nonempty = sum(1 for c in c0 if _clean_text(c.get('text', '')))
        if nonempty >= min(4, len(c0)) and rows[0]['row_kind'] != 'footer':
            rows[0]['row_kind'] = 'colhead'


# Official Project & Seminar SIF sheets: Sr.No., Sem, IDP/UDP, Type, Subject, Title, Evaluated, Guide (columns A–H).
SIF_PROJECT_SEMINAR_MAX_COLS = 8
# Internship / Placement: fixed column counts from the official workbook (sheets 48–49).
SIF_INTERNSHIP_MAX_COLS = 10
SIF_PLACEMENT_MAX_COLS = 8
# Sheet 50: two stacked eight-column grids (Higher Education + Entrepreneurship).
SIF_HIGHER_EDU_ENTREPRENEURSHIP_MAX_COLS = 8
# Semester SPI/marks grids (Sem-1-2, Sem-3-4, …): trim phantom columns past real marks + Uni blocks.
SIF_SEM_MARKSHEET_MAX_COLS = 26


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
            rcells.append(cc)
        selected_rows.append(
            {'r': row['r'], 'cells': rcells, 'row_kind': row.get('row_kind') or ''}
        )
    cap = sif_fixed_grid_max_cols(section['key'])
    if cap is not None:
        apply_fixed_grid_ui_row_clamp(selected_rows, cap)
    return selected_rows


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


# Bump when grid extraction changes so @lru_cache does not serve stale section shapes.
SIF_SECTIONS_CACHE_REVISION = 12


@lru_cache(maxsize=1)
def load_sif_sections(_cache_revision: int = SIF_SECTIONS_CACHE_REVISION):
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
        if cols_cap:
            _collapse_project_seminar_fragment_title_row(rows, editable_keys, cols_cap)
            _annotate_project_seminar_row_kinds(rows)
            _strip_editable_from_project_seminar_bands(rows, editable_keys)
            _clamp_project_seminar_colspans(rows, cols_cap)
            _clip_project_seminar_cell_lists(rows, editable_keys, cols_cap)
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
    return out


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

# Apology / assurance: two-column “MOOC style” layout (see template mooc-family preset).
# Hostel sheet is a multi-column semester grid — use `hostel_grid` preset (hostel_data in key), not mooc_family.
SIF_MOOC_FAMILY_KEYS = frozenset(
    {
        '37_32_apology_d',
        '38_33_assurance_u',
    }
)


def _section_key_looks_semester_marksheet(section_key: str) -> bool:
    """Sem-1-2, Sem-3-4, … SPI grids — match slug patterns, not only the two legacy keys."""
    if section_key in SIF_SEM_OPTION_KEYS:
        return True
    sk = (section_key or '').lower()
    return bool(re.search(r'\bsem[_\s-]*[0-9]', sk))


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
    # Higher Education + Entrepreneurship (sheet 50): same eight-column Excel-band layout.
    if _section_key_looks_higheredu_entrepreneurship(section_key):
        return 'project_seminar'
    # Semester project/seminar grids (e.g. sheets 41–47): wide table + horizontal scroll.
    if _section_key_looks_project_seminar(section_key):
        return 'project_seminar'
    if section_key in SIF_MOOC_FAMILY_KEYS:
        return 'mooc_family'
    return ''


def sif_pdf_section_is_dense_grid(section_key: str) -> bool:
    """PDF: smaller type & tighter padding for wide marksheets / phone grids / mentor tables."""
    preset = sif_section_field_layout_preset(section_key)
    if preset in ('personal', 'mooc_family'):
        return False
    return True
