"""
Parse institute batch Excel for group project titles (one tab per subject), e.g.
SEM-3_ODD-2025_PROJECT_TITLE_BATCH-2024.xlsx — map rows into SIF pages 41–47
(Project and Seminar Sem-1 … Sem-7_8).
"""
from __future__ import annotations

import re
from collections import OrderedDict
from datetime import date, datetime, time
from typing import Any

from core.sif_d2d_excel_import import normalize_enrollment, normalize_header


# POST / form value -> official SIF section key (from load_sif_sections)
SIF_PROJECT_SEMESTER_TO_SECTION_KEY: dict[str, str] = {
    'sem_1': '46_41_project_and_seminar_sem_1',
    'sem_2': '47_42_project_and_seminar_sem_2',
    'sem_3': '48_43_project_and_seminar_sem_3',
    'sem_4': '49_44_project_and_seminar_sem_4',
    'sem_5': '50_45_project_and_seminar_sem_5',
    'sem_6': '51_46_project_and_seminar_sem_6',
    'sem_7_8': '52_47_project_and_seminar_sem_7_8',
}

# Value written in the SIF "Sem" column for that target page
SIF_PROJECT_SEMESTER_TO_SEM_COLUMN: dict[str, str] = {
    'sem_1': 'I',
    'sem_2': 'II',
    'sem_3': 'III',
    'sem_4': 'IV',
    'sem_5': 'V',
    'sem_6': 'VI',
    'sem_7_8': 'VII-VIII',
}

SIF_PROJECT_GRID_FIRST_ROW = 4
SIF_PROJECT_GRID_LAST_ROW = 13
SIF_PROJECT_MAX_ENTRIES = SIF_PROJECT_GRID_LAST_ROW - SIF_PROJECT_GRID_FIRST_ROW + 1


def project_semester_form_choices() -> list[tuple[str, str]]:
    return [
        ('sem_1', 'Sem-1 — page 41'),
        ('sem_2', 'Sem-2 — page 42'),
        ('sem_3', 'Sem-3 — page 43'),
        ('sem_4', 'Sem-4 — page 44'),
        ('sem_5', 'Sem-5 — page 45'),
        ('sem_6', 'Sem-6 — page 46'),
        ('sem_7_8', 'Sem-7 / 8 — page 47'),
    ]


def resolve_project_section_key(sem_choice: str) -> str | None:
    return SIF_PROJECT_SEMESTER_TO_SECTION_KEY.get((sem_choice or '').strip())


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
    s = str(val).strip()
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s


def _clean_title(val: Any) -> str:
    s = _fmt_cell(val)
    return re.sub(r'\s+', ' ', s).strip()


def _project_type_from_case(case_raw: Any) -> str:
    s = _fmt_cell(case_raw).upper()
    if 'CASE 1' in s or s.endswith('1'):
        return 'Group'
    if 'CASE 2' in s or 'CASE 3' in s:
        return 'Group'
    if s:
        return _fmt_cell(case_raw)
    return 'Group'


def _normalize_excel_project_type(val: Any) -> str:
    """Map institute sheet values to SIF wording (Individual / Group / Seminar)."""
    s = _fmt_cell(val).upper().replace('/', ' ').replace('-', ' ')
    s = re.sub(r'\s+', ' ', s).strip()
    if not s:
        return ''
    if 'SEMINAR' in s:
        return 'Seminar'
    if 'INDIVIDUAL' in s:
        return 'Individual'
    if 'GROUP' in s:
        return 'Group'
    return _fmt_cell(val)


def _normalize_evaluated(val: Any) -> str:
    s = _fmt_cell(val).upper()
    if s in ('YES', 'Y', 'TRUE', '1'):
        return 'Yes'
    if s in ('NO', 'N', 'FALSE', '0'):
        return 'No'
    if not s:
        return ''
    return _fmt_cell(val)


def find_project_batch_header_row(ws: Any, max_scan: int = 25) -> int | None:
    for r in range(1, max_scan + 1):
        hits: list[str] = []
        for c in range(1, 22):
            n = normalize_header(ws.cell(r, c).value)
            if n:
                hits.append(n)
        joined = ' '.join(hits)
        if 'enrollment' in joined and 'group' in joined:
            return r
        if 'enrollment' in joined and 'project' in joined:
            return r
        if 'enrollment' in joined and 'case' in joined:
            return r
    return None


def map_project_batch_columns(ws: Any, header_row: int) -> dict[str, int]:
    colmap: dict[str, int] = {}
    for c in range(1, min(ws.max_column + 1, 36)):
        n = normalize_header(ws.cell(header_row, c).value)
        if not n:
            continue
        if n == 'group id' or n.startswith('group id'):
            colmap.setdefault('group_id', c)
        elif 'enrollment' in n:
            colmap.setdefault('enrollment', c)
        elif n == 'case' or n.startswith('case'):
            colmap.setdefault('case', c)
        elif 'project title' in n:
            colmap.setdefault('title', c)
        elif ('subject' in n and 'name' in n) and 'student' not in n:
            colmap.setdefault('subject_name', c)
        elif 'idp' in n or 'udp' in n:
            colmap.setdefault('idp_udp', c)
        elif 'type of project' in n or (n.startswith('type ') and 'project' in n):
            colmap.setdefault('project_type', c)
        elif 'evaluated' in n:
            colmap.setdefault('evaluated', c)
        elif 'initial' in n or ('faculty' in n and 'subject' in n):
            colmap.setdefault('guide', c)
        elif 'guide' in n:
            colmap.setdefault('guide', c)
    return colmap


def parse_project_title_sheet(ws: Any, subject_name: str) -> tuple[list[dict[str, Any]], str | None]:
    """
    Rows under the header: group / case / enrollment / title / subject / IDP/UDP / type / evaluated / guide.
    Returns (records, error). Group rows forward-fill title and metadata for members without those cells.
    """
    hr = find_project_batch_header_row(ws)
    if hr is None:
        return [], None
    cmap = map_project_batch_columns(ws, hr)
    if 'enrollment' not in cmap:
        return [], 'Header row has no Enrollment column.'
    en_c = cmap['enrollment']
    gid_c = cmap.get('group_id')
    case_c = cmap.get('case')
    title_c = cmap.get('title')
    guide_c = cmap.get('guide')
    subject_c = cmap.get('subject_name')
    idp_c = cmap.get('idp_udp')
    ptype_c = cmap.get('project_type')
    eval_c = cmap.get('evaluated')

    records: list[dict[str, Any]] = []
    group_title: str | None = None
    group_subject: str | None = None
    group_idp: str | None = None
    group_ptype: str | None = None
    group_eval: str | None = None
    group_guide: str | None = None

    def _apply_group_carriers_from_row(rn: int) -> None:
        nonlocal group_title, group_subject, group_idp, group_ptype, group_eval, group_guide
        if title_c:
            t = _clean_title(ws.cell(rn, title_c).value)
            if t:
                group_title = t
        if subject_c:
            s = _fmt_cell(ws.cell(rn, subject_c).value)
            if s:
                group_subject = s
        if idp_c:
            v = _fmt_cell(ws.cell(rn, idp_c).value)
            if v:
                group_idp = v
        if ptype_c:
            v = _normalize_excel_project_type(ws.cell(rn, ptype_c).value)
            if v:
                group_ptype = v
        if eval_c:
            v = _normalize_evaluated(ws.cell(rn, eval_c).value)
            if v:
                group_eval = v
        if guide_c:
            v = _fmt_cell(ws.cell(rn, guide_c).value)
            if v:
                group_guide = v

    for r in range(hr + 1, ws.max_row + 1):
        if gid_c:
            gid_raw = ws.cell(r, gid_c).value
            if gid_raw is not None and str(gid_raw).strip():
                group_title = None
                group_subject = None
                group_idp = None
                group_ptype = None
                group_eval = None
                group_guide = None
        _apply_group_carriers_from_row(r)

        en_raw = ws.cell(r, en_c).value
        en_key = normalize_enrollment(en_raw)
        if not en_key or not en_key.isdigit() or len(en_key) < 5:
            continue

        title = ''
        if title_c:
            title = _clean_title(ws.cell(r, title_c).value)
        if not title and group_title:
            title = group_title

        subj = _fmt_cell(ws.cell(r, subject_c).value) if subject_c else ''
        if not subj and group_subject:
            subj = group_subject
        if not subj:
            subj = (subject_name or '').strip() or (ws.title or 'Subject')

        idp = _fmt_cell(ws.cell(r, idp_c).value) if idp_c else ''
        if not idp and group_idp:
            idp = group_idp

        ptype = _normalize_excel_project_type(ws.cell(r, ptype_c).value) if ptype_c else ''
        if not ptype and group_ptype:
            ptype = group_ptype
        case_val = ws.cell(r, case_c).value if case_c else None
        if not ptype:
            ptype = _project_type_from_case(case_val)

        ev = _normalize_evaluated(ws.cell(r, eval_c).value) if eval_c else ''
        if not ev and group_eval:
            ev = group_eval

        guide = _fmt_cell(ws.cell(r, guide_c).value) if guide_c else ''
        if not guide and group_guide:
            guide = group_guide

        records.append(
            {
                'enrollment_key': en_key,
                'subject': subj,
                'case': _fmt_cell(case_val),
                'type': ptype,
                'title': title,
                'idp_udp': idp,
                'evaluated': ev,
                'guide': guide,
            }
        )
    return records, None


def parse_project_title_batch_workbook(wb: Any) -> tuple[list[dict[str, Any]], list[str]]:
    """
    Walk every worksheet. Skip tabs with no recognizable project header.
    Returns (flat records in stable order, sheet-level warnings).
    """
    all_recs: list[dict[str, Any]] = []
    warnings: list[str] = []
    for name in wb.sheetnames:
        ws = wb[name]
        hr = find_project_batch_header_row(ws)
        if hr is None:
            continue
        recs, err = parse_project_title_sheet(ws, name)
        if err:
            warnings.append(f'{name}: {err}')
            continue
        if not recs:
            warnings.append(f'{name}: no enrollment rows found')
        all_recs.extend(recs)
    return all_recs, warnings


def group_entries_by_enrollment(records: list[dict[str, Any]]) -> "OrderedDict[str, list[dict[str, Any]]]":
    g: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    for rec in records:
        k = rec.get('enrollment_key') or ''
        if not k:
            continue
        g.setdefault(k, []).append(rec)
    return g


def dedupe_project_entries_per_student(entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Later row wins for same subject name (case/spacing normalized)."""
    by_sub: OrderedDict[str, dict[str, Any]] = OrderedDict()
    for e in entries:
        sk = re.sub(r'\s+', ' ', (e.get('subject') or '').strip().lower())
        by_sub[sk] = e
    return list(by_sub.values())


def build_project_seminar_section_payload(
    entries: list[dict[str, Any]],
    sem_column_label: str,
) -> dict[str, str]:
    """Fill SIF rows R4C1..R13C8; at most SIF_PROJECT_MAX_ENTRIES rows."""
    rows_sorted = sorted(
        entries,
        key=lambda x: ((x.get('subject') or '').lower(), (x.get('title') or '').lower()),
    )
    out: dict[str, str] = {}
    for i, rnum in enumerate(range(SIF_PROJECT_GRID_FIRST_ROW, SIF_PROJECT_GRID_LAST_ROW + 1)):
        if i < len(rows_sorted):
            e = rows_sorted[i]
            out[f'R{rnum}C1'] = str(i + 1)
            out[f'R{rnum}C2'] = sem_column_label
            out[f'R{rnum}C3'] = _fmt_cell(e.get('idp_udp'))
            out[f'R{rnum}C4'] = _fmt_cell(e.get('type'))
            out[f'R{rnum}C5'] = _fmt_cell(e.get('subject'))
            out[f'R{rnum}C6'] = _fmt_cell(e.get('title'))
            out[f'R{rnum}C7'] = _fmt_cell(e.get('evaluated'))
            out[f'R{rnum}C8'] = _fmt_cell(e.get('guide'))
        else:
            for c in range(1, 9):
                out[f'R{rnum}C{c}'] = ''
    return out


def merge_full_project_grid_payload(existing: dict | None, project_cells: dict[str, str]) -> dict[str, str]:
    """Replace only the 10×8 project grid keys; keep any other keys from existing payload."""
    base = dict(existing) if isinstance(existing, dict) else {}
    for r in range(SIF_PROJECT_GRID_FIRST_ROW, SIF_PROJECT_GRID_LAST_ROW + 1):
        for c in range(1, 9):
            k = f'R{r}C{c}'
            base[k] = project_cells.get(k, '')
    return base
