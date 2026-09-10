"""
Import SIF Personal Info pages 1–4 from the D2D batch Excel
(`D2D … SIF Page 1 to 4 Entry.xlsx` style). Matches students by enrollment number only.
"""
from __future__ import annotations

import re
from difflib import get_close_matches
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .sif_template import SIF_WORKBOOK_NAME, _sheet_key, load_sif_sections, SIF_SECTIONS_CACHE_REVISION

PERSONAL_SECTION_KEYS = (
    '1_personal_info1_l',
    '2_personal_info2_r',
    '3_personal_info3_l',
    '4_personal_info4_r',
)

# D2D header (normalized) -> SIF label (normalized) from official workbook column B.
# Use when the spreadsheet wording differs from the SIF template.
D2D_HEADER_TO_CANONICAL: dict[str, str] = {
    'lju enrollment no': 'l j u enrollment no',
    'engineering branch ce it cse cst aiml aids csd rai me auto ch cl ec': 'engineering branch',
    'father s mobile no other no': 'father s mobile no other no 01',
    'father s mobile no other no ': 'father s mobile no other no 02',
    'mother s mobile no other no 1': 'mother s mobile no other no 1',
    'mother s mobile no other no 2': 'mother s mobile no other no 2',
    'date of birth mm dd yyyy 09 sept 1998': 'date of birth dd mon yyyy 09 sept 1998',
    'diploma year of passing': 'hsc year of passing',
    'diploma 6th sem spi': 'hsc percentile rank science theory',
    'diploma overall cpi': 'hsc percentile rank overall theory',
    'diploma cgpa': 'hsc percentile rank overall',
    'acpc merit rank': 'acpc merit rank acpc d to d merit no for d2d',
    'diploma college name': 'school name',
    'current residential address house no': 'house no and society name',
    'school address area': 'school address area',
    'hostel home': 'hostel home',
    'contact no': 'contact no',
}


def normalize_header(s: Any) -> str:
    t = str(s or '').strip().lower()
    t = re.sub(r'[^a-z0-9]+', ' ', t).strip()
    return t


def _workbook_path() -> Path:
    return Path(__file__).resolve().parent.parent / SIF_WORKBOOK_NAME


def build_label_to_field_map() -> dict[str, tuple[str, str]]:
    """
    Map normalized label (column B in SIF) -> (section_key, field_key e.g. R16C3).
    Only rows that are editable in the cached SIF grid.
    """
    p = _workbook_path()
    wb = load_workbook(p, data_only=True)
    secs = {s['key']: s for s in load_sif_sections(SIF_SECTIONS_CACHE_REVISION)}
    editable: dict[str, set[str]] = {}
    for sk in PERSONAL_SECTION_KEYS:
        sec = secs.get(sk)
        if not sec:
            continue
        ek = {
            c['key']
            for row in sec['rows']
            for c in row['cells']
            if not c.get('skip') and c.get('editable')
        }
        editable[sk] = ek

    out: dict[str, tuple[str, str]] = {}
    for si, name in enumerate(wb.sheetnames):
        sk = _sheet_key(name, si)
        if sk not in PERSONAL_SECTION_KEYS:
            continue
        ws = wb[name]
        ek = editable.get(sk, set())
        for r in range(1, ws.max_row + 1):
            key = f'R{r}C3'
            if key not in ek:
                continue
            label = ws.cell(r, 2).value
            if not label or not str(label).strip():
                continue
            n = normalize_header(label)
            if not n:
                continue
            out[n] = (sk, key)
    wb.close()
    return out


_LABEL_CACHE: dict[str, tuple[str, str]] | None = None


def get_label_to_field_map() -> dict[str, tuple[str, str]]:
    global _LABEL_CACHE
    if _LABEL_CACHE is None:
        _LABEL_CACHE = build_label_to_field_map()
    return _LABEL_CACHE


# Same visible header twice in D2D (e.g. Father's Other No.) -> 1-based occurrence -> canonical norm key
DUPLICATE_HEADER_OCCURRENCE: dict[tuple[str, int], str] = {
    ('father s mobile no other no', 1): 'father s mobile no other no 01',
    ('father s mobile no other no', 2): 'father s mobile no other no 02',
}


def resolve_d2d_header(header: Any, occurrence: int = 1) -> tuple[str, str] | None:
    """Return (section_key, field_key) or None. occurrence = nth column with same header text."""
    raw = normalize_header(header)
    if not raw or raw in ('sr no', 'sr no ', 's r no'):
        return None
    m = get_label_to_field_map()
    dup_key = (raw, occurrence)
    if dup_key in DUPLICATE_HEADER_OCCURRENCE:
        raw = DUPLICATE_HEADER_OCCURRENCE[dup_key]
    elif raw in D2D_HEADER_TO_CANONICAL:
        raw = D2D_HEADER_TO_CANONICAL[raw]
    if raw in m:
        return m[raw]
    close = get_close_matches(raw, list(m.keys()), n=1, cutoff=0.82)
    if close:
        return m[close[0]]
    return None


def normalize_enrollment(val: Any) -> str:
    """Normalize enrollment / merit / application ids from Excel/CSV cells.

    Handles float cells, trailing ``.0``, and scientific notation
    (e.g. ``2.61190905261E+11`` → ``261190905261``) so SIF / draft matching works.
    """
    if val is None:
        return ''
    if isinstance(val, bool):
        return ''
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val != val:  # NaN
            return ''
        if abs(val) >= 1e15:
            # Too large for safe int round-trip; fall through via string
            s = f'{val:.0f}'
        elif val == int(val):
            return str(int(val))
        else:
            s = str(val).strip()
    else:
        s = str(val).strip()
    s = re.sub(r'\s+', '', s)
    if not s or s.lower() in ('none', 'nan', '-', '—'):
        return ''
    # Scientific notation from CSV/Excel text export
    if re.match(r'^-?\d+(\.\d+)?[eE][+-]?\d+$', s):
        try:
            f = float(s)
            if f == int(f):
                return str(int(f))
            return f'{f:.0f}' if abs(f) >= 1 else s
        except (ValueError, OverflowError):
            pass
    # Excel may store float as text "261190905261.0"
    if s.endswith('.0') and s[:-2].lstrip('-').isdigit():
        s = s[:-2]
    return s


def parse_d2d_sheet(ws) -> tuple[list[str], list[int], list[list[Any]]]:
    """
    Expect row 4 = headers, data from row 5.
    Returns (headers in order, column indices 1-based, data rows as value lists aligned to headers).
    """
    header_row = 4
    headers: list[str] = []
    col_index: list[int] = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v is None or (isinstance(v, str) and not str(v).strip()):
            continue
        headers.append(str(v).strip())
        col_index.append(c)
    rows_out: list[list[Any]] = []
    for r in range(header_row + 1, ws.max_row + 1):
        if not col_index:
            break
        vals = [ws.cell(r, cc).value for cc in col_index]
        if all(v is None or (isinstance(v, str) and not str(v).strip()) for v in vals):
            continue
        rows_out.append(vals)
    return headers, col_index, rows_out


def row_to_sif_payloads(headers: list[str], values: list[Any]) -> dict[str, dict[str, str]]:
    """Build section_key -> { R#C#: value str } for one Excel row (parallel header/value lists)."""
    from collections import defaultdict

    occ: dict[str, int] = defaultdict(int)
    payloads: dict[str, dict[str, str]] = {sk: {} for sk in PERSONAL_SECTION_KEYS}
    for header, val in zip(headers, values):
        if val is None:
            continue
        sval = str(val).strip()
        if sval in ('', '-', '—', 'None'):
            continue
        nh = normalize_header(header)
        occ[nh] += 1
        resolved = resolve_d2d_header(header, occurrence=occ[nh])
        if not resolved:
            continue
        sk, fk = resolved
        payloads[sk][fk] = sval[:500]
    return payloads


def find_enrollment_in_row(headers: list[str], values: list[Any]) -> str | None:
    """Enrollment from LJU / enrollment column."""
    targets = {
        normalize_header('LJU Enrollment No.'),
        normalize_header('Enrollment No.'),
        'lju enrollment no',
        'enrollment no',
    }
    for h, val in zip(headers, values):
        nh = normalize_header(h)
        if nh in targets or nh.endswith('enrollment no'):
            en = normalize_enrollment(val)
            if en:
                return en
    return None


def merge_payloads_for_row(headers: list[str], values: list[Any]) -> tuple[dict[str, dict[str, str]], str | None]:
    en = find_enrollment_in_row(headers, values)
    if not en:
        return ({sk: {} for sk in PERSONAL_SECTION_KEYS}, None)
    payloads = row_to_sif_payloads(headers, values)
    return (payloads, en)
