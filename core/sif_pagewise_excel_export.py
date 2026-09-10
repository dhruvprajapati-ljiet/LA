"""
Page-wise SIF Excel: one worksheet per portal SIF page (skipping personal pages 1–4).

Each sheet lists filtered students with identity columns, then either:
- one column per editable field (compact pages), or
- one column per form row with filled ``Label: value`` pairs (wide marksheet pages).
"""
from __future__ import annotations

import re
from collections import defaultdict
from collections.abc import Iterable, Sequence
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core import sif_template
from core.models import Student, StudentSifRecord

# Skip portal nav pages 1–4 (personal) — already covered by Download Excel.
_SKIP_PORTAL_PAGES = 4
_WIDE_PAGE_FIELD_THRESHOLD = 40

_IDENTITY_HEADERS = (
    'Sr. no',
    'Department',
    'Batch',
    'Roll No',
    'Student Name',
    'Mentor Name',
    'Enrollment No',
    'Merit / Application No',
)

# Rotate header colors per sheet for a colorful workbook.
_SHEET_HEADER_COLORS = (
    'FF6366F1',  # indigo
    'FF0D9488',  # teal
    'FFDB2777',  # pink
    'FFD97706',  # amber
    'FF2563EB',  # blue
    'FF16A34A',  # green
    'FF9333EA',  # purple
    'FFDC2626',  # red
)


def _portal_sections_from_page_5() -> list[dict]:
    portal = sif_template.filter_sif_sections_for_portal(sif_template.load_sif_sections())
    return list(portal[_SKIP_PORTAL_PAGES:])


def pagewise_section_keys() -> list[str]:
    return [s['key'] for s in _portal_sections_from_page_5()]


def _safe_sheet_title(label: str, page_num: int, used: set[str]) -> str:
    raw = re.sub(r'[\[\]*?/\\:]', ' ', (label or '').strip())
    raw = re.sub(r'\s+', ' ', raw).strip() or f'Page {page_num}'
    base = f'P{page_num} {raw}'[:31].strip() or f'Page{page_num}'
    title = base
    n = 2
    while title.casefold() in used:
        suffix = f' ({n})'
        title = (base[: 31 - len(suffix)] + suffix).strip()
        n += 1
    used.add(title.casefold())
    return title


def _row_label_map(section: dict) -> dict[int, str]:
    """Excel 1-based row index → human label (e.g. Sem-3)."""
    labels: dict[int, str] = {}
    for row in section.get('rows') or []:
        r = row.get('r')
        if not r:
            continue
        texts: list[str] = []
        for cell in row.get('cells') or []:
            if cell.get('skip') or cell.get('editable'):
                continue
            txt = sif_template._clean_text(cell.get('text', ''))
            if txt and re.search(r'[A-Za-z]', txt):
                texts.append(txt)
        if texts:
            # Prefer short row titles like "Sem-3" / "First Mentor"
            short = [t for t in texts if len(t) <= 40]
            labels[int(r)] = (short[0] if short else min(texts, key=len))[:60]
    return labels


def _editable_by_row(section: dict) -> dict[int, list[str]]:
    by_row: dict[int, list[str]] = defaultdict(list)
    for key in section.get('editable_keys') or []:
        m = re.match(r'^R(\d+)C(\d+)$', str(key))
        if not m:
            continue
        by_row[int(m.group(1))].append(str(key))
    for r in by_row:
        by_row[r].sort(key=lambda k: int(re.match(r'^R\d+C(\d+)$', k).group(1)))
    return dict(sorted(by_row.items()))


def _field_columns(section: dict) -> list[tuple[str, str]]:
    """Return [(field_key, header), ...] for compact pages."""
    label_map = sif_template.sif_section_editable_label_map(section)
    cols: list[tuple[str, str]] = []
    used_headers: dict[str, int] = {}
    for key in section.get('editable_keys') or []:
        label = (label_map.get(key) or key).strip() or key
        # Disambiguate duplicate labels with cell key.
        base = label[:80]
        if base in used_headers:
            used_headers[base] += 1
            header = f'{base} ({key})'
        else:
            used_headers[base] = 1
            header = base
        cols.append((key, header))
    return cols


def _is_blank_payload_value(raw) -> bool:
    s = str(raw or '').strip()
    return (not s) or s in ('-', '—', 'None', 'null')


def _format_field_value(raw) -> str:
    if _is_blank_payload_value(raw):
        return ''
    return sif_template.format_sif_payload_value_for_display(raw)


def _joined_row_value(payload: dict, keys: list[str], label_map: dict[str, str]) -> str:
    parts: list[str] = []
    for key in keys:
        val = _format_field_value(payload.get(key, ''))
        if not val:
            continue
        lab = (label_map.get(key) or key).strip()
        parts.append(f'{lab}: {val}' if lab and lab != key else val)
    return ' | '.join(parts)


def _student_identity_cells(student: Student, sr: int) -> list[object]:
    mentor = getattr(student, 'mentor', None)
    mentor_name = ''
    if mentor:
        mentor_name = (mentor.full_name or mentor.short_name or '').strip()
        short = (mentor.short_name or '').strip()
        if short and short not in mentor_name:
            mentor_name = f'{mentor_name} ({short})' if mentor_name else short
    batch = getattr(student, 'batch', None)
    dept = getattr(student, 'department', None)
    return [
        sr,
        (dept.name if dept else '') or '',
        (batch.name if batch else '') or '',
        (student.roll_no or '').strip(),
        (student.name or '').strip(),
        mentor_name,
        (student.enrollment_no or '').strip(),
        (student.merit_number or '').strip(),
    ]


def pagewise_sif_excel_bytes(students: Sequence[Student]) -> bytes:
    """
    Build a colorful multi-sheet workbook for portal SIF pages 5+ for ``students``.
    """
    sections = _portal_sections_from_page_5()
    student_list = list(students)
    student_ids = [s.id for s in student_list]
    section_keys = [s['key'] for s in sections]

    payload_map: dict[int, dict[str, dict]] = defaultdict(dict)
    if student_ids and section_keys:
        for rec in StudentSifRecord.objects.filter(
            student_id__in=student_ids,
            section_key__in=section_keys,
        ).only('student_id', 'section_key', 'payload'):
            payload_map[rec.student_id][rec.section_key] = (
                rec.payload if isinstance(rec.payload, dict) else {}
            )

    wb = Workbook()
    # remove default sheet after we add the first real one
    default_ws = wb.active
    used_titles: set[str] = set()
    thin = Side(style='thin', color='FF64748B')
    grid = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_num = PatternFill('solid', fgColor='FFFBBF24')
    fill_id_header = PatternFill('solid', fgColor='FF1E293B')
    fill_data_a = PatternFill('solid', fgColor='FFF8FAFC')
    fill_data_b = PatternFill('solid', fgColor='FFEEF2FF')
    fill_blank_hint = PatternFill('solid', fgColor='FFF1F5F9')
    font_id_header = Font(bold=True, color='FFFFFFFF', size=10)
    font_header = Font(bold=True, color='FFFFFFFF', size=10)
    font_num = Font(bold=True, color='FF78350F', size=9)
    align_wrap = Alignment(wrap_text=True, vertical='center')
    align_center = Alignment(wrap_text=True, vertical='center', horizontal='center')

    first_sheet = True
    for idx, section in enumerate(sections):
        page_num = _SKIP_PORTAL_PAGES + idx + 1
        title = _safe_sheet_title(section.get('label') or '', page_num, used_titles)
        if first_sheet:
            ws = default_ws
            ws.title = title
            first_sheet = False
        else:
            ws = wb.create_sheet(title=title)

        header_fill = PatternFill(
            'solid', fgColor=_SHEET_HEADER_COLORS[idx % len(_SHEET_HEADER_COLORS)]
        )
        label_map = sif_template.sif_section_editable_label_map(section)
        editable_keys = list(section.get('editable_keys') or [])
        use_field_cols = 0 < len(editable_keys) <= _WIDE_PAGE_FIELD_THRESHOLD

        if use_field_cols:
            field_cols = _field_columns(section)
            data_headers = [h for _, h in field_cols]
            mode = 'fields'
        else:
            by_row = _editable_by_row(section)
            row_labels = _row_label_map(section)
            field_cols = []  # unused
            data_headers = [
                f"Row {r} - {row_labels.get(r, f'R{r}')}" for r in by_row.keys()
            ]
            mode = 'rows'
            row_keys_list = list(by_row.items())

        headers = list(_IDENTITY_HEADERS) + data_headers
        ncols = len(headers)

        # Row 1: column numbers
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(1, c, value=c if c > len(_IDENTITY_HEADERS) else '')
            cell.fill = fill_num
            cell.font = font_num
            cell.border = grid
            cell.alignment = align_center
        # Row 2: headers
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(2, c, value=h)
            cell.fill = fill_id_header if c <= len(_IDENTITY_HEADERS) else header_fill
            cell.font = font_id_header if c <= len(_IDENTITY_HEADERS) else font_header
            cell.border = grid
            cell.alignment = align_wrap

        for sr, student in enumerate(student_list, start=1):
            payload = payload_map.get(student.id, {}).get(section['key'], {}) or {}
            values = _student_identity_cells(student, sr)
            if mode == 'fields':
                for key, _h in field_cols:
                    values.append(_format_field_value(payload.get(key, '')))
            else:
                for _r, keys in row_keys_list:
                    values.append(_joined_row_value(payload, keys, label_map))

            excel_r = sr + 2
            stripe = fill_data_a if sr % 2 else fill_data_b
            for c, val in enumerate(values, start=1):
                cell = ws.cell(excel_r, c, value=val if val != '' else '')
                cell.border = grid
                cell.alignment = align_wrap
                if c <= len(_IDENTITY_HEADERS):
                    cell.fill = stripe
                else:
                    cell.fill = stripe if val not in ('', None) else fill_blank_hint

        ws.freeze_panes = 'E3'
        ws.auto_filter.ref = f'A2:{get_column_letter(ncols)}{max(2, len(student_list) + 2)}'
        # Reasonable widths
        widths = [6, 18, 10, 8, 28, 24, 16, 18] + [18] * max(0, ncols - 8)
        for i, w in enumerate(widths[:ncols], start=1):
            ws.column_dimensions[get_column_letter(i)].width = min(w, 36)
        ws.row_dimensions[1].height = 18
        ws.row_dimensions[2].height = 32

        # Banner note in last used column header comment area — add subtitle row note
        # (keep sheet clean: put note in A1 comment via identity col empty num cells already)

    if first_sheet:
        # No sections — leave empty placeholder
        default_ws.title = 'No pages'
        default_ws['A1'] = 'No SIF pages from page 5 onward were found.'

    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()


def pagewise_sif_export_cache_stamp(student_ids: Iterable[int], section_keys: Iterable[str] | None = None) -> str:
    """Cache invalidation stamp from latest StudentSifRecord update among these students/pages."""
    ids = list(student_ids)
    if not ids:
        return '0'
    qs = StudentSifRecord.objects.filter(student_id__in=ids)
    if section_keys is not None:
        qs = qs.filter(section_key__in=list(section_keys))
    latest = qs.order_by('-updated_at').values_list('updated_at', flat=True).first()
    if not latest:
        return f'n:{len(ids)}:empty'
    return f'n:{len(ids)}:ts:{latest.isoformat()}'
