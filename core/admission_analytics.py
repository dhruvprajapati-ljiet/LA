"""
Admission intake analytics: branch / faculty / date breakdowns for SIF drafts.
Branch is taken from personal page 1 field \"Engineering Branch\".
"""
from __future__ import annotations

from collections import Counter
from collections.abc import Iterable
from dataclasses import dataclass
from datetime import date, datetime
from typing import Any
from urllib.parse import urlencode

from django.utils import timezone as dj_tz

# Personal info page 1 — Engineering Branch (same column as Download Excel).
ADMISSION_BRANCH_SECTION_KEY = '1_personal_info1_l'
ADMISSION_BRANCH_FIELD_KEY = 'R25C3'

FACULTY_BLANK_LABEL = '(Not set)'
BRANCH_BLANK_LABEL = '(Not set)'


def draft_engineering_branch(draft: object) -> str:
    raw_pl = getattr(draft, 'payloads', None)
    payloads = raw_pl if isinstance(raw_pl, dict) else {}
    sec = payloads.get(ADMISSION_BRANCH_SECTION_KEY)
    if not isinstance(sec, dict):
        return ''
    return str(sec.get(ADMISSION_BRANCH_FIELD_KEY) or '').strip()


def draft_faculty_label(draft: object) -> str:
    return str(getattr(draft, 'faculty_name', None) or '').strip()


def draft_fill_date(draft: object) -> date | None:
    """Calendar day matching History DATE column (approved_at or updated_at)."""
    is_approved = bool(getattr(draft, 'is_approved', False))
    approved_at = getattr(draft, 'approved_at', None)
    updated_at = getattr(draft, 'updated_at', None)
    when = approved_at if (is_approved and approved_at) else updated_at
    if when is None:
        return None
    if isinstance(when, datetime):
        if dj_tz.is_aware(when):
            when = dj_tz.localtime(when)
        return when.date()
    if isinstance(when, date):
        return when
    return None


def _parse_ymd(raw: str) -> date | None:
    s = (raw or '').strip()
    if not s:
        return None
    try:
        return date.fromisoformat(s)
    except ValueError:
        return None


def filter_admission_drafts_for_analytics(
    drafts: Iterable[object],
    *,
    branch: str = '',
    faculty: str = '',
    date_from: str = '',
    date_to: str = '',
) -> list[Any]:
    """Filter drafts by Engineering Branch, faculty name, and/or fill-date range."""
    branch_q = (branch or '').strip()
    faculty_q = (faculty or '').strip()
    d_from = _parse_ymd(date_from)
    d_to = _parse_ymd(date_to)
    out: list[Any] = []
    for d in drafts:
        if branch_q:
            b = draft_engineering_branch(d)
            if branch_q == BRANCH_BLANK_LABEL:
                if b:
                    continue
            elif b.casefold() != branch_q.casefold():
                continue
        if faculty_q:
            f = draft_faculty_label(d)
            if faculty_q == FACULTY_BLANK_LABEL:
                if f:
                    continue
            elif f.casefold() != faculty_q.casefold():
                continue
        if d_from or d_to:
            day = draft_fill_date(d)
            if day is None:
                continue
            if d_from and day < d_from:
                continue
            if d_to and day > d_to:
                continue
        out.append(d)
    return out


@dataclass(frozen=True)
class AnalyticsBucket:
    key: str
    label: str
    count: int
    pending: int
    approved: int
    query: str  # URL query string for downloads (without leading ?)
    share_pct: float = 0.0  # % of intake total
    bar_pct: float = 0.0  # % of top bucket (for bar width)


def _bucket_query(**parts: str) -> str:
    cleaned = {k: v for k, v in parts.items() if v}
    return urlencode(cleaned)


def _with_share(
    items: list[tuple[str, int, int, int, str]],
    *,
    total: int,
) -> list[AnalyticsBucket]:
    """items: (key, count, pending, approved, query)."""
    max_c = max((c for _, c, _, _, _ in items), default=1) or 1
    out: list[AnalyticsBucket] = []
    for key, count, pending, approved, query in items:
        share = round(100.0 * count / total, 1) if total else 0.0
        bar = round(100.0 * count / max_c, 1)
        out.append(
            AnalyticsBucket(
                key=key,
                label=key,
                count=count,
                pending=pending,
                approved=approved,
                query=query,
                share_pct=share,
                bar_pct=bar,
            )
        )
    return out


def build_admission_analytics(drafts: Iterable[object]) -> dict[str, Any]:
    drafts_list = list(drafts)
    total = len(drafts_list)
    pending = sum(1 for d in drafts_list if not getattr(d, 'is_approved', False))
    approved = total - pending
    active_approved = sum(
        1
        for d in drafts_list
        if getattr(d, 'is_approved', False) and getattr(d, 'is_active', True)
    )

    branch_counts: Counter[str] = Counter()
    branch_pending: Counter[str] = Counter()
    branch_approved: Counter[str] = Counter()
    faculty_counts: Counter[str] = Counter()
    faculty_pending: Counter[str] = Counter()
    faculty_approved: Counter[str] = Counter()
    day_counts: Counter[str] = Counter()
    day_pending: Counter[str] = Counter()
    day_approved: Counter[str] = Counter()

    for d in drafts_list:
        is_appr = bool(getattr(d, 'is_approved', False))
        branch = draft_engineering_branch(d) or BRANCH_BLANK_LABEL
        faculty = draft_faculty_label(d) or FACULTY_BLANK_LABEL
        branch_counts[branch] += 1
        faculty_counts[faculty] += 1
        if is_appr:
            branch_approved[branch] += 1
            faculty_approved[faculty] += 1
        else:
            branch_pending[branch] += 1
            faculty_pending[faculty] += 1

        day = draft_fill_date(d)
        if day is not None:
            day_key = day.isoformat()
            day_counts[day_key] += 1
            if is_appr:
                day_approved[day_key] += 1
            else:
                day_pending[day_key] += 1

    branch_raw = [
        (
            name,
            branch_counts[name],
            branch_pending[name],
            branch_approved[name],
            _bucket_query(branch=name),
        )
        for name, _ in branch_counts.most_common()
    ]
    faculty_raw = [
        (
            name,
            faculty_counts[name],
            faculty_pending[name],
            faculty_approved[name],
            _bucket_query(faculty=name),
        )
        for name, _ in faculty_counts.most_common()
    ]
    date_raw: list[tuple[str, int, int, int, str]] = []
    date_labels: dict[str, str] = {}
    for day_key, _ in sorted(day_counts.items(), reverse=True):
        try:
            d_obj = date.fromisoformat(day_key)
            date_labels[day_key] = d_obj.strftime('%d %b %Y')
        except ValueError:
            date_labels[day_key] = day_key
        date_raw.append(
            (
                day_key,
                day_counts[day_key],
                day_pending[day_key],
                day_approved[day_key],
                _bucket_query(date_from=day_key, date_to=day_key),
            )
        )

    branch_buckets = _with_share(branch_raw, total=total)
    faculty_buckets = _with_share(faculty_raw, total=total)
    date_buckets_raw = _with_share(date_raw, total=total)
    date_buckets = [
        AnalyticsBucket(
            key=b.key,
            label=date_labels.get(b.key, b.label),
            count=b.count,
            pending=b.pending,
            approved=b.approved,
            query=b.query,
            share_pct=b.share_pct,
            bar_pct=b.bar_pct,
        )
        for b in date_buckets_raw
    ]

    approved_pct = round(100.0 * approved / total, 1) if total else 0.0
    pending_pct = round(100.0 * pending / total, 1) if total else 0.0

    return {
        'total': total,
        'pending': pending,
        'approved': approved,
        'active_approved': active_approved,
        'approved_pct': approved_pct,
        'pending_pct': pending_pct,
        'branch_count': len(branch_buckets),
        'faculty_count': len(faculty_buckets),
        'branch_buckets': branch_buckets,
        'faculty_buckets': faculty_buckets,
        'date_buckets': date_buckets,
    }


def analytics_export_cache_suffix(
    *,
    branch: str = '',
    faculty: str = '',
    date_from: str = '',
    date_to: str = '',
) -> str:
    parts = [
        f'b:{(branch or "").strip().casefold()[:80]}',
        f'f:{(faculty or "").strip().casefold()[:80]}',
        f'df:{(date_from or "").strip()}',
        f'dt:{(date_to or "").strip()}',
    ]
    return '|'.join(parts)


def admission_analytics_counts_excel_bytes(
    stats: dict[str, Any],
    *,
    intake_name: str = '',
) -> bytes:
    """
    One workbook, three sheets:
    1) Branch-wise counts
    2) Faculty-wise counts
    3) Date-wise counts
    """
    from io import BytesIO

    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = Workbook()
    thin = Side(style='thin', color='FF94A3B8')
    grid = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_header = PatternFill('solid', fgColor='FF1D4ED8')
    fill_alt = PatternFill('solid', fgColor='FFEFF6FF')
    fill_white = PatternFill('solid', fgColor='FFFFFFFF')
    font_header = Font(bold=True, size=11, color='FFFFFFFF', name='Calibri')
    font_title = Font(bold=True, size=13, color='FF0F172A', name='Calibri')
    font_meta = Font(size=10, color='FF64748B', name='Calibri')
    font_data = Font(size=11, color='FF0F172A', name='Calibri')
    font_num = Font(bold=True, size=11, color='FF1D4ED8', name='Calibri')
    al_c = Alignment(horizontal='center', vertical='center')
    al_l = Alignment(horizontal='left', vertical='center', wrap_text=True)

    sheets_spec = [
        (
            'Branch wise',
            'Branch',
            list(stats.get('branch_buckets') or []),
            'Engineering Branch field',
        ),
        (
            'Faculty wise',
            'Faculty name',
            list(stats.get('faculty_buckets') or []),
            'Faculty who filled SIF',
        ),
        (
            'Date wise',
            'Date',
            list(stats.get('date_buckets') or []),
            'SIF fill date (History date)',
        ),
    ]

    first = True
    for title, name_header, buckets, note in sheets_spec:
        if first:
            ws = wb.active
            ws.title = title
            first = False
        else:
            ws = wb.create_sheet(title)

        ws['A1'] = f'Admission analytics · {intake_name or "Intake"}'
        ws['A1'].font = font_title
        ws.merge_cells('A1:F1')
        ws['A2'] = f'{title} counts · {note} · Total SIFs: {stats.get("total", 0)}'
        ws['A2'].font = font_meta
        ws.merge_cells('A2:F2')

        headers = ['Sr. no', name_header, 'Total', 'Pending', 'Approved', 'Share %']
        for ci, h in enumerate(headers, start=1):
            cell = ws.cell(row=4, column=ci, value=h)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = al_c
            cell.border = grid

        for i, b in enumerate(buckets, start=1):
            ri = 4 + i
            row_vals = [
                i,
                b.label,
                b.count,
                b.pending,
                b.approved,
                b.share_pct,
            ]
            for ci, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=ri, column=ci, value=val)
                cell.border = grid
                cell.fill = fill_alt if i % 2 == 0 else fill_white
                if ci == 1:
                    cell.alignment = al_c
                    cell.font = font_data
                elif ci == 2:
                    cell.alignment = al_l
                    cell.font = font_data
                elif ci == 6:
                    cell.alignment = al_c
                    cell.font = font_data
                    cell.number_format = '0.0'
                else:
                    cell.alignment = al_c
                    cell.font = font_num

        ws.column_dimensions['A'].width = 10
        ws.column_dimensions['B'].width = 42
        ws.column_dimensions['C'].width = 12
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 12
        ws.column_dimensions['F'].width = 12
        ws.row_dimensions[1].height = 22
        ws.row_dimensions[4].height = 22
        ws.freeze_panes = 'A5'

    # Summary sheet first? User asked for three sheets: branch, faculty, date — keep that order.
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
