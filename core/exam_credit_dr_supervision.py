"""Multiple supervision blocks for Exam Credit DR (JSON lines + aggregates)."""
from __future__ import annotations

import json
from typing import Any

SESSION_CHOICES = ('Morning', 'Afternoon', 'Evening')
DUTY_CHOICES = ('Assigned', 'Proxy')

LINE_KEYS = (
    'description',
    'assigned_count',
    'session',
    'block_no',
    'room_no',
    'duty_type',
    'proxy_swap_faculty',
    't1_t3_count',
    't4_count',
    'rem_count',
)


def _int(val) -> int:
    try:
        return max(0, int(str(val or '0').strip() or 0))
    except (TypeError, ValueError):
        return 0


def _str(val, *, max_len: int = 500) -> str:
    return str(val or '').strip()[:max_len]


def _norm_session(val: str) -> str:
    raw = _str(val, max_len=40)
    if not raw:
        return ''
    low = raw.lower()
    for choice in SESSION_CHOICES:
        if low == choice.lower():
            return choice
    # soft match legacy free text
    if 'morn' in low:
        return 'Morning'
    if 'after' in low:
        return 'Afternoon'
    if 'even' in low:
        return 'Evening'
    return ''


def _norm_duty(val: str) -> str:
    raw = _str(val, max_len=40)
    if not raw:
        return ''
    low = raw.lower()
    if low.startswith('assign') or low == 'assigned':
        return 'Assigned'
    if 'proxy' in low or 'swap' in low:
        return 'Proxy'
    for choice in DUTY_CHOICES:
        if low == choice.lower():
            return choice
    return ''


def normalize_line(raw: Any) -> dict | None:
    if not isinstance(raw, dict):
        return None
    line = {
        'description': _str(raw.get('description')),
        'assigned_count': _int(raw.get('assigned_count')),
        'session': _norm_session(raw.get('session') or ''),
        'block_no': _str(raw.get('block_no'), max_len=40),
        'room_no': _str(raw.get('room_no'), max_len=40),
        'duty_type': _norm_duty(raw.get('duty_type') or ''),
        'proxy_swap_faculty': _str(raw.get('proxy_swap_faculty'), max_len=120),
        't1_t3_count': _int(raw.get('t1_t3_count')),
        't4_count': _int(raw.get('t4_count')),
        'rem_count': _int(raw.get('rem_count')),
    }
    # Drop completely empty blocks
    if not any(
        (
            line['description'],
            line['assigned_count'],
            line['session'],
            line['block_no'],
            line['room_no'],
            line['duty_type'],
            line['proxy_swap_faculty'],
            line['t1_t3_count'],
            line['t4_count'],
            line['rem_count'],
        )
    ):
        return None
    return line


def normalize_supervision_lines(raw) -> list[dict]:
    if raw is None or raw == '':
        return []
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except Exception:
            return []
    if not isinstance(raw, list):
        return []
    out = []
    for item in raw:
        line = normalize_line(item)
        if line:
            out.append(line)
    return out


def empty_line() -> dict:
    return {k: (0 if k.endswith('_count') else '') for k in LINE_KEYS}


def line_from_legacy_scalars(entry) -> dict | None:
    """Build one supervision line from pre-multi-block scalar fields."""
    if entry is None:
        return None
    raw = {
        'description': getattr(entry, 'supervision_description', '') or '',
        'assigned_count': getattr(entry, 'assigned_supervision_count', 0) or 0,
        'session': getattr(entry, 'session', '') or '',
        'block_no': getattr(entry, 'block_no', '') or '',
        'room_no': getattr(entry, 'room_no', '') or '',
        'duty_type': getattr(entry, 'duty_type', '') or '',
        'proxy_swap_faculty': getattr(entry, 'proxy_swap_faculty', '') or '',
        't1_t3_count': getattr(entry, 'supervision_t1_t3_count', 0) or 0,
        't4_count': getattr(entry, 'supervision_t4_count', 0) or 0,
        'rem_count': getattr(entry, 'supervision_rem_count', 0) or 0,
    }
    return normalize_line(raw)


def lines_from_entry(entry) -> list[dict]:
    if entry is None:
        return []
    lines = normalize_supervision_lines(getattr(entry, 'supervision_lines', None))
    if lines:
        return lines
    legacy = line_from_legacy_scalars(entry)
    return [legacy] if legacy else []


def apply_supervision_lines_to_entry(entry, lines: list[dict]) -> None:
    """Store lines + sync aggregate / legacy scalar fields used by credits & Excel."""
    lines = normalize_supervision_lines(lines)
    entry.supervision_lines = lines

    t1 = t4 = rem = assigned = 0
    descs = []
    sessions = []
    blocks = []
    rooms = []
    duties = []
    proxies = []
    for line in lines:
        t1 += line['t1_t3_count']
        t4 += line['t4_count']
        rem += line['rem_count']
        assigned += line['assigned_count']
        if line['description']:
            descs.append(line['description'])
        if line['session']:
            sessions.append(line['session'])
        if line['block_no']:
            blocks.append(line['block_no'])
        if line['room_no']:
            rooms.append(line['room_no'])
        if line['duty_type']:
            duties.append(line['duty_type'])
        if line['proxy_swap_faculty']:
            proxies.append(line['proxy_swap_faculty'])

    entry.supervision_t1_t3_count = t1
    entry.supervision_t4_count = t4
    entry.supervision_rem_count = rem
    entry.assigned_supervision_count = assigned
    entry.supervision_description = '\n---\n'.join(descs) if descs else ''
    entry.session = ', '.join(dict.fromkeys(sessions)) if sessions else ''
    entry.block_no = ', '.join(dict.fromkeys(blocks)) if blocks else ''
    entry.room_no = ', '.join(dict.fromkeys(rooms)) if rooms else ''
    entry.duty_type = ', '.join(dict.fromkeys(duties)) if duties else ''
    entry.proxy_swap_faculty = ', '.join(dict.fromkeys(proxies)) if proxies else ''


def supervision_line_credit(line: dict) -> float:
    """T1–T3×1 + T4×1.5 + Rem×2 for one block."""
    return (
        float(line.get('t1_t3_count') or 0)
        + float(line.get('t4_count') or 0) * 1.5
        + float(line.get('rem_count') or 0) * 2.0
    )
