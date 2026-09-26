"""Fixed Extra Activity NT DR catalog and credit rules (from portal Excel)."""
from __future__ import annotations

import json
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

OTHERS = '__OTHERS__'
D = Decimal
Q = Decimal('0.0001')


def _q(val: Decimal) -> Decimal:
    return val.quantize(Q, rounding=ROUND_HALF_UP)


def _d(val) -> Decimal:
    try:
        if val is None or val == '':
            return D('0')
        return D(str(val))
    except Exception:
        return D('0')


def _f(val) -> float:
    try:
        return float(val or 0)
    except Exception:
        return 0.0


# Exact rules from Extra Activity DR Details for NT DR (PORTAL) Excel.
EXTRA_ACTIVITY_CATALOG: list[dict[str, Any]] = [{'count_rate': None,
  'count_unit': None,
  'hours_divisor': 2.0,
  'main_head': 'LJ Innovation Village',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/2',
  'sub_head': 'External and Internal mentor allocation to projects'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 2.0,
  'main_head': 'LJ Innovation Village',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/2',
  'sub_head': 'Remuneration of External mentors'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'LJ Innovation Village',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Verification and Update of data'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'LJ Innovation Village',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Coordination with Kella sir (LJ Innovation village Central level team)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'LJ Innovation Village',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Compilation of Project Evaluation sheet'},
 {'count_rate': 0.05,
  'count_unit': 'External mentor',
  'hours_divisor': None,
  'main_head': 'LJ Innovation Village',
  'mode': 'count',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': '0.05 per External mentor',
  'sub_head': 'External mentor invitation related work'},
 {'count_rate': 1.0,
  'count_unit': 'External mentor',
  'hours_divisor': None,
  'main_head': 'LJ Innovation Village',
  'mode': 'count',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': '1 per External mentor',
  'sub_head': 'Internal mentor related work (Coordinate with External mentor, accompany him/her during the stall '
              'visit, Evaluation sheet, file management, phtoto management,etc...)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'LJ Innovation Village',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/3',
  'sub_head': 'Prepare students for media coverage'},
 {'count_rate': 0.25,
  'count_unit': 'Group',
  'hours_divisor': None,
  'main_head': 'LJ Innovation Village',
  'mode': 'count',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': '0.25 per Group',
  'sub_head': 'Internal Guide of LJIV project (Registartion, technical guidance, place project in stall, etc….)'},
 {'count_rate': 0.05,
  'count_unit': 'Group',
  'hours_divisor': None,
  'main_head': 'LJ Innovation Village',
  'mode': 'count',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': '0.05 per Group',
  'sub_head': 'Project Brochure related work'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Sports duty allocation to internal faculties'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Preparation of Sports Event schedule'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'University level coordination for sports activity'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Management on the day of event as per schedule'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Query solving of LJU sports team, HODs, fcaulties and Students'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Budget related work (perpare estimate, allocation of funds, collact quotation & compare prices, '
              'maintain records of expenses & payment, process bills,etc...)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/4',
  'sub_head': 'Registration for sports event (preparation of message, Google form link,etc..)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/4',
  'sub_head': 'Data compilation & Analysis (Data such as Score, winner, certificate, trophy,etc…)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 5.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/5',
  'sub_head': 'Distribution Of Certificate And Trophies'},
 {'count_rate': 0.01,
  'count_unit': 'post',
  'hours_divisor': None,
  'main_head': 'Sports',
  'mode': 'count',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': '0.01 per post',
  'sub_head': 'Social Media Work carried out with Students (Verify, Update, Upload, Share)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Sports',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/3',
  'sub_head': 'Handle allocated sports duty on the day of event per slot'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Preparation Of Audition Schedule for Students & Faculties'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Conduct auditions'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Preparation of even schedule and task allocation for the event'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Coordination with students, faculty members, and agencies, including coordination on the event day'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Budget related work (perpare estimate, allocation of funds, collact quotation & compare prices, '
              'maintain records of expenses & payment, process bills,etc...)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/4',
  'sub_head': 'Registration for cultural event (preparation of message, Google form link,etc..)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/4',
  'sub_head': 'Compilation and maintenance of student entry data'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/4',
  'sub_head': 'Distribution of Passes for the event'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/4',
  'sub_head': 'Event wind up related work'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 5.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/5',
  'sub_head': 'Preparation of practice schedules and ensuring regular student participation in practice sessions'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 5.0,
  'main_head': 'Cultural_NSS_Thalassemia',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/5',
  'sub_head': 'Distribution of Certificates'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 2.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/2',
  'sub_head': 'Allocation of duty for convocation (assign mentors, peon duty,etc…)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 2.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/2',
  'sub_head': 'Preparation of Seating Arrangment for the event'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Compilation of data'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/4',
  'sub_head': 'Preparation of message/schedule'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 5.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/5',
  'sub_head': 'Food coordination'},
 {'count_rate': 0.03,
  'count_unit': 'Student',
  'hours_divisor': None,
  'main_head': 'Convocation',
  'mode': 'count',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': '0.03 per Student',
  'sub_head': 'Goldmedalist Video Recording'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/3',
  'sub_head': 'Preparation for event anchoring and stage hosting'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/3',
  'sub_head': 'Photography (On stage) related work'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Convocation',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/4',
  'sub_head': 'Extra Work on the day of event such as Control/ Guide Students'},
 {'count_rate': 0.45,
  'count_unit': 'student',
  'hours_divisor': None,
  'main_head': 'Convocation',
  'mode': 'count',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': '0.45 per student',
  'sub_head': 'Convocation Mentoring related works (data related to size of convocation dress of mentees, Certificate, '
              'Exit Survey Data Verification,etc...) (15-20 Students per mentor)'},
 {'count_rate': 0.08,
  'count_unit': 'mentor',
  'hours_divisor': None,
  'main_head': 'Convocation',
  'mode': 'count',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': '0.08 per mentor',
  'sub_head': 'Stall/ Class Coordinator (Distribution Certificate & Food, verifcation of distribute/pending '
              'certificates)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 1.0,
  'main_head': 'Campus Infrastructure',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours',
  'sub_head': 'Planning & Design of space such as placement cells, 6th floor classrooms/labs (Prepare AudoCad '
              'drawings)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 2.0,
  'main_head': 'Campus Infrastructure',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/2',
  'sub_head': 'Explain planning & design to higher authority for the approval'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 2.0,
  'main_head': 'Campus Infrastructure',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/2',
  'sub_head': 'Update design as per the requirements'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 2.0,
  'main_head': 'Campus Infrastructure',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/2',
  'sub_head': 'Coordination with various agencies and campus personnel to ensure timely completion of work.'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 4.0,
  'main_head': 'Campus Infrastructure',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/4',
  'sub_head': 'Conducting site visits to inspect and monitor the status of work completion.'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Technical Event_Techventure/Hackathon',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Coordinator',
  'rule_label': 'Hours/3',
  'sub_head': 'Techventure/Hackathon coordination related work'},
 {'count_rate': 0.5,
  'count_unit': 'team',
  'hours_divisor': None,
  'main_head': 'Technical Event_Techventure/Hackathon',
  'mode': 'count',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': '0.5 per team',
  'sub_head': 'Techventure/Hackathon - Mentor for team evaluation (Enter Count of team evaluated) (Credit = 0.5 per '
              'team)'},
 {'count_rate': None,
  'count_unit': None,
  'hours_divisor': 3.0,
  'main_head': 'Technical Event_Techventure/Hackathon',
  'mode': 'hours',
  'requires_description': False,
  'role': 'Faculty',
  'rule_label': 'Hours/3',
  'sub_head': 'Any Other Technical event related work'}]


def _project_root():
    from pathlib import Path
    return Path(__file__).resolve().parents[1]


def _find_excel_path():
    """Prefer newest Extra Activity Excel in project root."""
    root = _project_root()
    matches = sorted(root.glob('Extra Activity DR Details for NT DR*.xlsx'), key=lambda p: p.stat().st_mtime, reverse=True)
    return matches[0] if matches else None


def _parse_hours_cell(val) -> tuple[float | None, str | None]:
    if val is None:
        return None, None
    s = ' '.join(str(val).split())
    if not s or s in ('--', '-', '—'):
        return None, None
    import re
    if re.fullmatch(r'(?i)hours?', s):
        return 1.0, 'Hours'
    m = re.fullmatch(r'(?i)hours?\s*/\s*(\d+(?:\.\d+)?)', s)
    if m:
        div = float(m.group(1))
        label = f'Hours/{int(div) if div == int(div) else div}'
        return div, label
    return None, None


def _parse_count_cell(val) -> tuple[float | None, str | None, str | None]:
    if val is None:
        return None, None, None
    s = ' '.join(str(val).split())
    if not s or s in ('--', '-', '—'):
        return None, None, None
    import re
    m = re.fullmatch(r'(?i)(\d+(?:\.\d+)?)\s*per\s+(.+)', s)
    if not m:
        return None, None, None
    return float(m.group(1)), m.group(2).strip(), s


def load_catalog_from_excel(path=None) -> list[dict[str, Any]] | None:
    """
    Load Extra Activity rules from portal Excel.
    Skips 'Common for NT DR' (Stayback / Attended → use Stay back hours section).
    """
    path = path or _find_excel_path()
    if not path:
        return None
    try:
        import openpyxl
    except Exception:
        return None
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception:
        return None

    skip_sheets = {'Common for NT DR'}
    out: list[dict[str, Any]] = []
    for sheet_name in wb.sheetnames:
        if sheet_name in skip_sheets:
            continue
        ws = wb[sheet_name]
        header_row = None
        for i, row in enumerate(ws.iter_rows(max_row=12, values_only=True), start=1):
            joined = '|'.join(str(c or '') for c in row).lower()
            if 'main head' in joined and 'sub' in joined:
                header_row = i
                break
        if not header_row:
            continue
        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            if not row or row[1] is None or str(row[1]).strip() == '':
                continue
            main = str(row[1]).strip()
            sub = str(row[2] or '').strip()
            role = str(row[3] or '').strip()
            if not sub or not role:
                continue
            hrs_div, hrs_label = _parse_hours_cell(row[4] if len(row) > 4 else None)
            rate, unit, count_label = _parse_count_cell(row[5] if len(row) > 5 else None)
            if hrs_div is not None:
                out.append({
                    'main_head': main,
                    'sub_head': sub,
                    'role': role,
                    'mode': 'hours',
                    'hours_divisor': hrs_div,
                    'count_rate': None,
                    'count_unit': None,
                    'rule_label': hrs_label or f'Hours/{hrs_div}',
                    'requires_description': False,
                })
            elif rate is not None:
                out.append({
                    'main_head': main,
                    'sub_head': sub,
                    'role': role,
                    'mode': 'count',
                    'hours_divisor': None,
                    'count_rate': rate,
                    'count_unit': unit,
                    'rule_label': count_label or f'{rate} per {unit}',
                    'requires_description': False,
                })
    return out or None


_excel_rows = load_catalog_from_excel()
if _excel_rows:
    EXTRA_ACTIVITY_CATALOG = _excel_rows

_catalog_mtime: float | None = None
_catalog_path_str: str | None = None


def refresh_catalog_if_needed() -> list[dict[str, Any]]:
    """Reload from Excel when the file changes (new activities appear in dropdowns)."""
    global EXTRA_ACTIVITY_CATALOG, _catalog_mtime, _catalog_path_str
    path = _find_excel_path()
    if not path:
        return EXTRA_ACTIVITY_CATALOG
    try:
        mtime = path.stat().st_mtime
    except OSError:
        return EXTRA_ACTIVITY_CATALOG
    path_str = str(path)
    if _catalog_mtime == mtime and _catalog_path_str == path_str:
        return EXTRA_ACTIVITY_CATALOG
    loaded = load_catalog_from_excel(path)
    if loaded:
        EXTRA_ACTIVITY_CATALOG = loaded
        _catalog_mtime = mtime
        _catalog_path_str = path_str
    return EXTRA_ACTIVITY_CATALOG


def main_heads() -> list[str]:
    seen = []
    for row in refresh_catalog_if_needed():
        m = row['main_head']
        if m not in seen:
            seen.append(m)
    return seen


def catalog_for_json() -> dict[str, Any]:
    """Frontend payload: main -> sub -> roles -> rule."""
    tree: dict[str, dict[str, dict[str, Any]]] = {}
    for row in refresh_catalog_if_needed():
        m = row['main_head']
        s = row['sub_head']
        r = row['role']
        tree.setdefault(m, {})
        tree[m].setdefault(s, {})
        tree[m][s][r] = {
            'mode': row['mode'],
            'hours_divisor': row['hours_divisor'],
            'count_rate': row['count_rate'],
            'count_unit': row['count_unit'],
            'rule_label': row['rule_label'],
            'requires_description': bool(row.get('requires_description')),
        }
    return {
        'others': OTHERS,
        'main_heads': main_heads(),
        'tree': tree,
    }


def find_rule(main_head: str, sub_head: str, role: str) -> dict[str, Any] | None:
    for row in refresh_catalog_if_needed():
        if row['main_head'] == main_head and row['sub_head'] == sub_head and row['role'] == role:
            return row
    return None


def line_credit(line: dict[str, Any]) -> Decimal:
    """Compute credit for one saved/posted activity line (server-side source of truth)."""
    if not line:
        return D('0')
    main = (line.get('main_head') or '').strip()
    sub = (line.get('sub_head') or '').strip()
    role = (line.get('role') or '').strip()
    if main == OTHERS or sub == OTHERS or role == OTHERS:
        return _q(_d(line.get('direct_credit')))
    rule = find_rule(main, sub, role)
    if not rule:
        return _q(_d(line.get('direct_credit')))
    if rule['mode'] == 'hours':
        div = D(str(rule['hours_divisor'] or 1))
        if div <= 0:
            return D('0')
        return _q(_d(line.get('hours')) / div)
    if rule['mode'] == 'count':
        return _q(_d(line.get('count')) * D(str(rule['count_rate'] or 0)))
    return D('0')


def display_main(line: dict[str, Any]) -> str:
    if line.get('main_head') == OTHERS:
        return (line.get('other_main') or line.get('description') or 'Others').strip() or 'Others'
    return (line.get('main_head') or '').strip()


def display_sub(line: dict[str, Any]) -> str:
    if line.get('sub_head') == OTHERS:
        return (line.get('other_sub') or line.get('description') or 'Others').strip() or 'Others'
    return (line.get('sub_head') or '').strip()


def normalize_lines(raw) -> list[dict[str, Any]]:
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
        if not isinstance(item, dict):
            continue
        main = (item.get('main_head') or '').strip()
        if not main:
            continue
        sub = (item.get('sub_head') or '').strip()
        role = (item.get('role') or '').strip()
        is_other = main == OTHERS or sub == OTHERS or role == OTHERS
        if is_other:
            if not sub:
                sub = OTHERS
            if not role:
                role = OTHERS
        line = {
            'main_head': main,
            'sub_head': sub,
            'role': role,
            'hours': _f(item.get('hours')),
            'count': _f(item.get('count')),
            'direct_credit': _f(item.get('direct_credit')),
            'other_main': (item.get('other_main') or '').strip(),
            'other_sub': (item.get('other_sub') or '').strip(),
            'description': (item.get('description') or '').strip(),
        }
        cr = line_credit(line)
        line['credit'] = float(cr)
        rule = None if is_other else find_rule(main, sub, role)
        if rule:
            line['rule_label'] = rule['rule_label']
            line['mode'] = rule['mode']
            line['count_unit'] = rule.get('count_unit') or ''
        elif is_other:
            line['rule_label'] = 'Direct credit (Others)'
            line['mode'] = 'direct'
            line['count_unit'] = ''
        else:
            line['rule_label'] = ''
            line['mode'] = 'direct'
            line['count_unit'] = ''
        if line['credit'] <= 0 and not line['description'] and not line['other_main'] and not line['other_sub']:
            if line['hours'] <= 0 and line['count'] <= 0 and line['direct_credit'] <= 0:
                continue
        out.append(line)
    return out


def total_extra_activity_credit(raw) -> Decimal:
    return _q(sum((D(str(x.get('credit') or 0)) for x in normalize_lines(raw)), D('0')))


def lines_summary_text(raw) -> str:
    parts = []
    for line in normalize_lines(raw):
        main = display_main(line)
        sub = display_sub(line)
        role = 'Others' if line.get('role') == OTHERS else line.get('role')
        bits = [main or '—', sub or '—', role or '—']
        # Avoid repeating description when it already became the Others label
        desc = (line.get('description') or '').strip()
        if desc and desc not in (main, sub):
            bits.append(f'Remarks: {desc}')
        if line.get('mode') == 'hours':
            bits.append(f"Hours {line.get('hours')} ({line.get('rule_label')})")
        elif line.get('mode') == 'count':
            unit = line.get('count_unit') or 'unit'
            bits.append(f"Count {line.get('count')} {unit} ({line.get('rule_label')})")
        else:
            bits.append('Direct credit')
        bits.append(f"Credit {line.get('credit')}")
        parts.append(' | '.join(str(b) for b in bits if b))
    return '\n'.join(parts)
