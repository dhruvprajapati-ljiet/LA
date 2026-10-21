"""
Mirror Risk student info contact logs into SIF sheets after Save.

Attendance: distributes week-wise logs in global-week order across all
"Phone Call for Less attd" sections (same layout as Fetch from DB, but all pages).

Marks: distributes phase/subject logs across "Phone Call for Poor" / poor-result
sections. Prefer workbook positions 26–29 and 31–34 (nav page numbers): each band is
T1…T4; two bands give two sheets per phase for overflow rows.

Introduction call: writes into SIF page 5 mentor details (Sem-N row from Roman
department semester_name I→Sem-1 … VIII→Sem-8).
"""

from __future__ import annotations

import re
from collections import defaultdict
from datetime import date, datetime

from django.db import transaction

from core.models import Faculty, FacultyAttendance, RiskStudentMentorLog, Student, StudentSifRecord, Department
from core.semester_scope import sif_semester_name_for_department
from core.sqlite_retry import student_sif_record_update_or_create_retry
from core.sif_template import load_sif_sections


def _views():
    """Lazy import to avoid circular imports with core.views."""
    from core import views as v

    return v


def _sif_row_has_call_data(payload: dict, row_num: int) -> bool:
    """True if the row has real call/attendance data (Sem alone does not count as filled)."""
    from core.sif_template import sif_cell_value_is_blank

    for c in (3, 4, 5, 6, 7, 8, 9, 10):
        if not sif_cell_value_is_blank(payload.get(f'R{row_num}C{c}')):
            return True
    return False


def _sif_row_week_num(payload: dict, row_num: int) -> int | None:
    from core.sif_template import sif_cell_value_is_blank

    raw = str(payload.get(f'R{row_num}C6') or '').strip()
    if sif_cell_value_is_blank(raw):
        return None
    try:
        return int(float(raw))
    except (TypeError, ValueError):
        return None


def _pick_sif_slots_for_weeks(
    slot_meta: list[dict],
    sorted_weeks: list[int],
) -> dict[int, dict]:
    """
    Map global week number → slot meta.
    Prefer: existing same-week row → free row after last filled → any free row.
    """
    slot_by_week = {m['week']: m for m in slot_meta if m['week'] is not None}
    occupied_idx = {m['idx'] for m in slot_meta if m['filled']}
    last_filled_idx = max(occupied_idx) if occupied_idx else -1
    free_after = [m for m in slot_meta if m['idx'] > last_filled_idx and not m['filled']]
    free_any = [m for m in slot_meta if not m['filled']]

    used_slot_idx: set[int] = set()
    out: dict[int, dict] = {}
    for gw in sorted_weeks:
        chosen = slot_by_week.get(gw)
        if chosen is not None and chosen['idx'] not in used_slot_idx:
            used_slot_idx.add(chosen['idx'])
            out[gw] = chosen
            continue
        while free_after and free_after[0]['idx'] in used_slot_idx:
            free_after.pop(0)
        if free_after:
            chosen = free_after.pop(0)
            used_slot_idx.add(chosen['idx'])
            out[gw] = chosen
            continue
        while free_any and free_any[0]['idx'] in used_slot_idx:
            free_any.pop(0)
        # Prefer free slots that are still free (gaps before last filled)
        free_any = [m for m in free_any if m['idx'] not in used_slot_idx and not m['filled']]
        if free_any:
            chosen = free_any.pop(0)
            used_slot_idx.add(chosen['idx'])
            out[gw] = chosen
    return out


def _less_attendance_sections(sections: list[dict]) -> list[dict]:
    out = []
    for s in sections:
        label = (s.get('label') or '').lower()
        if 'phone call for less attd' in label or 'phone call for less' in label:
            out.append(s)
    return out


def _poor_marks_sections(sections: list[dict]) -> list[dict]:
    out = []
    for s in sections:
        if _label_is_poor_marks_phone(s.get('label') or ''):
            out.append(s)
    return out


def _label_is_poor_marks_phone(label: str) -> bool:
    low = (label or '').lower()
    if 'phone call for poor' in low:
        return True
    if 'phone call' in low and 'poor' in low and 'result' in low:
        return True
    return False


# SIF nav index (1-based, same order as load_sif_sections) → exam phase for standard workbook.
# Pages 26–29 = first band T1…T4; 31–34 = second band T1…T4 (continuation sheets).
POOR_MARKS_NAV_PHASE: dict[int, str] = {
    26: 'T1',
    27: 'T2',
    28: 'T3',
    29: 'T4',
    31: 'T1',
    32: 'T2',
    33: 'T3',
    34: 'T4',
}


def _phase_from_poor_label(label: str) -> str | None:
    """Map Rslt n in sheet title to T1–T4 (Rslt 1/5 → T1, 2/6 → T2, …)."""
    m = re.search(r'rslt\s*(\d+)', (label or ''), flags=re.I)
    if not m:
        return None
    n = int(m.group(1))
    return ['T1', 'T2', 'T3', 'T4'][(n - 1) % 4]


def _poor_marks_sections_by_nav(sections: list[dict]) -> dict[str, list[dict]] | None:
    """
    Group poor-result phone sheets using fixed nav positions 26–29 and 31–34.
    Returns {T1: [sec26, sec31], T2: [...], ...} or None if no such sheets found.
    """
    by_phase: dict[str, list[tuple[int, dict]]] = defaultdict(list)
    for i, sec in enumerate(sections):
        nav = i + 1
        if nav not in POOR_MARKS_NAV_PHASE:
            continue
        if not _label_is_poor_marks_phone(sec.get('label') or ''):
            continue
        ph = POOR_MARKS_NAV_PHASE[nav]
        by_phase[ph].append((nav, sec))

    if not by_phase:
        return None

    out: dict[str, list[dict]] = {}
    for ph in ['T1', 'T2', 'T3', 'T4']:
        items = by_phase.get(ph) or []
        if not items:
            continue
        items.sort(key=lambda x: x[0])
        out[ph] = [sec for _, sec in items]
    return out or None


def _clear_less_attendance_row_payload(
    out: dict[str, str], editable_keys: set[str], row_num: int
) -> None:
    for col in (3, 4, 5, 6, 7, 8, 9, 10):
        key = f'R{row_num}C{col}'
        if key in editable_keys:
            out[key] = ''


def _clear_poor_marks_row_payload(
    out: dict[str, str], editable_keys: set[str], row_num: int
) -> None:
    # Clear cols 2–9 before refill (col 2 = Sem, filled from current department semester name).
    for col in range(2, 10):
        key = f'R{row_num}C{col}'
        if key in editable_keys:
            out[key] = ''


def _format_mark_for_exam_cell(m) -> str:
    try:
        mf = float(m)
    except (TypeError, ValueError):
        return str(m).strip()
    return str(int(mf)) if mf == int(mf) else f'{mf:.2f}'.rstrip('0').rstrip('.')


def poor_marks_exam_cell_text(
    dept: Department, student: Student, phase: str, subject_name: str
) -> str:
    """
    Exam column: phase plus obtained marks when available, else fixed suffix text.
    Example: "T1 - 6.5 marks" or "T1 - Marks of that exam".
    """
    from django.db.models import Q

    from core.models import StudentMark
    from core.risk_students_excel import _exam_phase_for_term, dual_marks_risk_rows, mentee_phase_fail_rows

    subj = (subject_name or '').strip()
    subj_key = subj.lower()

    rows = dual_marks_risk_rows(dept, [student.id], phase)
    if not rows:
        rows = mentee_phase_fail_rows(dept, [student.id], phase)
    for r in rows:
        rs = (r.get('subject') or '').strip()
        if rs.lower() != subj_key:
            continue
        flags = r.get('risk_flags') or []
        parts = []
        if 'phase' in flags:
            pm = r.get('phase_mark')
            if pm is None:
                pm = r.get('mark')
            if pm is not None:
                parts.append(f'{phase} - {_format_mark_for_exam_cell(pm)} marks')
        if 'cumulative' in flags and r.get('cumulative_mark') is not None:
            cm = _format_mark_for_exam_cell(r['cumulative_mark'])
            ct = r.get('cumulative_threshold')
            if ct is not None:
                parts.append(f'Cum {cm} / {float(ct):g}')
            else:
                parts.append(f'Cum {cm}')
        if parts:
            return ' · '.join(parts)

    # Direct marks table (handles name/code drift vs risk row subject string).
    ep = _exam_phase_for_term(dept, phase)
    if ep and subj:
        sm = (
            StudentMark.objects.filter(student=student, exam_phase=ep)
            .filter(Q(subject__name__iexact=subj) | Q(subject__code__iexact=subj))
            .select_related('subject')
            .first()
        )
        if sm is None and len(subj) >= 3:
            sm = (
                StudentMark.objects.filter(student=student, exam_phase=ep, subject__name__icontains=subj)
                .select_related('subject')
                .first()
            )
        if sm and sm.marks_obtained is not None:
            ms = _format_mark_for_exam_cell(sm.marks_obtained)
            return f'{phase} - {ms} marks'

    return f'{phase} - Marks of that exam'


def _sif_sem_label_for_student(student: Student, dept: Department) -> str:
    """Sem column for this save: current student department’s configured semester name."""
    sem_dept = student.department if getattr(student, 'department_id', None) else dept
    return sif_semester_name_for_department(sem_dept or dept)


def _set_sif_sem_column(
    out: dict,
    editable_keys: set[str],
    row_num: int,
    sem_label: str,
    *,
    force: bool = False,
) -> None:
    """
    Write Sem (col 2). By default only when the row has no semester yet
    (keeps older rows when the student moves to a new academic period).
    Pass force=True for admin bulk fetch with an explicit semester choice.
    """
    if not sem_label:
        return
    key = f'R{row_num}C2'
    if key not in editable_keys:
        return
    if not force and str(out.get(key) or '').strip():
        return
    out[key] = sem_label


SIF_MENTOR_DETAILS_SECTION_KEY = '5_5_mentor_details_u'

# Sem-1 → Excel row R4 … Sem-8 → R11 on mentor details sheet.
_MENTOR_INTRO_SEM_ROW = {n: n + 3 for n in range(1, 9)}
_ROMAN_TO_SEM_NUM = {
    'I': 1,
    'II': 2,
    'III': 3,
    'IV': 4,
    'V': 5,
    'VI': 6,
    'VII': 7,
    'VIII': 8,
}


def semester_label_to_sem_number(raw: str) -> int | None:
    """
    Map departmental admin semester_name (I…VIII, Sem-3, 3, …) to Sem-1…8.
    Used to pick the mentor-introduction row on SIF page 5.
    """
    t = (raw or '').strip().upper()
    if not t:
        return None
    compact = re.sub(r'[\s_\-]+', '', t)
    if compact in _ROMAN_TO_SEM_NUM:
        return _ROMAN_TO_SEM_NUM[compact]
    if compact.isdigit():
        n = int(compact)
        return n if 1 <= n <= 8 else None
    m = re.match(r'^SEM([IVX]+|\d+)$', compact)
    if m:
        tok = m.group(1)
        if tok.isdigit():
            n = int(tok)
            return n if 1 <= n <= 8 else None
        return _ROMAN_TO_SEM_NUM.get(tok)
    # Free text ending with roman / digit (e.g. "SY III")
    m2 = re.search(r'(?:SEM)?([IVX]{1,4}|\d+)\s*$', t)
    if m2:
        tok = m2.group(1)
        if tok.isdigit():
            n = int(tok)
            return n if 1 <= n <= 8 else None
        return _ROMAN_TO_SEM_NUM.get(tok)
    return None


def mentor_intro_excel_row_for_department(dept: Department) -> int | None:
    """Excel row number on page 5 for this department's Roman semester, or None."""
    label = sif_semester_name_for_department(dept)
    n = semester_label_to_sem_number(label)
    if not n:
        return None
    return _MENTOR_INTRO_SEM_ROW.get(n)


def _format_mentor_intro_time_duration(lg: RiskStudentMentorLog) -> str:
    """SIF time column: start (+ end from duration) and minutes, e.g. 11:00 AM TO 11:30 AM (30 Min)."""
    from datetime import timedelta

    start = lg.call_time
    mins = lg.duration_minutes
    if start is None and mins is None:
        return ''
    if start is None:
        return f'({int(mins)} Min)' if mins is not None else ''

    def _ampm(t) -> str:
        return t.strftime('%I:%M %p').lstrip('0')

    start_s = _ampm(start)
    if mins is None or mins <= 0:
        return start_s
    end_dt = datetime.combine(date.today(), start) + timedelta(minutes=int(mins))
    end_s = _ampm(end_dt.time())
    return f'{start_s} TO {end_s} ({int(mins)} Min)'


def sync_sif_from_risk_save(
    student: Student,
    dept: Department,
    faculty: Faculty | None,
    *,
    kind: str,
    phase: str | None = None,
    week_index: int | None = None,
    risk_date=None,
    sem_label_override: str | None = None,
) -> bool:
    """
    Push Risk mentor logs into SIF phone-call sections for this student.
    Returns True if at least one StudentSifRecord was written.
    """
    v = _views()
    if not v.faculty_sif_enabled_for_department(dept):
        return False
    sections = load_sif_sections()
    if not sections:
        return False
    # Batch helps attendance %; still allow SIF write without it (Sem / call fields).
    if kind == RiskStudentMentorLog.KIND_ATTENDANCE_WEEK:
        return _sync_less_attendance(
            student,
            dept,
            faculty,
            sections,
            v,
            phase_filter=phase,
            week_index_filter=week_index,
            sem_label_override=sem_label_override,
        )
    if kind == RiskStudentMentorLog.KIND_ATTENDANCE_DAILY:
        return _sync_less_attendance_daily(
            student,
            dept,
            faculty,
            sections,
            v,
            risk_date=risk_date,
            sem_label_override=sem_label_override,
        )
    if kind == RiskStudentMentorLog.KIND_MARKS_SUBJECT:
        return _sync_poor_marks(
            student,
            dept,
            faculty,
            sections,
            phase_filter=phase,
            sem_label_override=sem_label_override,
        )
    if kind == RiskStudentMentorLog.KIND_INTRODUCTION_CALL:
        return _sync_mentor_introduction_call(
            student,
            dept,
            faculty,
            sections,
        )
    return False


def _sync_mentor_introduction_call(
    student: Student,
    dept: Department,
    faculty: Faculty | None,
    sections: list[dict],
) -> bool:
    """
    Push mentorship introduction call into SIF page 5 (mentor details) Sem-N row.
    Sem row comes from departmental admin semester_name (Roman I→Sem-1 … VIII→Sem-8).
    """
    sec = next((s for s in sections if s.get('key') == SIF_MENTOR_DETAILS_SECTION_KEY), None)
    if not sec:
        return False

    row_num = mentor_intro_excel_row_for_department(dept)
    if not row_num:
        return False

    lg = (
        RiskStudentMentorLog.objects.filter(
            student=student,
            department=dept,
            kind=RiskStudentMentorLog.KIND_INTRODUCTION_CALL,
            phase=RiskStudentMentorLog.PHASE_INTRODUCTION_CALL,
        )
        .order_by('-updated_at')
        .first()
    )
    if not lg:
        return False

    mentor = _faculty_for_student_sync(student, faculty) or faculty
    mentor_short = ''
    mentor_contact = ''
    if mentor:
        mentor_short = (mentor.short_name or mentor.full_name or '').strip()
        mentor_contact = (mentor.mobile_no or '').strip()

    division = ''
    if getattr(student, 'batch', None):
        division = (student.batch.name or '').strip()
    elif getattr(student, 'batch_id', None):
        from core.models import Batch

        b = Batch.objects.filter(pk=student.batch_id).only('name').first()
        division = (b.name or '').strip() if b else ''

    editable_keys = set(sec.get('editable_keys') or [])
    rec = StudentSifRecord.objects.filter(
        student=student, section_key=SIF_MENTOR_DETAILS_SECTION_KEY
    ).first()
    out = dict(rec.payload) if rec and isinstance(rec.payload, dict) else {}

    def set_cell(r: int, c: int, val) -> None:
        key = f'R{r}C{c}'
        if key in editable_keys:
            out[key] = '' if val is None else str(val)

    discuss = (lg.contact_person or '').strip().upper()
    remarks = (lg.remarks or '').strip()
    date_s = lg.call_date.strftime('%d-%m-%Y') if lg.call_date else ''
    time_s = _format_mentor_intro_time_duration(lg)

    # C2 Division · C3 Star/Non-Star · C4 Roll · C5 HOD · C6 Mentor · C7 Contact
    # C8 Date · C9 Time & duration · C10 Discussed with · C11 Parent remarks · C12 Mentor sign
    set_cell(row_num, 2, division)
    set_cell(row_num, 3, 'NA')
    set_cell(row_num, 4, (student.roll_no or '').strip())
    set_cell(row_num, 5, '')
    set_cell(row_num, 6, mentor_short)
    set_cell(row_num, 7, mentor_contact)
    set_cell(row_num, 8, date_s)
    set_cell(row_num, 9, time_s)
    set_cell(row_num, 10, discuss)
    set_cell(row_num, 11, remarks)
    set_cell(row_num, 12, mentor_short)

    with transaction.atomic():
        student_sif_record_update_or_create_retry(
            student=student,
            section_key=SIF_MENTOR_DETAILS_SECTION_KEY,
            defaults={
                'department': dept,
                'section_label': sec.get('label') or '5 MENTOR DETAILS U',
                'payload': out,
                'updated_by': mentor or faculty,
            },
        )
    return True


def _faculty_for_student_sync(student: Student, fallback: Faculty | None = None) -> Faculty | None:
    if getattr(student, 'mentor_id', None):
        return student.mentor
    return fallback


def bulk_sync_less_attendance_to_sif(
    students: list[Student],
    *,
    sem_label_override: str | None = None,
) -> tuple[int, int]:
    """
    Push all less-attendance Risk logs (week + daily) into SIF for scoped students.
    Returns (updated_students, skipped_no_logs).
    """
    v = _views()
    sections = load_sif_sections()
    if not sections:
        return 0, len(students)

    updated = 0
    skipped = 0
    for stu in students:
        dept = stu.department
        if not dept or not v.faculty_sif_enabled_for_department(dept):
            skipped += 1
            continue
        faculty = _faculty_for_student_sync(stu)
        wrote = _sync_less_attendance(
            stu,
            dept,
            faculty,
            sections,
            v,
            sem_label_override=sem_label_override,
        )
        daily_keys = (
            RiskStudentMentorLog.objects.filter(
                student=stu,
                department=dept,
                kind=RiskStudentMentorLog.KIND_ATTENDANCE_DAILY,
            )
            .exclude(subject_name='')
            .values_list('subject_name', flat=True)
            .distinct()
        )
        for raw_key in daily_keys:
            risk_date = _parse_daily_student_key(raw_key or '')
            if not risk_date:
                continue
            if _sync_less_attendance_daily(
                stu,
                dept,
                faculty,
                sections,
                v,
                risk_date=risk_date,
                sem_label_override=sem_label_override,
            ):
                wrote = True
        if wrote:
            updated += 1
        else:
            skipped += 1
    return updated, skipped


def bulk_sync_poor_marks_to_sif(
    students: list[Student],
    *,
    sem_label_override: str | None = None,
) -> tuple[int, int]:
    """
    Push all poor-result Risk logs into SIF for scoped students.
    Returns (updated_students, skipped_no_logs).
    """
    v = _views()
    sections = load_sif_sections()
    if not sections:
        return 0, len(students)

    updated = 0
    skipped = 0
    for stu in students:
        dept = stu.department
        if not dept or not v.faculty_sif_enabled_for_department(dept):
            skipped += 1
            continue
        faculty = _faculty_for_student_sync(stu)
        wrote = _sync_poor_marks(
            stu,
            dept,
            faculty,
            sections,
            sem_label_override=sem_label_override,
        )
        if wrote:
            updated += 1
        else:
            skipped += 1
    return updated, skipped


def _daily_student_key(d: date) -> str:
    return f'DAY||{d.isoformat()}'


def _parse_daily_student_key(raw: str):
    parts = (raw or '').split('||')
    if len(parts) != 2 or parts[0] != 'DAY':
        return None
    try:
        return datetime.strptime(parts[1].strip(), '%Y-%m-%d').date()
    except (TypeError, ValueError):
        return None


def _risk_log_remarks_text(lg: RiskStudentMentorLog) -> str:
    fac = (lg.faculty_remarks or '').strip()
    par = (lg.parent_remarks or '').strip()
    rem = (lg.remarks or '').strip()
    parts = [x for x in (fac, par) if x]
    if parts:
        return ' | '.join(parts)
    return rem


def _risk_log_remarks_for_sif(lg: RiskStudentMentorLog) -> tuple[str, str]:
    """SIF less-attendance phone rows: col 8 = Parents Remarks, col 9 = Faculty Remarks."""
    par = (lg.parent_remarks or '').strip()
    fac = (lg.faculty_remarks or '').strip()
    rem = (lg.remarks or '').strip()
    if not par and not fac and rem:
        par = rem
    return par, fac


def _sync_less_attendance_daily(
    student: Student,
    dept: Department,
    faculty: Faculty | None,
    sections: list[dict],
    v,
    *,
    risk_date,
    sem_label_override: str | None = None,
) -> bool:
    """Push one daily risky-student log into SIF less-attendance phone-call rows."""
    from datetime import date as date_cls

    from core.risk_students_excel import _cum_dates_through_phase_week

    if not risk_date:
        return False
    if isinstance(risk_date, str):
        risk_date = _parse_daily_student_key(f'DAY||{risk_date}') or None
    if not isinstance(risk_date, date_cls):
        return False

    less_secs = _less_attendance_sections(sections)
    if not less_secs:
        return False

    daily_key = _daily_student_key(risk_date)
    lg = (
        RiskStudentMentorLog.objects.filter(
            student=student,
            department=dept,
            kind=RiskStudentMentorLog.KIND_ATTENDANCE_DAILY,
            subject_name=daily_key,
        )
        .order_by('-updated_at')
        .first()
    )
    if not lg:
        return False

    key_date = _parse_daily_student_key(lg.subject_name or '') or risk_date
    gw = v._global_week_no_for_department_date(dept, key_date)
    if not gw:
        return False

    week_map, _, _ = v._student_phase_weeks_and_dates(dept, student.batch)
    phase = (lg.phase or '').strip().upper()
    if phase not in {'T1', 'T2', 'T3', 'T4'}:
        phase = 'T1'
    weeks = week_map.get(phase) or []
    widx = None
    for i, week_dates in enumerate(weeks):
        if key_date in week_dates:
            widx = i
            break
    if widx is None:
        return False

    str_roll = str(student.roll_no)
    mentor_name = ''
    if getattr(student, 'mentor_id', None):
        mentor_name = (student.mentor.short_name or student.mentor.full_name or '').strip()
    if not mentor_name and faculty:
        mentor_name = (faculty.short_name or faculty.full_name or '').strip()

    cancelled_set = v.get_cancelled_lectures_set(dept)
    cum_dates = _cum_dates_through_phase_week(week_map, phase, widx)
    batch_scheduled = set()
    v._add_batch_schedule_pairs_for_attendance(
        dept, student.batch, cum_dates, batch_scheduled, cancelled_set
    )
    batch_att_map = {}
    for att in FacultyAttendance.objects.filter(batch=student.batch, date__in=cum_dates).only(
        'date', 'lecture_slot', 'absent_roll_numbers'
    ):
        batch_att_map[(att.date, att.lecture_slot)] = set(
            x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip()
        )
    held = len(batch_scheduled)
    attended = sum(
        1
        for (d, slot) in batch_scheduled
        if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)]
    )
    pct = round(attended / held * 100, 2) if held else 0
    parent_remarks, faculty_remarks = _risk_log_remarks_for_sif(lg)

    slots: list[tuple[dict, int, int]] = []
    for sec in less_secs:
        srm = sec.get('srno_row_map') or {}
        for sr in sorted(int(x) for x in srm.keys()):
            slots.append((sec, srm[sr], sr))
    slots.sort(key=lambda x: x[2])
    if not slots:
        return False

    rec_map = {
        r.section_key: r
        for r in StudentSifRecord.objects.filter(student=student, section_key__in=[s['key'] for s in less_secs])
    }
    existing_payload_by_key: dict[str, dict] = {}
    for sec in less_secs:
        sk = sec['key']
        rec = rec_map.get(sk)
        existing_payload_by_key[sk] = (
            dict(rec.payload) if rec and isinstance(rec.payload, dict) else {}
        )

    def row_has_data(payload: dict, row_num: int) -> bool:
        return _sif_row_has_call_data(payload, row_num)

    def row_week(payload: dict, row_num: int) -> int | None:
        return _sif_row_week_num(payload, row_num)

    slot_meta = []
    for idx, (sec, row_num, _sr) in enumerate(slots):
        payload = existing_payload_by_key.get(sec['key']) or {}
        slot_meta.append(
            {
                'idx': idx,
                'sec': sec,
                'row': row_num,
                'filled': row_has_data(payload, row_num),
                'week': row_week(payload, row_num),
            }
        )
    occupied_idx = {m['idx'] for m in slot_meta if m['filled']}
    last_filled_idx = max(occupied_idx) if occupied_idx else -1
    free_after = [m for m in slot_meta if m['idx'] > last_filled_idx and not m['filled']]
    free_any = [m for m in slot_meta if not m['filled']]

    def row_call_signature(payload: dict, row_num: int) -> tuple[str, str]:
        date_s = str(payload.get(f'R{row_num}C3') or '').strip()
        time_s = str(payload.get(f'R{row_num}C4') or '').strip()
        return date_s, time_s

    call_date_s = lg.call_date.strftime('%d-%m-%Y') if lg.call_date else ''
    call_time_s = lg.call_time.strftime('%H:%M') if lg.call_time else ''
    call_sig = (call_date_s, call_time_s)

    # Daily calls append new SIF rows; only update when date+time already match (re-save same call).
    assignment: tuple[dict, int] | None = None
    if call_sig != ('', ''):
        for m in slot_meta:
            if not m['filled']:
                continue
            payload = existing_payload_by_key.get(m['sec']['key']) or {}
            if row_call_signature(payload, m['row']) == call_sig:
                assignment = (m['sec'], m['row'])
                break
    if assignment is None:
        if free_after:
            chosen = free_after.pop(0)
            assignment = (chosen['sec'], chosen['row'])
        elif free_any:
            chosen = free_any[0]
            assignment = (chosen['sec'], chosen['row'])

    if not assignment:
        return False

    sec, row_num = assignment
    sk = sec['key']
    editable_keys = set(sec.get('editable_keys') or [])
    out = dict(existing_payload_by_key.get(sk) or {})
    force_sem = bool((sem_label_override or '').strip())
    sem_label = (sem_label_override or '').strip() or _sif_sem_label_for_student(student, dept)

    def set_cell(r: int, c: int, val) -> None:
        key = f'R{r}C{c}'
        if key in editable_keys:
            out[key] = '' if val is None else str(val)

    _set_sif_sem_column(out, editable_keys, row_num, sem_label, force=force_sem)
    set_cell(row_num, 3, lg.call_date.strftime('%d-%m-%Y') if lg.call_date else '')
    set_cell(row_num, 4, lg.call_time.strftime('%H:%M') if lg.call_time else '')
    set_cell(row_num, 5, lg.contact_person or '')
    set_cell(row_num, 6, gw)
    set_cell(row_num, 7, f'{pct:.2f}')
    set_cell(row_num, 8, parent_remarks)
    set_cell(row_num, 9, faculty_remarks)
    set_cell(row_num, 10, mentor_name)

    with transaction.atomic():
        student_sif_record_update_or_create_retry(
            student=student,
            section_key=sk,
            defaults={
                'department': dept,
                'section_label': sec['label'],
                'payload': out,
                'updated_by': faculty,
            },
        )
    return True


def _sync_less_attendance(
    student: Student,
    dept: Department,
    faculty: Faculty | None,
    sections: list[dict],
    v,
    *,
    phase_filter: str | None = None,
    week_index_filter: int | None = None,
    sem_label_override: str | None = None,
) -> bool:
    from core.risk_students_excel import _cum_dates_through_phase_week

    less_secs = _less_attendance_sections(sections)
    if not less_secs:
        return False

    batch = getattr(student, 'batch', None)
    week_map, _, _ = v._student_phase_weeks_and_dates(dept, batch)
    phase_week_offsets = v._get_phase_week_offsets(week_map)
    cancelled_set = v.get_cancelled_lectures_set(dept) if batch else set()

    logs = RiskStudentMentorLog.objects.filter(
        student=student,
        department=dept,
        kind=RiskStudentMentorLog.KIND_ATTENDANCE_WEEK,
    ).order_by('-updated_at')
    if phase_filter in {'T1', 'T2', 'T3', 'T4'}:
        logs = logs.filter(phase=phase_filter)
        # week_index_filter=None means all weeks in this phase (cumulative / All)
        if isinstance(week_index_filter, int) and week_index_filter >= 0:
            logs = logs.filter(week_index=week_index_filter)

    log_by_global_week: dict[int, RiskStudentMentorLog] = {}
    for lg in logs:
        if lg.phase not in phase_week_offsets or lg.week_index is None:
            continue
        gw = phase_week_offsets[lg.phase] + int(lg.week_index) + 1
        if gw not in log_by_global_week:
            log_by_global_week[gw] = lg

    sorted_logs = sorted(log_by_global_week.items(), key=lambda x: x[0])
    if not sorted_logs:
        return False

    str_roll = str(student.roll_no)
    mentor_name = ''
    if getattr(student, 'mentor_id', None):
        mentor_name = (student.mentor.short_name or student.mentor.full_name or '').strip()
    if not mentor_name and faculty:
        mentor_name = (faculty.short_name or faculty.full_name or '').strip()

    slots: list[tuple[dict, int, int]] = []
    for sec in less_secs:
        srm = sec.get('srno_row_map') or {}
        for sr in sorted(int(x) for x in srm.keys()):
            slots.append((sec, srm[sr], sr))
    slots.sort(key=lambda x: x[2])

    if not slots:
        return False

    rec_map = {
        r.section_key: r
        for r in StudentSifRecord.objects.filter(student=student, section_key__in=[s['key'] for s in less_secs])
    }
    existing_payload_by_key: dict[str, dict] = {}
    for sec in less_secs:
        sk = sec['key']
        rec = rec_map.get(sk)
        existing_payload_by_key[sk] = (
            dict(rec.payload) if rec and isinstance(rec.payload, dict) else {}
        )

    slot_meta = []
    for idx, (sec, row_num, _sr) in enumerate(slots):
        payload = existing_payload_by_key.get(sec['key']) or {}
        slot_meta.append(
            {
                'idx': idx,
                'sec': sec,
                'row': row_num,
                'filled': _sif_row_has_call_data(payload, row_num),
                'week': _sif_row_week_num(payload, row_num),
            }
        )

    picked = _pick_sif_slots_for_weeks(slot_meta, [gw for gw, _ in sorted_logs])
    assignments: list[tuple[dict, int, int, RiskStudentMentorLog]] = []
    for gw, lg in sorted_logs:
        chosen = picked.get(gw)
        if not chosen:
            continue
        assignments.append((chosen['sec'], chosen['row'], gw, lg))

    if not assignments:
        return False

    by_sec: dict[str, list[tuple[int, int, RiskStudentMentorLog]]] = {}
    for sec, row_num, gw, lg in assignments:
        by_sec.setdefault(sec['key'], []).append((row_num, gw, lg))

    wrote = False
    force_sem = bool((sem_label_override or '').strip())
    sem_label = (sem_label_override or '').strip() or _sif_sem_label_for_student(student, dept)

    with transaction.atomic():
        for sec in less_secs:
            sk = sec['key']
            rows = by_sec.get(sk, [])
            if not rows:
                continue
            editable_keys = set(sec.get('editable_keys') or [])
            base = dict(existing_payload_by_key.get(sk) or {})
            out = dict(base)

            for row_num, gw, lg in rows:
                if lg.phase not in phase_week_offsets or lg.week_index is None:
                    continue
                weeks = week_map.get(lg.phase, []) or []
                widx = lg.week_index
                pct = 0.0
                if batch and widx is not None and 0 <= widx < len(weeks):
                    cum_dates = _cum_dates_through_phase_week(week_map, lg.phase, widx)
                    batch_scheduled = set()
                    v._add_batch_schedule_pairs_for_attendance(
                        dept, batch, cum_dates, batch_scheduled, cancelled_set
                    )
                    batch_att_map = {}
                    for att in FacultyAttendance.objects.filter(batch=batch, date__in=cum_dates).only(
                        'date', 'lecture_slot', 'absent_roll_numbers'
                    ):
                        batch_att_map[(att.date, att.lecture_slot)] = set(
                            x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip()
                        )
                    held = len(batch_scheduled)
                    attended = sum(
                        1
                        for (d, slot) in batch_scheduled
                        if (d, slot) in batch_att_map and str_roll not in batch_att_map[(d, slot)]
                    )
                    pct = round(attended / held * 100, 2) if held else 0
                parent_remarks, faculty_remarks = _risk_log_remarks_for_sif(lg)

                def set_cell(r: int, c: int, val) -> None:
                    key = f'R{r}C{c}'
                    if key in editable_keys:
                        out[key] = '' if val is None else str(val)

                _set_sif_sem_column(out, editable_keys, row_num, sem_label, force=force_sem)
                set_cell(row_num, 3, lg.call_date.strftime('%d-%m-%Y') if lg.call_date else '')
                set_cell(row_num, 4, lg.call_time.strftime('%H:%M') if lg.call_time else '')
                set_cell(row_num, 5, lg.contact_person or '')
                set_cell(row_num, 6, gw)
                set_cell(row_num, 7, f'{pct:.2f}')
                set_cell(row_num, 8, parent_remarks)
                set_cell(row_num, 9, faculty_remarks)
                set_cell(row_num, 10, mentor_name)

            student_sif_record_update_or_create_retry(
                student=student,
                section_key=sk,
                defaults={
                    'department': dept,
                    'section_label': sec['label'],
                    'payload': out,
                    'updated_by': faculty,
                },
            )
            wrote = True

    return wrote


def _sync_poor_marks(
    student: Student,
    dept: Department,
    faculty: Faculty | None,
    sections: list[dict],
    *,
    phase_filter: str | None = None,
    sem_label_override: str | None = None,
) -> bool:
    poor_secs = _poor_marks_sections(sections)
    if not poor_secs:
        return False

    mentor_name = ''
    if getattr(student, 'mentor_id', None):
        mentor_name = (student.mentor.short_name or student.mentor.full_name or '').strip()
    if not mentor_name and faculty:
        mentor_name = (faculty.short_name or faculty.full_name or '').strip()

    logs_qs = RiskStudentMentorLog.objects.filter(
        student=student,
        department=dept,
        kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
    ).order_by('phase', 'subject_name')
    if phase_filter in {'T1', 'T2', 'T3', 'T4'}:
        logs_qs = logs_qs.filter(phase=phase_filter)
    logs_by_phase: dict[str, list[RiskStudentMentorLog]] = {'T1': [], 'T2': [], 'T3': [], 'T4': []}
    for lg in logs_qs:
        if lg.phase in logs_by_phase:
            logs_by_phase[lg.phase].append(lg)

    # Prefer fixed nav pages 26–29 & 31–34 (T1…T4 × two bands); else infer phase from "Rslt n" in title.
    nav_map = _poor_marks_sections_by_nav(sections)
    if nav_map:
        secs_by_phase: dict[str, list[dict]] = nav_map
    else:
        secs_by_phase = defaultdict(list)
        for sec in poor_secs:
            ph = _phase_from_poor_label(sec.get('label') or '')
            if ph:
                secs_by_phase[ph].append(sec)

    if not secs_by_phase:
        return False

    all_keys = {s['key'] for secs in secs_by_phase.values() for s in secs}
    rec_map = {
        r.section_key: r
        for r in StudentSifRecord.objects.filter(student=student, section_key__in=list(all_keys))
    }

    wrote = False
    force_sem = bool((sem_label_override or '').strip())
    sem_label = (sem_label_override or '').strip() or _sif_sem_label_for_student(student, dept)

    with transaction.atomic():
        for phase in ['T1', 'T2', 'T3', 'T4']:
            sec_list = secs_by_phase.get(phase) or []
            if not sec_list:
                continue
            logs = logs_by_phase.get(phase) or []
            if not logs:
                continue

            slots: list[tuple[dict, int]] = []
            for sec in sec_list:
                srm = sec.get('srno_row_map') or {}
                for sr in sorted(int(x) for x in srm.keys()):
                    slots.append((sec, srm[sr]))

            if not slots:
                continue

            by_sec: dict[str, list[tuple[int, RiskStudentMentorLog]]] = {}
            for i, (sec, row_num) in enumerate(slots):
                if i >= len(logs):
                    break
                sk = sec['key']
                by_sec.setdefault(sk, []).append((row_num, logs[i]))

            for sec in sec_list:
                sk = sec['key']
                if sk not in by_sec:
                    continue
                editable_keys = set(sec.get('editable_keys') or [])
                srm = sec.get('srno_row_map') or {}
                base = {}
                if sk in rec_map and isinstance(rec_map[sk].payload, dict):
                    base = dict(rec_map[sk].payload)
                out = dict(base)

                for row_num in srm.values():
                    _clear_poor_marks_row_payload(out, editable_keys, row_num)

                for row_num, lg in by_sec.get(sk, []):

                    def set_cell(r: int, c: int, val) -> None:
                        key = f'R{r}C{c}'
                        if key in editable_keys:
                            out[key] = '' if val is None else str(val)

                    _set_sif_sem_column(out, editable_keys, row_num, sem_label, force=force_sem)
                    exam_txt = poor_marks_exam_cell_text(
                        dept, student, lg.phase, lg.subject_name or ''
                    )
                    set_cell(row_num, 3, lg.call_date.strftime('%d-%m-%Y') if lg.call_date else '')
                    set_cell(row_num, 4, lg.call_time.strftime('%H:%M') if lg.call_time else '')
                    set_cell(row_num, 5, lg.contact_person or '')
                    set_cell(row_num, 6, exam_txt)
                    set_cell(row_num, 7, lg.subject_name or '')
                    set_cell(row_num, 8, (lg.remarks or '').strip())
                    set_cell(row_num, 9, mentor_name)

                student_sif_record_update_or_create_retry(
                    student=student,
                    section_key=sk,
                    defaults={
                        'department': dept,
                        'section_label': sec['label'],
                        'payload': out,
                        'updated_by': faculty,
                    },
                )
                wrote = True

    return wrote
