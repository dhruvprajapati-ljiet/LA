"""Multi-sheet Excel: low attendance cumulative through each WEEK-n + failed marks; thresholds from risk_policy."""
from __future__ import annotations

from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from datetime import date
from io import BytesIO

from django.db.models import IntegerField
from django.db.models.functions import Cast
from django.utils import timezone
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.models import (
    Department,
    ExamPhase,
    ExamPhaseSubject,
    FacultyAttendance,
    RiskStudentMentorLog,
    Student,
    StudentMark,
)
from core.risk_policy import DEFAULT_MARK_FAIL_BELOW, attendance_risk_min_percent, mark_fail_below_threshold
from core.student_marks_utils import is_marks_status_at_risk

PHASES = ('T1', 'T2', 'T3', 'T4')

HEADER_BLUE = '9BC2E6'
HEADER_YELLOW = 'FFFF99'
MENTOR_PINK = 'F8CBAD'
BAND_ALT = 'DDEBF7'
RISK_OVERALL = 'FFC7CE'  # light red — overall at-risk
RISK_WEEK = 'FFE699'  # gold — week-only at-risk
RISK_BOTH = 'C6EFCE'  # soft green — overall + week
THIN = Side(style='thin')


def _solid_fill(hex_rgb: str) -> PatternFill:
    return PatternFill(start_color=hex_rgb, end_color=hex_rgb, fill_type='solid')


def _paint_merged_row(ws, row: int, ncols: int, fill: PatternFill, font: Font | None = None) -> None:
    """Fill every cell in a merged title row so Excel shows color across the full width."""
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        if font is not None:
            cell.font = font


def _cum_dates_through_phase_week(week_map: dict, phase_ph: str, local_week_idx: int) -> set[date]:
    """Lecture dates from T1 start through end of local_week_idx within phase_ph (prior phases fully included). Matches faculty_mentorship."""
    phases = list(PHASES)
    phase_ph = (phase_ph or 'T1').upper()
    if phase_ph not in phases:
        return set()
    end_pi = phases.index(phase_ph)
    cum: set[date] = set()
    for pi in range(end_pi + 1):
        ph = phases[pi]
        weeks = week_map.get(ph, [])
        if pi < end_pi:
            for w in weeks:
                cum.update(w)
        else:
            for i in range(min(local_week_idx + 1, len(weeks))):
                cum.update(weeks[i])
            break
    return cum


def _mentor_div_roll_sort_key(row: dict) -> tuple:
    return (
        (row.get('mentor') or '').upper(),
        str(row.get('div') or ''),
        str(row.get('roll') or ''),
    )


def _risk_row_phone_fields(student: Student) -> dict[str, str]:
    parent = getattr(student, 'parents_contact_number', None) or ''
    student_ph = getattr(student, 'student_phone_number', None) or ''
    return {
        'parent_phone': str(parent).strip(),
        'student_phone': str(student_ph).strip(),
    }


def _phones_by_student_id_for_export(student_ids: list[int]) -> dict[int, dict[str, str]]:
    """Bulk-load parent/student phones for Excel (always from Student row)."""
    if not student_ids:
        return {}
    want = {int(x) for x in student_ids}
    return {
        s.id: _risk_row_phone_fields(s)
        for s in Student.objects.filter(pk__in=want).only(
            'id', 'parents_contact_number', 'student_phone_number'
        )
    }


def _enrich_risk_rows_with_phones(rows: list[dict]) -> list[dict]:
    """Ensure every export row has parent_phone / student_phone from the database."""
    if not rows:
        return rows
    phone_by_sid = _phones_by_student_id_for_export(
        [r['student_id'] for r in rows if r.get('student_id')]
    )
    for r in rows:
        sid = r.get('student_id')
        if not sid:
            continue
        ph = phone_by_sid.get(int(sid), {})
        if not (r.get('parent_phone') or '').strip():
            r['parent_phone'] = ph.get('parent_phone', '')
        if not (r.get('student_phone') or '').strip():
            r['student_phone'] = ph.get('student_phone', '')
    return rows


def _excel_phone_display(value) -> str:
    """Format phone for Excel as plain text (avoids numeric/scientific display issues)."""
    if value is None:
        return ''
    s = str(value).strip()
    if not s or s.lower() in ('none', 'nan'):
        return ''
    if isinstance(value, float) and value == int(value):
        s = str(int(value))
    return s


def _exam_phase_for_term(dept: Department, term_key: str) -> ExamPhase | None:
    k = (term_key or '').upper()
    ep = ExamPhase.objects.filter(department=dept, name__iexact=k).first()
    if not ep and k == 'T4':
        ep = ExamPhase.objects.filter(department=dept, name__iexact='SEE').first()
    return ep


def _ordered_students(dept: Department) -> list[Student]:
    return list(
        Student.objects.filter(department=dept)
        .select_related('batch', 'mentor', 'department')
        .annotate(roll_no_int=Cast('roll_no', IntegerField()))
        .order_by('batch__name', 'roll_no_int', 'roll_no')
    )


def _batch_att_map_for_dates(batch_ids: set[int], dates: set[date]) -> dict[int, dict[tuple, set]]:
    out: dict[int, dict[tuple, set]] = defaultdict(dict)
    if not dates or not batch_ids:
        return out
    # Range + membership beats huge date__in on SQLite; .only() cuts payload.
    dmin, dmax = min(dates), max(dates)
    qs = (
        FacultyAttendance.objects.filter(
            batch_id__in=batch_ids, date__gte=dmin, date__lte=dmax
        )
        .only('batch_id', 'date', 'lecture_slot', 'absent_roll_numbers')
        .iterator(chunk_size=500)
    )
    for att in qs:
        if att.date not in dates:
            continue
        key = (att.date, att.lecture_slot)
        out[att.batch_id][key] = {
            x.strip() for x in (att.absent_roll_numbers or '').split(',') if x.strip()
        }
    return out


def _cumulative_attendance_risk_rows(
    dept: Department,
    students: list[Student],
    cum_dates: set[date],
) -> list[dict]:
    """Students with overall % below dept attendance risk threshold over scheduled slots on cum_dates."""
    from core.views import _add_batch_schedule_pairs_for_attendance, get_cancelled_lectures_set

    if not cum_dates:
        return []
    att_lim = float(attendance_risk_min_percent(dept))
    ds = cum_dates
    batch_scheduled: dict[int, set] = defaultdict(set)
    batch_by_id: dict[int, object] = {}
    for s in students:
        if s.batch_id and s.batch_id not in batch_by_id:
            batch_by_id[s.batch_id] = s.batch
    cancelled = get_cancelled_lectures_set(dept, date_from=min(ds), date_to=max(ds))
    for bid, batch in batch_by_id.items():
        _add_batch_schedule_pairs_for_attendance(dept, batch, ds, batch_scheduled[bid], cancelled)
    att_map = _batch_att_map_for_dates(set(batch_by_id.keys()), ds)
    rows = []
    for s in students:
        scheduled = {p for p in batch_scheduled.get(s.batch_id, set()) if p[0] in ds}
        if not scheduled:
            continue
        roll = str(s.roll_no).strip()
        held = len(scheduled)
        attended = sum(
            1
            for (d, slot) in scheduled
            if (d, slot) in att_map[s.batch_id] and roll not in att_map[s.batch_id][(d, slot)]
        )
        pct = round(attended / held * 100, 2) if held else 0.0
        if pct < att_lim:
            m = s.mentor
            rows.append(
                {
                    'student_id': s.id,
                    'roll': s.roll_no,
                    'div': s.batch.name if s.batch else '',
                    'branch': dept.name,
                    'enrollment': s.enrollment_no or '',
                    'name': s.name,
                    'attended': attended,
                    'held': held,
                    'pct': pct,
                    'mentor': (m.short_name if m else '') or (m.full_name if m else ''),
                    **_risk_row_phone_fields(s),
                }
            )
    rows.sort(key=_mentor_div_roll_sort_key)
    return rows


def _attendance_stats_for_student_on_dates(
    s: Student,
    batch_scheduled: dict[int, set],
    att_map: dict[int, dict],
    dates_set: set[date],
) -> tuple[int, int, float]:
    """Return (attended, held, pct) for one student on the given lecture dates."""
    if not dates_set:
        return 0, 0, 100.0
    scheduled = {p for p in batch_scheduled.get(s.batch_id, set()) if p[0] in dates_set}
    if not scheduled:
        return 0, 0, 100.0
    roll = str(s.roll_no).strip()
    held = len(scheduled)
    attended = sum(
        1
        for (d, slot) in scheduled
        if (d, slot) in att_map.get(s.batch_id, {})
        and roll not in att_map[s.batch_id][(d, slot)]
    )
    pct = round(attended / held * 100, 2) if held else 100.0
    return attended, held, pct


def dual_attendance_risk_rows(
    dept: Department,
    students: list[Student],
    cum_dates: set[date],
    week_only_dates: set[date],
) -> list[dict]:
    """At-risk rows with overall (cumulative) and/or selected-week-only flags per student."""
    from core.views import _add_batch_schedule_pairs_for_attendance, get_cancelled_lectures_set

    if not students or not cum_dates:
        return []
    att_lim = float(attendance_risk_min_percent(dept))
    all_dates = set(cum_dates)
    if week_only_dates:
        all_dates |= week_only_dates
    batch_scheduled: dict[int, set] = defaultdict(set)
    batch_by_id: dict[int, object] = {}
    for s in students:
        if s.batch_id and s.batch_id not in batch_by_id:
            batch_by_id[s.batch_id] = s.batch
    cancelled = get_cancelled_lectures_set(
        dept, date_from=min(all_dates), date_to=max(all_dates)
    )
    for bid, batch in batch_by_id.items():
        _add_batch_schedule_pairs_for_attendance(dept, batch, all_dates, batch_scheduled[bid], cancelled)
    att_map = _batch_att_map_for_dates(set(batch_by_id.keys()), all_dates)
    rows = []
    for s in students:
        o_att, o_held, o_pct = _attendance_stats_for_student_on_dates(
            s, batch_scheduled, att_map, cum_dates
        )
        w_att, w_held, w_pct = (0, 0, 100.0)
        if week_only_dates:
            w_att, w_held, w_pct = _attendance_stats_for_student_on_dates(
                s, batch_scheduled, att_map, week_only_dates
            )
        flags: list[str] = []
        if o_held and o_pct < att_lim:
            flags.append('overall')
        if week_only_dates and w_held and w_pct < att_lim:
            flags.append('week')
        if not flags:
            continue
        m = s.mentor
        rows.append(
            {
                'student_id': s.id,
                'roll': s.roll_no,
                'div': s.batch.name if s.batch else '',
                'branch': dept.name,
                'enrollment': s.enrollment_no or '',
                'name': s.name,
                'attended': o_att,
                'held': o_held,
                'pct': o_pct,
                'week_attended': w_att,
                'week_held': w_held,
                'week_pct': w_pct,
                'risk_flags': flags,
                'mentor': (m.short_name if m else '') or (m.full_name if m else ''),
                **_risk_row_phone_fields(s),
            }
        )
    rows.sort(key=_mentor_div_roll_sort_key)
    return rows


def _phase_fail_rows_long(dept: Department, term_key: str) -> list[dict]:
    """One row per (student, subject) where mark is below the phase cutoff. Sorted by subject, mentor, div, roll."""
    ep = _exam_phase_for_term(dept, term_key)
    if not ep:
        return []
    fail_lt = float(mark_fail_below_threshold(dept, term_key))
    subjs = list(
        ExamPhaseSubject.objects.filter(exam_phase=ep)
        .select_related('subject')
        .order_by('subject__name')
    )
    subj_ids = [ps.subject_id for ps in subjs]
    marks_qs = StudentMark.objects.filter(exam_phase=ep, subject_id__in=subj_ids).select_related(
        'student', 'student__batch', 'student__mentor', 'subject'
    )
    rows = []
    for m in marks_qs:
        status = (m.marks_status or '').strip().upper()
        status_risk = is_marks_status_at_risk(status)
        if m.marks_obtained is None and not status_risk:
            continue
        if status_risk:
            val = status
        else:
            val = float(m.marks_obtained)
            if val >= fail_lt:
                continue
        s = m.student
        if s.department_id != dept.id:
            continue
        ment = s.mentor
        rows.append(
            {
                'student_id': s.id,
                'roll': s.roll_no,
                'div': s.batch.name if s.batch else '',
                'branch': dept.name,
                'enrollment': s.enrollment_no or '',
                'name': s.name,
                'subject': m.subject.name,
                'mark': val,
                'marks_status': status if status_risk else '',
                'mentor': (ment.short_name if ment else '') or (ment.full_name if ment else ''),
                **_risk_row_phone_fields(s),
            }
        )
    rows.sort(
        key=lambda r: (
            r['subject'].upper(),
            (r['mentor'] or '').upper(),
            str(r['div']),
            str(r['roll']),
        )
    )
    return rows


def _mark_threshold_for_term(dept: Department, term_key: str) -> float:
    """Phase cutoff from institute/department risk criteria (T4 also checks SEE)."""
    k = (term_key or 'T1').upper()
    thr = float(mark_fail_below_threshold(dept, k))
    if k == 'T4':
        thr_see = float(mark_fail_below_threshold(dept, 'SEE'))
        if thr_see != float(DEFAULT_MARK_FAIL_BELOW) or thr == float(DEFAULT_MARK_FAIL_BELOW):
            return thr_see if thr_see != float(DEFAULT_MARK_FAIL_BELOW) else thr
    return thr


def _marks_phase_chain(term_key: str) -> tuple[str, ...]:
    k = (term_key or 'T1').upper()
    if k not in PHASES:
        k = 'T1'
    idx = PHASES.index(k)
    return PHASES[: idx + 1]


def _cumulative_marks_threshold_sum(dept: Department, phase_chain: tuple[str, ...]) -> float:
    return sum(_mark_threshold_for_term(dept, pk) for pk in phase_chain)


def dual_marks_risk_rows(dept: Department, mentee_ids: list[int], term_key: str) -> list[dict]:
    """
    Dual risk (individual + overall) marks rows for one selected phase.

    Per subject: at-risk if mark in selected phase is below that phase cutoff, and/or
    cumulative marks across T1…selected phase are below the sum of phase cutoffs
  (e.g. T2: phase < 9 or T1+T2 < 18; T3: phase < 9 or T1+T2+T3 < 27; T4/SEE likewise).
    """
    if not mentee_ids:
        return []
    tk = (term_key or 'T1').upper()
    if tk not in PHASES:
        tk = 'T1'
    phase_chain = _marks_phase_chain(tk)
    sel_thr = _mark_threshold_for_term(dept, tk)
    cum_thr = _cumulative_marks_threshold_sum(dept, phase_chain)

  # (student_id, subject_id) -> {phase marks/status, subject name, student}
    by_student_subject: dict[tuple[int, int], dict] = {}
    for pk in phase_chain:
        ep = _exam_phase_for_term(dept, pk)
        if not ep:
            continue
        marks_qs = StudentMark.objects.filter(
            exam_phase=ep,
            student_id__in=mentee_ids,
            student__department=dept,
        ).select_related('student', 'student__batch', 'student__mentor', 'subject')
        for m in marks_qs:
            status = (m.marks_status or '').strip().upper()
            status_risk = is_marks_status_at_risk(status)
            if m.marks_obtained is None and not status_risk:
                continue
            key = (m.student_id, m.subject_id)
            bucket = by_student_subject.setdefault(
                key,
                {
                    'student': m.student,
                    'subject': m.subject.name,
                    'marks_by_phase': {},
                    'status_by_phase': {},
                },
            )
            if status_risk:
                bucket['status_by_phase'][pk] = status
                # Count as 0 toward cumulative so AB/UFM still surface as at-risk.
                bucket['marks_by_phase'][pk] = 0.0
            else:
                bucket['marks_by_phase'][pk] = float(m.marks_obtained)

    rows = []
    for (_sid, _subj_id), data in by_student_subject.items():
        marks_by_phase = data.get('marks_by_phase') or {}
        status_by_phase = data.get('status_by_phase') or {}
        if not marks_by_phase and not status_by_phase:
            continue
        cum_sum = sum(marks_by_phase.get(pk, 0.0) for pk in phase_chain)
        phase_status = status_by_phase.get(tk, '')
        phase_mark = None if phase_status else marks_by_phase.get(tk)
        flags: list[str] = []
        if phase_status or (phase_mark is not None and phase_mark < sel_thr):
            flags.append('phase')
        if cum_sum < cum_thr:
            flags.append('cumulative')
        if not flags:
            continue
        s = data['student']
        ment = s.mentor
        if phase_status:
            display_mark = phase_status
            phase_mark_display = phase_status
        else:
            display_mark = phase_mark if phase_mark is not None else marks_by_phase.get(phase_chain[-1])
            phase_mark_display = phase_mark
        rows.append(
            {
                'student_id': s.id,
                'roll': s.roll_no,
                'div': s.batch.name if s.batch else '',
                'branch': dept.name,
                'enrollment': s.enrollment_no or '',
                'name': s.name,
                'subject': data['subject'],
                'mark': display_mark,
                'marks_status': phase_status,
                'phase_mark': phase_mark_display,
                'phase_threshold': sel_thr,
                'cumulative_mark': round(cum_sum, 2),
                'cumulative_threshold': cum_thr,
                'risk_flags': flags,
                'mentor': (ment.short_name if ment else '') or (ment.full_name if ment else ''),
                **_risk_row_phone_fields(s),
            }
        )
    rows.sort(
        key=lambda r: (
            r['subject'].upper(),
            (r['mentor'] or '').upper(),
            str(r['div']),
            str(r['roll']),
        )
    )
    return rows


def mentee_phase_fail_rows(dept: Department, mentee_ids: list[int], term_key: str) -> list[dict]:
    """Fail rows (below phase cutoff) restricted to given mentee student ids."""
    if not mentee_ids:
        return []
    ep = _exam_phase_for_term(dept, term_key)
    if not ep:
        return []
    fail_lt = float(mark_fail_below_threshold(dept, term_key))
    subjs = list(
        ExamPhaseSubject.objects.filter(exam_phase=ep)
        .select_related('subject')
        .order_by('subject__name')
    )
    subj_ids = [ps.subject_id for ps in subjs]
    if not subj_ids:
        return []
    marks_qs = StudentMark.objects.filter(
        exam_phase=ep,
        subject_id__in=subj_ids,
        student_id__in=mentee_ids,
        student__department=dept,
    ).select_related('student', 'student__batch', 'student__mentor', 'subject')
    rows = []
    for m in marks_qs:
        status = (m.marks_status or '').strip().upper()
        status_risk = is_marks_status_at_risk(status)
        if m.marks_obtained is None and not status_risk:
            continue
        if status_risk:
            val = status
        else:
            val = float(m.marks_obtained)
            if val >= fail_lt:
                continue
        s = m.student
        ment = s.mentor
        rows.append(
            {
                'student_id': s.id,
                'roll': s.roll_no,
                'div': s.batch.name if s.batch else '',
                'branch': dept.name,
                'enrollment': s.enrollment_no or '',
                'name': s.name,
                'subject': m.subject.name,
                'mark': val,
                'marks_status': status if status_risk else '',
                'mentor': (ment.short_name if ment else '') or (ment.full_name if ment else ''),
                **_risk_row_phone_fields(s),
            }
        )
    rows.sort(
        key=lambda r: (
            r['subject'].upper(),
            (r['mentor'] or '').upper(),
            str(r['div']),
            str(r['roll']),
        )
    )
    return rows


def _export_contact_cells(log: RiskStudentMentorLog | None) -> tuple[str, str, str, str]:
    if not log:
        return '', '', '', ''
    d = log.call_date.strftime('%d-%m-%Y') if log.call_date else ''
    t = log.call_time.strftime('%H:%M') if log.call_time else ''
    return (log.contact_person or '', d, t, (log.remarks or '').strip())


def _export_log_duration_display(log: RiskStudentMentorLog | None) -> str:
    if not log:
        return ''
    if log.duration_minutes is not None or log.duration_seconds is not None:
        mins = log.duration_minutes if log.duration_minutes is not None else 0
        secs = log.duration_seconds if log.duration_seconds is not None else 0
        return f'{mins}:{secs:02d}'
    return ''


def _export_log_remarks_cells(log: RiskStudentMentorLog | None) -> tuple[str, str]:
    if not log:
        return '', ''
    fac = (log.faculty_remarks or '').strip()
    par = (log.parent_remarks or '').strip()
    if not fac and (log.remarks or '').strip():
        fac = (log.remarks or '').strip()
    return fac, par


def _export_dual_log_cells(log: RiskStudentMentorLog | None) -> tuple[str, str, str, str, str, str, str]:
    """Contact + duration + split remarks + saved-at for dual risk Excel."""
    if not log:
        return '', '', '', '', '', '', ''
    d = log.call_date.strftime('%d-%m-%Y') if log.call_date else ''
    t = log.call_time.strftime('%H:%M') if log.call_time else ''
    fac, par = _export_log_remarks_cells(log)
    return (
        log.contact_person or '',
        d,
        t,
        _export_log_duration_display(log),
        fac,
        par,
        _format_risk_log_saved_at(log),
    )


def _format_risk_log_saved_at(log: RiskStudentMentorLog | None) -> str:
    """Portal save timestamp for Excel (matches daily risky / UI badge)."""
    if not log or not getattr(log, 'updated_at', None):
        return ''
    return timezone.localtime(log.updated_at).strftime('%d-%b-%Y %H:%M')


def _write_mentorship_introduction_call_sheet(
    ws,
    dept: Department,
    students: list[Student],
    *,
    mentor_label: str = '',
) -> None:
    """First sheet of faculty export: one row per mentee with introduction call log (if any)."""
    thin = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    title_fill = PatternFill(start_color=HEADER_BLUE, end_color=HEADER_BLUE, fill_type='solid')
    yellow_fill = PatternFill(start_color=HEADER_YELLOW, end_color=HEADER_YELLOW, fill_type='solid')
    mentor_fill = PatternFill(start_color=MENTOR_PINK, end_color=MENTOR_PINK, fill_type='solid')
    title_font = Font(bold=True, size=14)
    sub_font = Font(bold=True, size=11)
    sem = dept.institute_semester.label if dept.institute_semester_id else ''
    line_a = f'{dept.name} {sem}'.strip() if sem else dept.name
    if mentor_label:
        line_a = f'{line_a} · {mentor_label}'
    line_b = (
        'Mentorship introduction call — one row per assigned mentee. '
        'Total duration = call length in minutes (optional). Same contact fields as attendance/marks risk logs.'
    )
    intro_ph = RiskStudentMentorLog.PHASE_INTRODUCTION_CALL
    want_ids = [s.id for s in students]
    logs = list(
        RiskStudentMentorLog.objects.filter(
            department=dept,
            kind=RiskStudentMentorLog.KIND_INTRODUCTION_CALL,
            phase=intro_ph,
            student_id__in=want_ids,
        )
    )
    log_by_sid = {lg.student_id: lg for lg in logs}

    ws.merge_cells('A1:I1')
    c1 = ws.cell(row=1, column=1, value=line_a)
    c1.fill = title_fill
    c1.font = title_font
    c1.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.merge_cells('A2:I2')
    c2 = ws.cell(row=2, column=1, value=line_b)
    c2.fill = yellow_fill
    c2.font = sub_font
    c2.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    headers = [
        'Student name',
        'Roll',
        'Div',
        'Mentor',
        'Contact person',
        'Date of call',
        'Time',
        'Duration (min)',
        'Remarks',
    ]
    hr = 3
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=hr, column=col, value=h)
        cell.font = Font(bold=True)
        cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if col == 4:
            cell.fill = mentor_fill

    row = hr + 1
    for s in students:
        lg = log_by_sid.get(s.id)
        cont = _export_contact_cells(lg)
        dur = lg.duration_minutes if lg and lg.duration_minutes is not None else ''
        m = s.mentor
        mentor_s = (m.short_name if m else '') or (m.full_name if m else '')
        vals = [
            s.name,
            s.roll_no,
            s.batch.name if s.batch else '',
            mentor_s,
            cont[0],
            cont[1],
            cont[2],
            dur,
            cont[3],
        ]
        for col, v in enumerate(vals, start=1):
            cell = ws.cell(row=row, column=col, value=v)
            cell.border = thin
            if col == 4:
                cell.fill = mentor_fill
            cell.alignment = Alignment(
                horizontal='left' if col in (1, 5, 9) else 'center',
                vertical='center',
                wrap_text=True,
            )
        row += 1

    widths = [28, 10, 8, 14, 14, 14, 10, 14, 36]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if row == hr + 1:
        ws.cell(row=hr + 1, column=1, value='No mentorship students in this export.')


@dataclass
class SheetSpec:
    kind: str
    phase: str
    week_index: int | None = None
    global_week_num: int | None = None


def build_sheet_specs(end_phase: str, end_week_0based: int, week_map: dict) -> list[SheetSpec]:
    from core.views import _get_phase_week_offsets

    phases = list(PHASES)
    end_phase = (end_phase or 'T1').upper()
    if end_phase not in phases:
        end_phase = 'T1'
    end_pi = phases.index(end_phase)
    offsets = _get_phase_week_offsets(week_map)
    specs: list[SheetSpec] = []
    for pi in range(end_pi + 1):
        ph = phases[pi]
        weeks = week_map.get(ph, [])
        if pi < end_pi:
            for wi in range(len(weeks)):
                gw = offsets.get(ph, 0) + wi + 1
                specs.append(SheetSpec('week', ph, wi, gw))
            specs.append(SheetSpec('phase', ph))
        else:
            last_w = min(end_week_0based + 1, len(weeks)) if weeks else 0
            for wi in range(last_w):
                gw = offsets.get(ph, 0) + wi + 1
                specs.append(SheetSpec('week', ph, wi, gw))
            specs.append(SheetSpec('phase', ph))
    return specs


def _apply_week_sheet(
    ws,
    dept: Department,
    semester_label: str,
    global_week_num: int,
    data_rows: list[dict],
    log_by_student: dict[int, RiskStudentMentorLog] | None = None,
    *,
    att_risk_pct: float,
) -> None:
    thin = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    title_fill = PatternFill(start_color=HEADER_BLUE, end_color=HEADER_BLUE, fill_type='solid')
    yellow_fill = PatternFill(start_color=HEADER_YELLOW, end_color=HEADER_YELLOW, fill_type='solid')
    mentor_fill = PatternFill(start_color=MENTOR_PINK, end_color=MENTOR_PINK, fill_type='solid')
    title_font = Font(bold=True, size=14)
    sub_font = Font(bold=True, size=11)

    ws.merge_cells('A1:I1')
    c1 = ws.cell(row=1, column=1, value=f'{dept.name} {semester_label} Compiled Attendance'.strip())
    c1.fill = title_fill
    c1.font = title_font
    c1.alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('J1:M1')
    c2 = ws.cell(
        row=1,
        column=10,
        value=f'WEEK-{global_week_num}: cumulative attendance through this week — students below {att_risk_pct:g}%',
    )
    c2.fill = yellow_fill
    c2.font = sub_font
    c2.alignment = Alignment(horizontal='center', vertical='center')

    headers = [
        'Roll no',
        'Div',
        'BRANCH',
        'Enrollment No',
        'Name',
        'Total Attended',
        'Total Lecture',
        'Overall %',
        'MENTOR NAME',
        'CONTACT PERSON (FATHER/MOTHER)',
        'DATE OF PHONE CALL',
        'TIME',
        'REMARK(reason for Less attendance)',
    ]
    hr = 3
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=hr, column=col, value=h)
        cell.font = Font(bold=True)
        cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if col == 9:
            cell.fill = mentor_fill

    row = hr + 1
    log_by_student = log_by_student or {}
    for r in data_rows:
        sid = r.get('student_id')
        cont = _export_contact_cells(log_by_student.get(sid) if sid is not None else None)
        vals = [
            r['roll'],
            r['div'],
            r['branch'],
            r['enrollment'],
            r['name'],
            r['attended'],
            r['held'],
            r['pct'],
            r['mentor'],
            cont[0],
            cont[1],
            cont[2],
            cont[3],
        ]
        for col, v in enumerate(vals, start=1):
            cell = ws.cell(row=row, column=col, value=v)
            cell.border = thin
            if col == 9:
                cell.fill = mentor_fill
        row += 1

    widths = [10, 8, 14, 16, 28, 14, 14, 10, 12, 22, 16, 12, 28]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _phase_sheet_column_widths(ws) -> None:
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 8
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 32
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 10
    ws.column_dimensions['H'].width = 14
    for c in range(9, 13):
        ws.column_dimensions[get_column_letter(c)].width = 22


def _apply_phase_sheet(
    ws,
    dept: Department,
    semester_label: str,
    term_key: str,
    data_rows: list[dict],
    log_by_marks_key: dict[tuple[int, str], RiskStudentMentorLog] | None = None,
    *,
    mark_fail_below: float,
) -> None:
    """Subject-grouped fail sheet: merged SUBJECT column, MARKS column, alternating band fill (like FAIL_STUDENT template)."""
    thin = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    title_fill = PatternFill(start_color=HEADER_BLUE, end_color=HEADER_BLUE, fill_type='solid')
    band_fills = (
        PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid'),
        PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid'),
    )
    ncols = 12
    end_letter = get_column_letter(ncols)
    ws.merge_cells(f'A1:{end_letter}1')
    c1 = ws.cell(
        row=1,
        column=1,
        value=f'{dept.name} {semester_label} — {term_key}: fail data (marks < {mark_fail_below:g})',
    )
    c1.fill = title_fill
    c1.font = Font(bold=True, size=14)
    c1.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    headers = [
        'Roll no.',
        'Div',
        'BRANCH',
        'Enrollment No',
        'Name',
        'SUBJECT',
        'MARKS',
        'MENTOR NAME',
        'CONTACT PERSON (FATHER/MOTHER)',
        'DATE OF PHONE CALL',
        'TIME',
        'REMARK(REASON FOR FAIL IN EXAM)',
    ]
    hr = 3
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=hr, column=col, value=h)
        cell.font = Font(bold=True)
        cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    _phase_sheet_column_widths(ws)
    if not data_rows:
        return

    log_by_marks_key = log_by_marks_key or {}
    row = hr + 1
    idx = 0
    group_ord = 0
    while idx < len(data_rows):
        subj = data_rows[idx]['subject']
        grp_fill = band_fills[group_ord % 2]
        group_ord += 1
        start_row = row
        while idx < len(data_rows) and data_rows[idx]['subject'] == subj:
            r = data_rows[idx]
            sid = r.get('student_id')
            sk = (sid, r.get('subject') or '') if sid is not None else None
            cont = _export_contact_cells(log_by_marks_key.get(sk) if sk else None)
            for c, v in enumerate(
                [
                    r['roll'],
                    r['div'],
                    r['branch'],
                    r['enrollment'],
                    r['name'],
                    None,
                    r['mark'],
                    r['mentor'],
                    cont[0],
                    cont[1],
                    cont[2],
                    cont[3],
                ],
                start=1,
            ):
                if c == 6:
                    continue
                cell = ws.cell(row=row, column=c, value=v)
                cell.border = thin
                cell.fill = grp_fill
                cell.alignment = Alignment(horizontal='left' if c == 5 else 'center', vertical='center', wrap_text=True)
            idx += 1
            row += 1
        end_row = row - 1
        ws.merge_cells(start_row=start_row, start_column=6, end_row=end_row, end_column=6)
        sc = ws.cell(row=start_row, column=6, value=subj)
        sc.font = Font(bold=True)
        sc.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        sc.border = thin
        sc.fill = grp_fill
        for rr in range(start_row + 1, end_row + 1):
            c6 = ws.cell(row=rr, column=6)
            c6.border = thin
            c6.fill = grp_fill
        if idx < len(data_rows):
            row += 1


def build_risk_students_workbook(
    dept: Department,
    end_phase: str,
    end_week_0based: int,
    *,
    student_ids: list[int] | None = None,
) -> Workbook:
    from core.models import Batch
    from core.views import _compile_phase_weeks_date_objects, _student_phase_weeks_and_dates

    batch = Batch.objects.filter(department=dept).order_by('name').first()
    if batch:
        week_map, _, _ = _student_phase_weeks_and_dates(dept, batch)
    else:
        week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in PHASES}
    specs = build_sheet_specs(end_phase, end_week_0based, week_map)
    students = _ordered_students(dept)
    if student_ids is not None:
        want = {int(x) for x in student_ids}
        students = [s for s in students if s.id in want]
    sem = dept.institute_semester.label if dept.institute_semester_id else ''
    att_pct = float(attendance_risk_min_percent(dept))

    wb = Workbook()
    first = True
    used_titles: set[str] = set()

    for spec in specs:
        if spec.kind == 'week':
            assert spec.week_index is not None and spec.global_week_num is not None
            weeks = week_map.get(spec.phase, [])
            if spec.week_index >= len(weeks):
                continue
            cum = _cum_dates_through_phase_week(week_map, spec.phase, spec.week_index)
            rows = _cumulative_attendance_risk_rows(dept, students, cum)
            title = f'WEEK-{spec.global_week_num}'[:31]
            sids = {r['student_id'] for r in rows}
            logs = list(
                RiskStudentMentorLog.objects.filter(
                    department=dept,
                    kind=RiskStudentMentorLog.KIND_ATTENDANCE_WEEK,
                    phase=spec.phase,
                    week_index=spec.week_index,
                    student_id__in=sids,
                )
            )
            log_by = {lg.student_id: lg for lg in logs}
        else:
            rows = _phase_fail_rows_long(dept, spec.phase)
            title = spec.phase[:31]
            sids = {r['student_id'] for r in rows}
            logs = list(
                RiskStudentMentorLog.objects.filter(
                    department=dept,
                    kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
                    phase=spec.phase,
                    student_id__in=sids,
                )
            )
            log_by_marks = {(lg.student_id, lg.subject_name or ''): lg for lg in logs}

        base_title = title
        n = 2
        while title in used_titles:
            suffix = f'_{n}'
            title = (base_title[: 31 - len(suffix)] + suffix)[:31]
            n += 1
        used_titles.add(title)

        if first:
            ws = wb.active
            ws.title = title
            first = False
        else:
            ws = wb.create_sheet(title=title)

        if spec.kind == 'week':
            _apply_week_sheet(ws, dept, sem, spec.global_week_num, rows, log_by_student=log_by, att_risk_pct=att_pct)
        else:
            _apply_phase_sheet(
                ws,
                dept,
                sem,
                spec.phase,
                rows,
                log_by_marks_key=log_by_marks,
                mark_fail_below=float(mark_fail_below_threshold(dept, spec.phase)),
            )

    if first:
        ws = wb.active
        ws.cell(row=1, column=1, value='No term weeks configured — set Term Phases (T1–T4 dates) first.')

    return wb


def workbook_to_bytes(wb: Workbook) -> bytes:
    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _clone_worksheet_to_workbook(src_ws, target_wb: Workbook, title: str) -> None:
    """Copy one worksheet into target workbook (values + styles + merges + column widths)."""
    base_title = (title or 'Sheet')[:31]
    tab = base_title
    n = 2
    while tab in target_wb.sheetnames:
        suffix = f'_{n}'
        tab = (base_title[: 31 - len(suffix)] + suffix)[:31]
        n += 1
    tgt = target_wb.create_sheet(title=tab)
    for row in src_ws.iter_rows():
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue
            dst = tgt.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                dst.font = copy(cell.font)
                dst.border = copy(cell.border)
                dst.fill = copy(cell.fill)
                dst.number_format = cell.number_format
                dst.protection = copy(cell.protection)
                dst.alignment = copy(cell.alignment)
    for merged in src_ws.merged_cells.ranges:
        tgt.merge_cells(str(merged))
    for col_letter, dim in src_ws.column_dimensions.items():
        if dim.width:
            tgt.column_dimensions[col_letter].width = dim.width
    for row_idx, dim in src_ws.row_dimensions.items():
        if dim.height:
            tgt.row_dimensions[row_idx].height = dim.height


def _unique_sheet_title(wb: Workbook, title: str) -> str:
    base_title = (title or 'Sheet')[:31]
    tab = base_title
    n = 2
    while tab in wb.sheetnames:
        suffix = f'_{n}'
        tab = (base_title[: 31 - len(suffix)] + suffix)[:31]
        n += 1
    return tab


def build_introduction_call_workbook(
    dept: Department,
    mentee_ids: list[int],
    *,
    mentor_label: str = '',
) -> Workbook:
    """Single Introduction call sheet for the given mentees."""
    want = set(int(x) for x in mentee_ids)
    wb = Workbook()
    ws = wb.active
    ws.title = 'Introduction call'[:31]
    students = [s for s in _ordered_students(dept) if s.id in want]
    _write_mentorship_introduction_call_sheet(ws, dept, students, mentor_label=mentor_label)
    return wb


def build_introduction_call_facultywise_workbook(
    dept: Department,
    *,
    mentor_faculty_ids: list[int] | None = None,
) -> Workbook:
    """One sheet per mentor: Introduction call rows for that mentor's mentees."""
    from core.models import Faculty
    from core.views import faculty_ids_equivalent_for_portal

    wb = Workbook()
    default_ws = wb.active
    wb.remove(default_ws)
    mentors_qs = Faculty.objects.filter(department=dept).order_by('short_name', 'full_name', 'pk')
    if mentor_faculty_ids is not None:
        mentors_qs = mentors_qs.filter(pk__in=mentor_faculty_ids)

    for m in mentors_qs:
        equiv = list(faculty_ids_equivalent_for_portal(m))
        students = list(
            Student.objects.filter(department=dept, mentor_id__in=equiv)
            .select_related('batch', 'mentor', 'department')
            .annotate(roll_no_int=Cast('roll_no', IntegerField()))
            .order_by('batch__name', 'roll_no_int', 'roll_no')
        )
        if not students:
            continue
        mentor_lbl = (m.short_name or m.full_name or str(m.pk)).strip()
        ws = wb.create_sheet(title=_unique_sheet_title(wb, mentor_lbl))
        _write_mentorship_introduction_call_sheet(
            ws, dept, students, mentor_label=f'Mentor: {mentor_lbl}'
        )

    if not wb.sheetnames:
        ws = wb.create_sheet('Introduction call')
        ws.cell(
            row=1,
            column=1,
            value='No mentors with assigned mentees for introduction call export.',
        )
    return wb


def build_classic_risk_facultywise_workbook(
    dept: Department,
    end_phase: str,
    end_week_0based: int,
    *,
    mentor_faculty_ids: list[int] | None = None,
) -> Workbook:
    """One sheet per mentor: Student_wise layout (attendance weeks + phase marks through selection)."""
    from core.models import Faculty
    from core.views import faculty_ids_equivalent_for_portal

    wb = Workbook()
    default_ws = wb.active
    wb.remove(default_ws)
    mentors_qs = Faculty.objects.filter(department=dept).order_by('short_name', 'full_name', 'pk')
    if mentor_faculty_ids is not None:
        mentors_qs = mentors_qs.filter(pk__in=mentor_faculty_ids)

    for m in mentors_qs:
        equiv = list(faculty_ids_equivalent_for_portal(m))
        mentee_ids = list(
            Student.objects.filter(department=dept, mentor_id__in=equiv).values_list('id', flat=True)
        )
        if not mentee_ids:
            continue
        mentor_lbl = (m.short_name or m.full_name or str(m.pk)).strip()
        sub_wb = build_faculty_risk_studentwise_workbook(
            dept,
            end_phase,
            end_week_0based,
            mentee_ids,
            mentor_label=f'Mentor: {mentor_lbl}',
        )
        if 'Student_wise' in sub_wb.sheetnames:
            _clone_worksheet_to_workbook(sub_wb['Student_wise'], wb, mentor_lbl)

    if not wb.sheetnames:
        ws = wb.create_sheet('Risk_logs')
        ws.cell(row=1, column=1, value='No at-risk rows for any mentor on this selection.')
    return wb


def build_faculty_risk_studentwise_workbook(
    dept: Department,
    end_phase: str,
    end_week_0based: int,
    mentee_ids: list[int],
    *,
    mentor_label: str = '',
) -> Workbook:
    """Sheet 1: Introduction call (all mentees). Sheet 2: at-risk blocks (attendance weeks + failed marks) through selected phase/week."""
    from core.models import Batch
    from core.views import _compile_phase_weeks_date_objects, _student_phase_weeks_and_dates

    want = set(int(x) for x in mentee_ids)
    wb = Workbook()
    ws_intro = wb.active
    ws_intro.title = 'Introduction call'[:31]

    batch = Batch.objects.filter(department=dept).order_by('name').first()
    if batch:
        week_map, _, _ = _student_phase_weeks_and_dates(dept, batch)
    else:
        week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in PHASES}
    specs = build_sheet_specs(end_phase, end_week_0based, week_map)
    students = [s for s in _ordered_students(dept) if s.id in want]
    _write_mentorship_introduction_call_sheet(ws_intro, dept, students, mentor_label=mentor_label)

    ws = wb.create_sheet('Student_wise', 1)
    if not students:
        ws.cell(row=1, column=1, value='No mentees selected for this export.')
        return wb

    sem = dept.institute_semester.label if dept.institute_semester_id else ''
    blocks: dict[int, list[dict]] = defaultdict(list)

    for spec in specs:
        if spec.kind == 'week':
            assert spec.week_index is not None and spec.global_week_num is not None
            weeks = week_map.get(spec.phase, [])
            if spec.week_index >= len(weeks):
                continue
            cum = _cum_dates_through_phase_week(week_map, spec.phase, spec.week_index)
            rows = _cumulative_attendance_risk_rows(dept, students, cum)
            sids = {r['student_id'] for r in rows}
            logs = list(
                RiskStudentMentorLog.objects.filter(
                    department=dept,
                    kind=RiskStudentMentorLog.KIND_ATTENDANCE_WEEK,
                    phase=spec.phase,
                    week_index=spec.week_index,
                    student_id__in=sids,
                )
            )
            log_by = {lg.student_id: lg for lg in logs}
            for r in rows:
                sid = r['student_id']
                cont = _export_contact_cells(log_by.get(sid))
                wk_local = spec.week_index + 1
                blocks[sid].append(
                    {
                        'kind': 'attendance',
                        'period': f'WEEK-{spec.global_week_num} ({spec.phase} week {wk_local})',
                        'roll': r['roll'],
                        'div': r['div'],
                        'mentor': r['mentor'],
                        'attended': r['attended'],
                        'held': r['held'],
                        'pct': r['pct'],
                        'subject': '',
                        'mark': '',
                        'contact': cont[0],
                        'date': cont[1],
                        'time': cont[2],
                        'remarks': cont[3],
                    }
                )
        else:
            rows = [x for x in _phase_fail_rows_long(dept, spec.phase) if x.get('student_id') in want]
            sids = {r['student_id'] for r in rows}
            logs = list(
                RiskStudentMentorLog.objects.filter(
                    department=dept,
                    kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
                    phase=spec.phase,
                    student_id__in=sids,
                )
            )
            log_by_marks = {(lg.student_id, lg.subject_name or ''): lg for lg in logs}
            for r in rows:
                sid = r['student_id']
                subj = r.get('subject') or ''
                sk = (sid, subj)
                cont = _export_contact_cells(log_by_marks.get(sk))
                mk = r['mark']
                mk_thr = float(mark_fail_below_threshold(dept, spec.phase))
                blocks[sid].append(
                    {
                        'kind': 'marks',
                        'period': f'{spec.phase} (marks < {mk_thr:g})',
                        'roll': r['roll'],
                        'div': r['div'],
                        'mentor': r['mentor'],
                        'attended': '',
                        'held': '',
                        'pct': '',
                        'subject': subj,
                        'mark': mk,
                        'contact': cont[0],
                        'date': cont[1],
                        'time': cont[2],
                        'remarks': cont[3],
                    }
                )

    thin = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    title_fill = PatternFill(start_color=HEADER_BLUE, end_color=HEADER_BLUE, fill_type='solid')
    yellow_fill = PatternFill(start_color=HEADER_YELLOW, end_color=HEADER_YELLOW, fill_type='solid')
    mentor_fill = PatternFill(start_color=MENTOR_PINK, end_color=MENTOR_PINK, fill_type='solid')
    title_font = Font(bold=True, size=14)
    sub_font = Font(bold=True, size=11)

    line_a = f'{dept.name} {sem}'.strip() if sem else dept.name
    if mentor_label:
        line_a = f'{line_a} · {mentor_label}'
    att_line = float(attendance_risk_min_percent(dept))
    line_b = (
        f'Through {end_phase} week {end_week_0based + 1} — at-risk only: attendance cumulative < {att_line:g}% '
        f'and/or marks below each phase cutoff; merged names, one row per week or failed subject.'
    )

    ws.merge_cells('A1:O1')
    c1 = ws.cell(row=1, column=1, value=line_a)
    c1.fill = title_fill
    c1.font = title_font
    c1.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.merge_cells('A2:O2')
    c2 = ws.cell(row=2, column=1, value=line_b)
    c2.fill = yellow_fill
    c2.font = sub_font
    c2.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    headers = [
        'Student name',
        'Roll',
        'Div',
        'Mentor',
        'Type',
        'Period / subject context',
        'Attended',
        'Held',
        'Overall %',
        'Subject',
        'Mark',
        'Contact person',
        'Date of call',
        'Time',
        'Remarks',
    ]
    hr = 3
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=hr, column=col, value=h)
        cell.font = Font(bold=True)
        cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if col == 4:
            cell.fill = mentor_fill

    row = hr + 1
    for s in students:
        br = blocks.get(s.id) or []
        if not br:
            continue
        start_merge = row
        for item in br:
            typ = 'Attendance' if item['kind'] == 'attendance' else 'Marks'
            vals = [
                None,
                item['roll'],
                item['div'],
                item['mentor'],
                typ,
                item['period'],
                item['attended'],
                item['held'],
                item['pct'],
                item['subject'],
                item['mark'],
                item['contact'],
                item['date'],
                item['time'],
                item['remarks'],
            ]
            for col, v in enumerate(vals, start=1):
                if col == 1:
                    continue
                cell = ws.cell(row=row, column=col, value=v)
                cell.border = thin
                if col == 4:
                    cell.fill = mentor_fill
                cell.alignment = Alignment(
                    horizontal='left' if col in (5, 6, 10, 15) else 'center',
                    vertical='center',
                    wrap_text=True,
                )
            row += 1
        end_merge = row - 1
        top = ws.cell(row=start_merge, column=1, value=s.name)
        top.border = thin
        top.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        top.font = Font(bold=True)
        if end_merge > start_merge:
            ws.merge_cells(start_row=start_merge, start_column=1, end_row=end_merge, end_column=1)
        for rr in range(start_merge + 1, end_merge + 1):
            ws.cell(row=rr, column=1).border = thin

    widths = [26, 10, 8, 14, 12, 28, 10, 10, 10, 22, 8, 14, 14, 10, 36]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if row == hr + 1:
        ws.cell(row=hr + 1, column=1, value='No at-risk rows through this phase/week for these mentees.')

    return wb


def _apply_dual_risk_sheet(
    ws,
    dept: Department,
    semester_label: str,
    *,
    global_week_num: int,
    phase: str,
    week_local: int,
    data_rows: list[dict],
    log_by_student: dict[int, RiskStudentMentorLog] | None = None,
    att_risk_pct: float,
    mentor_label: str = '',
) -> None:
    """One row per student: Overall / Week badges, both attendance stats, contact log."""
    thin = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    title_fill = _solid_fill(HEADER_BLUE)
    yellow_fill = _solid_fill(HEADER_YELLOW)
    mentor_fill = _solid_fill(MENTOR_PINK)
    header_fill = _solid_fill(HEADER_YELLOW)
    band_fills = (_solid_fill('FFFFFF'), _solid_fill(BAND_ALT))
    overall_fill = _solid_fill(RISK_OVERALL)
    week_fill = _solid_fill(RISK_WEEK)
    both_fill = _solid_fill(RISK_BOTH)
    title_font = Font(bold=True, size=14)
    sub_font = Font(bold=True, size=11)
    ncols = 19

    line_a = f'{dept.name} {semester_label}'.strip() if semester_label else dept.name
    if mentor_label:
        line_a = f'{line_a} · {mentor_label}'
    line_b = (
        f'WEEK-{global_week_num} ({phase} week {week_local}) — below {att_risk_pct:g}%: '
        f'Overall = cumulative through this week; Week = that week only. '
        f'Badges: Overall / Week (either or both).'
    )

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c1 = ws.cell(row=1, column=1, value=line_a)
    c1.font = title_font
    c1.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    _paint_merged_row(ws, 1, ncols, title_fill, title_font)

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c2 = ws.cell(row=2, column=1, value=line_b)
    c2.font = sub_font
    c2.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    _paint_merged_row(ws, 2, ncols, yellow_fill, sub_font)

    headers = [
        'Roll',
        'Div',
        'Enrollment',
        'Name',
        'Risk badges',
        'Overall attended',
        'Overall held',
        'Overall %',
        'Week attended',
        'Week held',
        'Week %',
        'Mentor',
        'Contact person',
        'Date of call',
        'Time',
        'Call duration',
        'Faculty remarks',
        'Parent remarks',
        'Saved at',
    ]
    hr = 3
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=hr, column=col, value=h)
        cell.font = Font(bold=True)
        cell.border = thin
        cell.fill = mentor_fill if col == 12 else header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    row = hr + 1
    log_by_student = log_by_student or {}
    for ri, r in enumerate(data_rows):
        sid = r.get('student_id')
        flags = r.get('risk_flags') or []
        has_overall = 'overall' in flags
        has_week = 'week' in flags
        badge_parts = []
        if has_overall:
            badge_parts.append('Overall')
        if has_week:
            badge_parts.append(f'Week {global_week_num}')
        badges = ' + '.join(badge_parts) if badge_parts else '—'
        if has_overall and has_week:
            row_fill = both_fill
        elif has_overall:
            row_fill = overall_fill
        elif has_week:
            row_fill = week_fill
        else:
            row_fill = band_fills[ri % 2]
        lg = log_by_student.get(sid) if sid is not None else None
        contact, call_d, call_t, duration, fac_rem, par_rem, saved_at = _export_dual_log_cells(lg)
        vals = [
            r.get('roll'),
            r.get('div'),
            r.get('enrollment'),
            r.get('name'),
            badges,
            r.get('attended') if has_overall else '',
            r.get('held') if has_overall else '',
            r.get('pct') if has_overall else '',
            r.get('week_attended') if has_week else '',
            r.get('week_held') if has_week else '',
            r.get('week_pct') if has_week else '',
            r.get('mentor'),
            contact,
            call_d,
            call_t,
            duration,
            fac_rem,
            par_rem,
            saved_at,
        ]
        for col, v in enumerate(vals, start=1):
            cell = ws.cell(row=row, column=col, value=v)
            cell.border = thin
            cell.fill = mentor_fill if col == 12 else row_fill
            cell.alignment = Alignment(
                horizontal='left' if col in (4, 5, 13, 16, 17, 18) else 'center',
                vertical='center',
                wrap_text=True,
            )
            if col == 5:
                cell.font = Font(bold=True)
            if col == 8 and has_overall:
                cell.font = Font(bold=True, color='9C0006')
            if col == 11 and has_week:
                cell.font = Font(bold=True, color='9C5700')
        row += 1

    widths = [10, 8, 16, 26, 16, 12, 12, 10, 12, 12, 10, 14, 14, 14, 10, 12, 28, 28, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 36

    if row == hr + 1:
        ws.cell(row=hr + 1, column=1, value='No at-risk rows for this selection.')


def _dual_risk_students_for_export(dept: Department, student_ids: list[int] | None) -> list[Student]:
    qs = Student.objects.filter(department=dept).select_related('batch', 'mentor')
    if student_ids is not None:
        want = {int(x) for x in student_ids}
        qs = qs.filter(id__in=want)
    return list(
        qs.annotate(roll_no_int=Cast('roll_no', IntegerField())).order_by(
            'batch__name', 'roll_no_int', 'roll_no'
        )
    )


def _dual_risk_logs_for_rows(
    dept: Department,
    phase: str,
    week_index: int,
    rows: list[dict],
) -> dict[int, RiskStudentMentorLog]:
    sids = [r['student_id'] for r in rows if r.get('student_id')]
    if not sids:
        return {}
    logs = RiskStudentMentorLog.objects.filter(
        department=dept,
        kind=RiskStudentMentorLog.KIND_ATTENDANCE_WEEK,
        phase=phase,
        week_index=week_index,
        student_id__in=sids,
    )
    return {lg.student_id: lg for lg in logs}


def build_dual_risk_weekwise_workbook(
    dept: Department,
    end_phase: str,
    end_week_0based: int,
    *,
    student_ids: list[int] | None = None,
    mentor_label: str = '',
) -> Workbook:
    """One sheet per WEEK-n through selection; dual Overall + Week-only at-risk on each sheet."""
    from core.models import Batch
    from core.views import _compile_phase_weeks_date_objects, _student_phase_weeks_and_dates

    batch = Batch.objects.filter(department=dept).order_by('name').first()
    if batch:
        week_map, _, _ = _student_phase_weeks_and_dates(dept, batch)
    else:
        week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in PHASES}
    specs = [s for s in build_sheet_specs(end_phase, end_week_0based, week_map) if s.kind == 'week']
    students = _dual_risk_students_for_export(dept, student_ids)
    sem = dept.institute_semester.label if dept.institute_semester_id else ''
    att_pct = float(attendance_risk_min_percent(dept))

    wb = Workbook()
    first = True
    used_titles: set[str] = set()

    for spec in specs:
        assert spec.week_index is not None and spec.global_week_num is not None
        weeks = week_map.get(spec.phase, [])
        if spec.week_index >= len(weeks):
            continue
        cum = _cum_dates_through_phase_week(week_map, spec.phase, spec.week_index)
        week_only = set(weeks[spec.week_index])
        rows = dual_attendance_risk_rows(dept, students, cum, week_only)
        log_by = _dual_risk_logs_for_rows(dept, spec.phase, spec.week_index, rows)

        title = f'WEEK-{spec.global_week_num}'[:31]
        base_title = title
        n = 2
        while title in used_titles:
            suffix = f'_{n}'
            title = (base_title[: 31 - len(suffix)] + suffix)[:31]
            n += 1
        used_titles.add(title)

        if first:
            ws = wb.active
            ws.title = title
            first = False
        else:
            ws = wb.create_sheet(title=title)

        _apply_dual_risk_sheet(
            ws,
            dept,
            sem,
            global_week_num=spec.global_week_num,
            phase=spec.phase,
            week_local=spec.week_index + 1,
            data_rows=rows,
            log_by_student=log_by,
            att_risk_pct=att_pct,
            mentor_label=mentor_label,
        )

    if first:
        ws = wb.active
        ws.title = 'Dual_risk'
        ws.cell(row=1, column=1, value='No term weeks configured — set Term Phases (T1–T4 dates) first.')

    return wb


def build_dual_risk_facultywise_workbook(
    dept: Department,
    end_phase: str,
    end_week_0based: int,
    *,
    mentor_faculty_ids: list[int] | None = None,
) -> Workbook:
    """One sheet per mentor for the selected phase/week dual at-risk list."""
    from core.models import Batch, Faculty
    from core.views import _compile_phase_weeks_date_objects, _student_phase_weeks_and_dates

    batch = Batch.objects.filter(department=dept).order_by('name').first()
    if batch:
        week_map, _, _ = _student_phase_weeks_and_dates(dept, batch)
    else:
        week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in PHASES}
    end_phase = (end_phase or 'T1').upper()
    weeks = week_map.get(end_phase, [])
    if not weeks:
        wb = Workbook()
        ws = wb.active
        ws.title = 'Dual_risk'
        ws.cell(row=1, column=1, value='No weeks configured for this phase.')
        return wb
    wi = max(0, min(end_week_0based, len(weeks) - 1))
    from core.views import _get_phase_week_offsets

    offsets = _get_phase_week_offsets(week_map)
    global_week_num = offsets.get(end_phase, 0) + wi + 1
    cum = _cum_dates_through_phase_week(week_map, end_phase, wi)
    week_only = set(weeks[wi])
    sem = dept.institute_semester.label if dept.institute_semester_id else ''
    att_pct = float(attendance_risk_min_percent(dept))

    students_qs = Student.objects.filter(department=dept, mentor__isnull=False).select_related(
        'batch', 'mentor'
    )
    if mentor_faculty_ids is not None:
        students_qs = students_qs.filter(mentor_id__in=mentor_faculty_ids)
    students = list(students_qs)
    by_mentor: dict[int, list[Student]] = defaultdict(list)
    for s in students:
        if s.mentor_id:
            by_mentor[int(s.mentor_id)].append(s)

    wb = Workbook()
    default_ws = wb.active
    wb.remove(default_ws)
    used_titles: set[str] = set()

    mentor_ids = sorted(by_mentor.keys())
    mentors = {
        m.id: m
        for m in Faculty.objects.filter(id__in=mentor_ids).only('id', 'short_name', 'full_name')
    }

    for mid in mentor_ids:
        mentees = by_mentor[mid]
        rows = dual_attendance_risk_rows(dept, mentees, cum, week_only)
        if not rows:
            continue
        m = mentors.get(mid)
        tab = ((m.short_name if m else None) or (m.full_name if m else None) or f'Mentor_{mid}').strip()
        tab = tab[:31]
        base_tab = tab
        n = 2
        while tab in used_titles:
            suffix = f'_{n}'
            tab = (base_tab[: 27 - len(suffix)] + suffix)[:31]
            n += 1
        used_titles.add(tab)
        ws = wb.create_sheet(title=tab)
        mentor_lbl = (m.short_name if m else '') or (m.full_name if m else '') or f'Mentor {mid}'
        log_by = _dual_risk_logs_for_rows(dept, end_phase, wi, rows)
        _apply_dual_risk_sheet(
            ws,
            dept,
            sem,
            global_week_num=global_week_num,
            phase=end_phase,
            week_local=wi + 1,
            data_rows=rows,
            log_by_student=log_by,
            att_risk_pct=att_pct,
            mentor_label=f'Mentor: {mentor_lbl}',
        )

    if not wb.sheetnames:
        ws = wb.create_sheet('Dual_risk')
        ws.cell(row=1, column=1, value='No at-risk rows for any mentor on this selection.')

    return wb


def build_dual_risk_studentwise_workbook(
    dept: Department,
    end_phase: str,
    end_week_0based: int,
    mentee_ids: list[int],
    *,
    mentor_label: str = '',
) -> Workbook:
    """Single sheet: dual at-risk for one mentor's mentees at selected phase/week."""
    from core.models import Batch
    from core.views import (
        _compile_phase_weeks_date_objects,
        _get_phase_week_offsets,
        _student_phase_weeks_and_dates,
    )

    batch = Batch.objects.filter(department=dept).order_by('name').first()
    if batch:
        week_map, _, _ = _student_phase_weeks_and_dates(dept, batch)
    else:
        week_map = {p: _compile_phase_weeks_date_objects(dept, p) for p in PHASES}
    end_phase = (end_phase or 'T1').upper()
    weeks = week_map.get(end_phase, [])
    wi = max(0, min(end_week_0based, len(weeks) - 1)) if weeks else 0
    offsets = _get_phase_week_offsets(week_map)
    global_week_num = offsets.get(end_phase, 0) + wi + 1 if weeks else 0
    cum = _cum_dates_through_phase_week(week_map, end_phase, wi) if weeks else set()
    week_only = set(weeks[wi]) if weeks else set()
    students = _dual_risk_students_for_export(dept, mentee_ids)
    rows = dual_attendance_risk_rows(dept, students, cum, week_only) if cum else []
    log_by = _dual_risk_logs_for_rows(dept, end_phase, wi, rows) if weeks else {}

    wb = Workbook()
    ws = wb.active
    ws.title = 'Individual_overall'[:31]
    sem = dept.institute_semester.label if dept.institute_semester_id else ''
    att_pct = float(attendance_risk_min_percent(dept))
    _apply_dual_risk_sheet(
        ws,
        dept,
        sem,
        global_week_num=global_week_num,
        phase=end_phase,
        week_local=wi + 1,
        data_rows=rows,
        log_by_student=log_by,
        att_risk_pct=att_pct,
        mentor_label=mentor_label,
    )
    return wb


def _dual_marks_badge_text(flags: list[str] | None) -> str:
    parts = []
    if flags and 'phase' in flags:
        parts.append('Phase')
    if flags and 'cumulative' in flags:
        parts.append('Cumulative')
    return ' + '.join(parts) if parts else ''


def _dual_marks_logs_for_rows(
    dept: Department,
    phase: str,
    rows: list[dict],
) -> dict[tuple[int, str], RiskStudentMentorLog]:
    sids = {r['student_id'] for r in rows if r.get('student_id')}
    if not sids:
        return {}
    logs = RiskStudentMentorLog.objects.filter(
        department=dept,
        kind=RiskStudentMentorLog.KIND_MARKS_SUBJECT,
        phase=phase,
        student_id__in=sids,
    )
    return {(lg.student_id, lg.subject_name or ''): lg for lg in logs}


def _apply_dual_marks_phase_sheet(
    ws,
    dept: Department,
    semester_label: str,
    term_key: str,
    data_rows: list[dict],
    log_by_marks_key: dict[tuple[int, str], RiskStudentMentorLog] | None = None,
    *,
    phase_thr: float,
    cum_thr: float,
    mentor_label: str = '',
) -> None:
    """Subject-grouped dual marks sheet: Phase + Cumulative risk badges per row."""
    thin = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    title_fill = PatternFill(start_color=HEADER_BLUE, end_color=HEADER_BLUE, fill_type='solid')
    yellow_fill = PatternFill(start_color=HEADER_YELLOW, end_color=HEADER_YELLOW, fill_type='solid')
    mentor_fill = PatternFill(start_color=MENTOR_PINK, end_color=MENTOR_PINK, fill_type='solid')
    band_fills = (
        PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid'),
        PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid'),
    )
    ncols = 17
    end_letter = get_column_letter(ncols)
    line_a = f'{dept.name} {semester_label}'.strip() if semester_label else dept.name
    if mentor_label:
        line_a = f'{line_a} · {mentor_label}'
    ws.merge_cells(f'A1:{end_letter}1')
    c1 = ws.cell(row=1, column=1, value=line_a)
    c1.fill = title_fill
    c1.font = Font(bold=True, size=14)
    c1.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    line_b = (
        f'{term_key}: Phase mark < {phase_thr:g} and/or cumulative T1–{term_key} < {cum_thr:g} '
        f'(institute cutoffs). RISK = Phase / Cumulative / both.'
    )
    ws.merge_cells(f'A2:{end_letter}2')
    c2 = ws.cell(row=2, column=1, value=line_b)
    c2.fill = yellow_fill
    c2.font = Font(bold=True, size=11)
    c2.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    headers = [
        'Roll no.',
        'Div',
        'BRANCH',
        'Enrollment No',
        'Name',
        'SUBJECT',
        'PHASE MARK',
        'CUM. MARKS',
        'RISK',
        'MENTOR NAME',
        'CONTACT PERSON (FATHER/MOTHER)',
        'DATE OF PHONE CALL',
        'TIME',
        'CALL DURATION',
        'FACULTY REMARKS',
        'PARENT REMARKS',
        'SAVED AT',
    ]
    hr = 4
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=hr, column=col, value=h)
        cell.font = Font(bold=True)
        cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if col == 10:
            cell.fill = mentor_fill

    widths = [10, 8, 14, 18, 32, 14, 12, 12, 14, 12, 22, 16, 10, 12, 24, 24, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if not data_rows:
        ws.cell(row=hr + 1, column=1, value='No at-risk marks rows for this phase.')
        return

    log_by_marks_key = log_by_marks_key or {}
    row = hr + 1
    idx = 0
    group_ord = 0
    while idx < len(data_rows):
        subj = data_rows[idx]['subject']
        grp_fill = band_fills[group_ord % 2]
        group_ord += 1
        start_row = row
        while idx < len(data_rows) and data_rows[idx]['subject'] == subj:
            r = data_rows[idx]
            sid = r.get('student_id')
            sk = (sid, r.get('subject') or '') if sid is not None else None
            contact, call_d, call_t, duration, fac_rem, par_rem, saved_at = _export_dual_log_cells(
                log_by_marks_key.get(sk) if sk else None
            )
            flags = r.get('risk_flags') or []
            phase_mark = r.get('phase_mark') if 'phase' in flags else ''
            cum_mark = r.get('cumulative_mark') if 'cumulative' in flags else ''
            vals = [
                r['roll'],
                r['div'],
                r['branch'],
                r['enrollment'],
                r['name'],
                None,
                phase_mark,
                cum_mark,
                _dual_marks_badge_text(flags),
                r['mentor'],
                contact,
                call_d,
                call_t,
                duration,
                fac_rem,
                par_rem,
                saved_at,
            ]
            for c, v in enumerate(vals, start=1):
                if c == 6:
                    continue
                cell = ws.cell(row=row, column=c, value=v)
                cell.border = thin
                cell.fill = mentor_fill if c == 10 else grp_fill
                cell.alignment = Alignment(
                    horizontal='left' if c in (5, 15, 16) else 'center',
                    vertical='center',
                    wrap_text=True,
                )
            idx += 1
            row += 1
        end_row = row - 1
        ws.merge_cells(start_row=start_row, start_column=6, end_row=end_row, end_column=6)
        sc = ws.cell(row=start_row, column=6, value=subj)
        sc.font = Font(bold=True)
        sc.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        sc.border = thin
        sc.fill = grp_fill
        for rr in range(start_row + 1, end_row + 1):
            c6 = ws.cell(row=rr, column=6)
            c6.border = thin
            c6.fill = grp_fill
        if idx < len(data_rows):
            row += 1


def build_dual_marks_phasewise_workbook(
    dept: Department,
    end_phase: str,
    *,
    student_ids: list[int] | None = None,
    mentor_label: str = '',
) -> Workbook:
    """One sheet per phase (T1…selected): dual Phase + Cumulative marks, subjects grouped."""
    end_phase = (end_phase or 'T1').upper()
    if end_phase not in PHASES:
        end_phase = 'T1'
    end_idx = PHASES.index(end_phase)
    students = _dual_risk_students_for_export(dept, student_ids)
    mentee_ids = [s.id for s in students]
    sem = dept.institute_semester.label if dept.institute_semester_id else ''

    wb = Workbook()
    first = True
    used_titles: set[str] = set()

    for ph in PHASES[: end_idx + 1]:
        rows = dual_marks_risk_rows(dept, mentee_ids, ph)
        log_by = _dual_marks_logs_for_rows(dept, ph, rows)
        title = ph[:31]
        base_title = title
        n = 2
        while title in used_titles:
            suffix = f'_{n}'
            title = (base_title[: 31 - len(suffix)] + suffix)[:31]
            n += 1
        used_titles.add(title)

        if first:
            ws = wb.active
            ws.title = title
            first = False
        else:
            ws = wb.create_sheet(title=title)

        _apply_dual_marks_phase_sheet(
            ws,
            dept,
            sem,
            ph,
            rows,
            log_by,
            phase_thr=_mark_threshold_for_term(dept, ph),
            cum_thr=_cumulative_marks_threshold_sum(dept, _marks_phase_chain(ph)),
            mentor_label=mentor_label,
        )

    if first:
        ws = wb.active
        ws.title = 'Marks'
        ws.cell(row=1, column=1, value='No at-risk marks rows for any phase on this selection.')

    return wb


def build_dual_marks_facultywise_workbook(
    dept: Department,
    end_phase: str,
    *,
    mentor_faculty_ids: list[int] | None = None,
) -> Workbook:
    """One sheet per mentor: dual marks at-risk for the selected phase (subject-grouped)."""
    from core.models import Faculty

    end_phase = (end_phase or 'T1').upper()
    if end_phase not in PHASES:
        end_phase = 'T1'
    sem = dept.institute_semester.label if dept.institute_semester_id else ''
    phase_thr = _mark_threshold_for_term(dept, end_phase)
    cum_thr = _cumulative_marks_threshold_sum(dept, _marks_phase_chain(end_phase))

    students_qs = Student.objects.filter(department=dept, mentor__isnull=False).select_related(
        'batch', 'mentor'
    )
    if mentor_faculty_ids is not None:
        students_qs = students_qs.filter(mentor_id__in=mentor_faculty_ids)
    students = list(students_qs)
    by_mentor: dict[int, list[Student]] = defaultdict(list)
    for s in students:
        if s.mentor_id:
            by_mentor[int(s.mentor_id)].append(s)

    wb = Workbook()
    default_ws = wb.active
    wb.remove(default_ws)
    used_titles: set[str] = set()

    mentor_ids = sorted(by_mentor.keys())
    mentors = {
        m.id: m
        for m in Faculty.objects.filter(id__in=mentor_ids).only('id', 'short_name', 'full_name')
    }

    for mid in mentor_ids:
        mentee_ids = [s.id for s in by_mentor[mid]]
        rows = dual_marks_risk_rows(dept, mentee_ids, end_phase)
        if not rows:
            continue
        m = mentors.get(mid)
        tab = ((m.short_name if m else None) or (m.full_name if m else None) or f'Mentor_{mid}').strip()
        tab = tab[:31]
        base_tab = tab
        n = 2
        while tab in used_titles:
            suffix = f'_{n}'
            tab = (base_tab[: 27 - len(suffix)] + suffix)[:31]
            n += 1
        used_titles.add(tab)
        ws = wb.create_sheet(title=tab)
        mentor_lbl = (m.short_name if m else '') or (m.full_name if m else '') or f'Mentor {mid}'
        log_by = _dual_marks_logs_for_rows(dept, end_phase, rows)
        _apply_dual_marks_phase_sheet(
            ws,
            dept,
            sem,
            end_phase,
            rows,
            log_by,
            phase_thr=phase_thr,
            cum_thr=cum_thr,
            mentor_label=f'Mentor: {mentor_lbl}',
        )

    if not wb.sheetnames:
        ws = wb.create_sheet('Marks')
        ws.cell(row=1, column=1, value='No at-risk marks rows for any mentor on this selection.')

    return wb


def build_dual_marks_studentwise_workbook(
    dept: Department,
    end_phase: str,
    mentee_ids: list[int],
    *,
    mentor_label: str = '',
) -> Workbook:
    """Single sheet: dual marks at-risk for one mentor at selected phase."""
    end_phase = (end_phase or 'T1').upper()
    if end_phase not in PHASES:
        end_phase = 'T1'
    rows = dual_marks_risk_rows(dept, mentee_ids, end_phase)
    log_by = _dual_marks_logs_for_rows(dept, end_phase, rows)
    sem = dept.institute_semester.label if dept.institute_semester_id else ''

    wb = Workbook()
    ws = wb.active
    ws.title = end_phase[:31]
    _apply_dual_marks_phase_sheet(
        ws,
        dept,
        sem,
        end_phase,
        rows,
        log_by,
        phase_thr=_mark_threshold_for_term(dept, end_phase),
        cum_thr=_cumulative_marks_threshold_sum(dept, _marks_phase_chain(end_phase)),
        mentor_label=mentor_label,
    )
    return wb
