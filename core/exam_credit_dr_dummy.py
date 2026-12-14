"""Main-super-admin-only Exam Credit DR dummy data fill (active semester)."""
from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal

from django.db import transaction
from django.utils import timezone

from core.exam_credit_dr_credits import apply_credits
from core.faculty_scope import faculty_queryset_for_department_listing
from core.models import ExamCreditDrEntry, ExamCreditDrPeriod
from core.semester_scope import departments_for_institute_semester

# One calendar day of dummy credit ≈ 1 unit per section → 10 days ≈ up to 10 credit/section.
DUMMY_DAYS = 10

D = Decimal


def _dummy_day_defaults() -> dict:
    """Per-day values so each Exam Credit DR section accumulates up to ~10 over 10 days."""
    return {
        # Theory — Supervision (~1 credit/day via T1–T3 × 1)
        'supervision_description': 'Dummy data — supervision',
        'assigned_supervision_count': 1,
        'block_no': 'D1',
        'room_no': 'R1',
        'supervision_t1_t3_count': 1,
        'supervision_t4_count': 0,
        'supervision_rem_count': 0,
        'supervision_lines': [
            {
                'description': 'Dummy data — supervision',
                'assigned_count': 1,
                'session': 'Morning',
                'block_no': 'D1',
                'room_no': 'R1',
                'duty_type': 'Assigned',
                'proxy_swap_faculty': '',
                't1_t3_count': 1,
                't4_count': 0,
                'rem_count': 0,
            }
        ],
        'session': 'Morning',
        'duty_type': 'Assigned',
        # Theory — Exam Coordination (4 blocks × 0.25 = 1)
        'coordination_description': 'Dummy data — exam coordination',
        'coord_blocks_t1_t3_rem': D('4'),
        'coord_blocks_t4': D('0'),
        'paper_showing_coord_credit': D('0'),
        'paper_verification_coord_credit': D('0'),
        # QP Setting / Solution / Evaluation / Showing (~1 each)
        'qp_setting_description': 'Dummy data — QP setting',
        'qp_setting_t1_t3_credit': D('1'),
        'qp_setting_t4_credit': D('0'),
        'qp_setting_rem_credit': D('0'),
        'qp_solution_description': 'Dummy data — QP solution',
        'qp_solution_t1_t3_credit': D('1'),
        'qp_solution_t4_credit': D('0'),
        'qp_solution_rem_credit': D('0'),
        'evaluation_description': 'Dummy data — evaluation',
        'eval_t1_t3_credit': D('1'),
        'eval_t4_credit': D('0'),
        'eval_rem_credit': D('0'),
        'answerbook_showing_description': 'Dummy data — paper showing',
        'answerbook_showing_credit': D('1'),
        'verified_description': 'Dummy data — verified paper',
        'verified_t1_t3_count': 100,  # ÷100 = 1 credit
        'verified_t4_count': 0,
        # Practical EPE (~1)
        'practical_description': 'Dummy data — practical',
        'ipe_eval_description': 'Dummy EPE eval',
        'ipe_eval_credit': D('1'),
        'ipe_coord_description': 'Dummy EPE coord',
        'ipe_coord_credit': D('0'),
        # Stay back (~1 credit = 5 hours) + Defined Stay back (~1 credit = 3 hours)
        'ewh_description': 'Dummy data — stay back',
        'ewh_hours': D('5'),
        'defined_stayback_description': 'Dummy data — defined stay back',
        'defined_stayback_hours': D('3'),
        # HOD section — small plus only (no minus penalties in dummy)
        'hod_extra_desc': 'Dummy data — HOD plus',
        'hod_extra_credit': D('1'),
        'hod_leave_credit': D('0'),
        'hod_error_credit': D('0'),
        'hod_delay_credit': D('0'),
        'hod_comment_credit': D('0'),
        'hod_refusal_credit': D('0'),
        'hod_argument_credit': D('0'),
        'hod_other_minus': D('0'),
        'hod_other_plus': D('0'),
        'hod_on_leave': False,
        'hod_leave_count': D('0'),
        'hod_leave_taken': '',
        'hod_error_desc': '',
        'hod_delay_desc': '',
        'hod_delay_days': 0,
        'hod_comment_desc': '',
        'hod_refusal_desc': '',
        'hod_other_hod_initials': '',
    }


def dummy_date_window(*, today: date | None = None) -> tuple[date, date, list[date]]:
    """Inclusive window of DUMMY_DAYS ending on today (IST local date)."""
    end = today or timezone.localdate()
    start = end - timedelta(days=DUMMY_DAYS - 1)
    days: list[date] = []
    d = start
    while d <= end:
        days.append(d)
        d += timedelta(days=1)
    return start, end, days


def fill_exam_credit_dr_dummy_for_semester(sem, *, user=None) -> dict:
    """
    For every department in ``sem``:
      - set Exam Credit DR period start/end to the 10-day window
      - upsert one entry per faculty × day with dummy credits in each section

    Returns counts for messaging.
    """
    if not sem:
        return {
            'departments': 0,
            'faculties': 0,
            'days': 0,
            'created': 0,
            'updated': 0,
            'start': None,
            'end': None,
        }

    start, end, days = dummy_date_window()
    depts = list(departments_for_institute_semester(sem))
    defaults = _dummy_day_defaults()
    created = updated = 0
    faculty_seen: set[int] = set()

    with transaction.atomic():
        for dept in depts:
            period, _ = ExamCreditDrPeriod.objects.get_or_create(department=dept)
            period.start_date = start
            period.end_date = end
            if user is not None:
                period.updated_by = user
            period.save()

            faculties = list(faculty_queryset_for_department_listing(dept))
            for fac in faculties:
                faculty_seen.add(fac.pk)
                for report_date in days:
                    entry, was_created = ExamCreditDrEntry.objects.get_or_create(
                        faculty=fac,
                        department=dept,
                        report_date=report_date,
                    )
                    for key, val in defaults.items():
                        setattr(entry, key, val)
                    apply_credits(entry)
                    entry.save()
                    if was_created:
                        created += 1
                    else:
                        updated += 1

    return {
        'departments': len(depts),
        'faculties': len(faculty_seen),
        'days': len(days),
        'created': created,
        'updated': updated,
        'start': start,
        'end': end,
    }
