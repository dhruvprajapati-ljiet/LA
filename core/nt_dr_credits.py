"""IMP RULES credit calculator for Non-Teaching Daily Report."""
from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
from typing import Any

D = Decimal
from core.credit_display import CREDIT_QUANT as Q

RULES = [
    {
        'n': 1,
        'name': 'Load Adjustment Done',
        'logic': (
            '0.1 credit per lecture (load adjustment). '
            '0.01 credit per lecture (on portal).'
        ),
    },
    {
        'n': 2,
        'name': 'Home Visit',
        'logic': (
            'Enter credit directly for: met Mother, met Father, '
            'Mother (father expired). No per-count formula.'
        ),
    },
    {'n': 3, 'name': 'PTM / Personal discussion with parents', 'logic': 'Enter credit directly.'},
    {'n': 4, 'name': 'Received Phone Call', 'logic': '(Number of calls received) / 20'},
    {'n': 5, 'name': 'Not Received Phone Call', 'logic': '(Number of calls not received) / 100'},
    {'n': 6, 'name': 'No. of SMS done', 'logic': '(Number of SMS done) / 60'},
    {'n': 7, 'name': 'Counseling New admission', 'logic': 'Enter SIF counseling credit directly.'},
    {'n': 8, 'name': 'Hardcopy SIF filling New admission', 'logic': 'Enter hardcopy SIF credit directly.'},
    {'n': 9, 'name': 'Softcopy SIF filling New admission', 'logic': 'Enter softcopy SIF credit directly.'},
    {'n': 10, 'name': 'Stay back hours', 'logic': '1 credit = 5 hours.'},
    {
        'n': 11,
        'name': 'Once in semester — beginning',
        'logic': (
            'Submission of practice book credit (manual). '
            'Timetable preparation credit as per LJU rule (manual, beginning of semester).'
        ),
    },
    {
        'n': 12,
        'name': 'Once in semester — end',
        'logic': (
            'Individual projects: 0.025 per student. '
            'Group projects: 0.025 per group. '
            'Softcopy attendance: effective teaching load (credit = load × 0.02). '
            'Daily absent number entry(manual): credit = value ÷ 75. '
            'Weekly attendance compilation: 15 min per week; credit = (weeks × 15 min as hours) ÷ 3. '
            'Daily absent report: 10 min per teaching day; credit = (days × 10 min as hours) ÷ 3. '
            'PhD completed/pursuing, BE/BTech: manual credit (fees paid). '
            'GTU portal marks entry: count (record only).'
        ),
    },
]


def _d(val) -> Decimal:
    if val is None or val == '':
        return D('0')
    try:
        return D(str(val))
    except Exception:
        return D('0')


def _i(val) -> int:
    try:
        return max(0, int(val or 0))
    except (TypeError, ValueError):
        return 0


def _q(val: Decimal) -> Decimal:
    return val.quantize(Q, rounding=ROUND_HALF_UP)


def _hours_credit_from_minutes(count, minutes_per_unit: str) -> Decimal:
    """Total hours from count × minutes per unit, then credit = total hours ÷ 3."""
    hours = D(_i(count)) * D(minutes_per_unit) / D('60')
    return _q(hours / D('3'))


def eos_weekly_attendance_credit(weeks) -> Decimal:
    return _hours_credit_from_minutes(weeks, '15')


def eos_daily_absent_report_credit(days) -> Decimal:
    return _hours_credit_from_minutes(days, '10')


HOD_MINUS_FIELDS = frozenset(
    {
        'hod_leave_credit',
        'hod_error_credit',
        'hod_delay_credit',
        'hod_comment_credit',
        'hod_other_minus',
    }
)
HOD_PLUS_FIELDS = frozenset({'hod_extra_credit', 'hod_other_plus'})


def hod_field_credit(name: str, val) -> Decimal:
    """Signed HOD credit for one field. Minus fields: enter -10 or legacy +10 → −10."""
    v = _d(val)
    if name in HOD_MINUS_FIELDS:
        return -abs(v) if v != 0 else D('0')
    if name in HOD_PLUS_FIELDS:
        return abs(v) if v != 0 else D('0')
    return v


def normalize_hod_credits_on_entry(entry) -> None:
    """Persist minus fields as negative numbers (-10 not 10)."""
    for name in HOD_MINUS_FIELDS:
        v = _d(getattr(entry, name, 0))
        setattr(entry, name, -abs(v) if v != 0 else D('0'))
    for name in HOD_PLUS_FIELDS:
        v = _d(getattr(entry, name, 0))
        setattr(entry, name, abs(v) if v != 0 else D('0'))


def breakdown_from_values(data: dict[str, Any]) -> dict[str, Decimal]:
    load = _q(
        _d(data.get('load_adj_hours')) * D('0.1')
        + _d(data.get('load_adj_portal_hours')) * D('0.01')
    )
    home = _q(
        _d(data.get('home_visit_mother_count'))
        + _d(data.get('home_visit_father_count'))
        + _d(data.get('home_visit_mother_father_expired_count'))
    )
    ptm = _q(_d(data.get('ptm_count')))
    recv = _i(data.get('fu_la_received')) + _i(data.get('fu_other_received'))
    nrecv = _i(data.get('fu_la_not_received')) + _i(data.get('fu_other_not_received'))
    calls_recv = _q(D(recv) / D('20'))
    calls_not = _q(D(nrecv) / D('100'))
    sms = _q(D(_i(data.get('fu_sms_count'))) / D('60'))
    pr_recv = _q(D(_i(data.get('fu_pr_received'))) / D('20'))
    pr_not = _q(D(_i(data.get('fu_pr_not_received'))) / D('100'))
    pr_sms = _q(D(_i(data.get('fu_pr_sms_count'))) / D('60'))
    followup_pr = _q(pr_recv + pr_not + pr_sms)
    counsel = _q(_d(data.get('sif_counseling_credit')))
    hard = _q(_d(data.get('sif_hardcopy_credit')))
    soft = _q(_d(data.get('sif_softcopy_credit')))
    ewh = _q(_d(data.get('ewh_hours')) / D('5'))
    aoa = _q(_d(data.get('aoa_defined_credit')) + (_d(data.get('aoa_undefined_hours')) / D('3')))

    bos = _q(_d(data.get('bos_practice_book_credit')) + _d(data.get('bos_timetable_prep_credit')))
    eos_indiv = _q(D(_i(data.get('eos_indiv_projects_count'))) * D('0.025'))
    eos_group = _q(D(_i(data.get('eos_group_projects_count'))) * D('0.025'))
    eos_softcopy = _q(_d(data.get('eos_softcopy_attendance_load')) * D('0.02'))
    eos_daily_absent = _q(_d(data.get('eos_daily_absent_entry')) / D('75'))
    eos_weekly_att = eos_weekly_attendance_credit(data.get('eos_weekly_attendance_weeks'))
    eos_daily_report = eos_daily_absent_report_credit(data.get('eos_daily_absent_report_days'))
    eos_phd = _q(_d(data.get('eos_phd_btech_credit')))
    eos = _q(
        eos_indiv + eos_group + eos_softcopy + eos_daily_absent + eos_weekly_att + eos_daily_report + eos_phd
    )

    followup = _q(calls_recv + calls_not + sms)
    extra_activity = _q(_d(data.get('extra_activity_credit')))
    faculty_credit = _q(
        load
        + home
        + ptm
        + followup
        + followup_pr
        + counsel
        + hard
        + soft
        + ewh
        + aoa
        + bos
        + eos
        + extra_activity
    )

    hod_credit = _q(
        hod_field_credit('hod_leave_credit', data.get('hod_leave_credit'))
        + hod_field_credit('hod_error_credit', data.get('hod_error_credit'))
        + hod_field_credit('hod_delay_credit', data.get('hod_delay_credit'))
        + hod_field_credit('hod_comment_credit', data.get('hod_comment_credit'))
        + hod_field_credit('hod_extra_credit', data.get('hod_extra_credit'))
        + hod_field_credit('hod_other_minus', data.get('hod_other_minus'))
        + hod_field_credit('hod_other_plus', data.get('hod_other_plus'))
    )
    total = _q(faculty_credit + hod_credit)

    return {
        'load': load,
        'home': home,
        'ptm': ptm,
        'calls_recv': calls_recv,
        'calls_not': calls_not,
        'sms': sms,
        'pr_recv': pr_recv,
        'pr_not': pr_not,
        'pr_sms': pr_sms,
        'counsel': counsel,
        'hard': hard,
        'soft': soft,
        'ewh': ewh,
        'aoa': aoa,
        'bos': bos,
        'eos_indiv': eos_indiv,
        'eos_group': eos_group,
        'eos_softcopy': eos_softcopy,
        'eos_daily_absent': eos_daily_absent,
        'eos_weekly_att': eos_weekly_att,
        'eos_daily_report': eos_daily_report,
        'eos_phd': eos_phd,
        'eos': eos,
        'once_sem': _q(bos + eos),
        'followup': followup,
        'followup_pr': followup_pr,
        'extra_activity': extra_activity,
        'sif': _q(counsel + hard + soft),
        'parent': _q(home + ptm),
        'faculty_credit': faculty_credit,
        'hod_credit': hod_credit,
        'total': total,
    }


def values_from_entry(entry) -> dict[str, Any]:
    from core.nt_dr_extra_activity import total_extra_activity_credit

    fields = (
        'load_adj_hours',
        'load_adj_portal_hours',
        'home_visit_mother_count',
        'home_visit_father_count',
        'home_visit_mother_father_expired_count',
        'ptm_count',
        'fu_la_received',
        'fu_la_not_received',
        'fu_other_received',
        'fu_other_not_received',
        'fu_sms_count',
        'fu_pr_received',
        'fu_pr_not_received',
        'fu_pr_sms_count',
        'sif_counseling_credit',
        'sif_hardcopy_credit',
        'sif_softcopy_credit',
        'ewh_hours',
        'aoa_defined_credit',
        'aoa_undefined_hours',
        'bos_practice_book_credit',
        'bos_timetable_prep_credit',
        'eos_indiv_projects_count',
        'eos_group_projects_count',
        'eos_softcopy_attendance_load',
        'eos_daily_absent_entry',
        'eos_weekly_attendance_weeks',
        'eos_daily_absent_report_days',
        'eos_phd_btech_credit',
        'eos_gtu_marks_count',
        'hod_leave_credit',
        'hod_error_credit',
        'hod_delay_credit',
        'hod_comment_credit',
        'hod_extra_credit',
        'hod_other_minus',
        'hod_other_plus',
    )
    out: dict[str, Any] = {}
    for f in fields:
        try:
            out[f] = getattr(entry, f, 0)
        except Exception:
            out[f] = 0
    try:
        out['extra_activity_credit'] = total_extra_activity_credit(
            getattr(entry, 'extra_activity_lines', None)
        )
    except Exception:
        out['extra_activity_credit'] = 0
    return out


def apply_credits(entry) -> dict[str, Decimal]:
    normalize_hod_credits_on_entry(entry)
    bd = breakdown_from_values(values_from_entry(entry))
    entry.faculty_credit = bd['faculty_credit']
    entry.hod_credit = bd['hod_credit']
    entry.total_nt_credit = bd['total']
    return bd


def hod_faculty_penalty(data: dict[str, Any]) -> Decimal:
    """Positive total deducted from faculty via HOD section (becomes plus for attributed HOD)."""
    total = D('0')
    for name in ('hod_leave_credit', 'hod_error_credit', 'hod_delay_credit', 'hod_comment_credit', 'hod_other_minus'):
        v = hod_field_credit(name, data.get(name))
        if v < 0:
            total += abs(v)
    return _q(total)


def hod_attributed_minus(data: dict[str, Any]) -> Decimal:
    """Alias — penalty taken from faculty attributed to HOD name as plus."""
    return hod_faculty_penalty(data)


def hod_attributed_plus(data: dict[str, Any]) -> Decimal:
    """Sum of plus credits from HOD section (extra / other plus). Leave is always a minus."""
    return _q(
        hod_field_credit('hod_extra_credit', data.get('hod_extra_credit'))
        + hod_field_credit('hod_other_plus', data.get('hod_other_plus'))
    )
