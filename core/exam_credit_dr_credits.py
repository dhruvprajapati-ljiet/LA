"""IMP RULES credit calculator for Exam Credit Daily Report."""
from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
from typing import Any

D = Decimal
from core.credit_display import CREDIT_QUANT as Q

RULES = [
    {
        'n': 1,
        'name': 'Theory — Supervision',
        'logic': 'T1–T3 × 1 · T4 × 1.5 · Remedial × 2 (per supervision count).',
    },
    {
        'n': 2,
        'name': 'Theory — Exam Coordination',
        'logic': (
            'Blocks T1–T3/Rem × 0.25 · Blocks T4 × 0.4 · '
            'Paper showing / verification coordination (enter credit).'
        ),
    },
    {'n': 3, 'name': 'QP Setting', 'logic': 'Enter credit for T1–T3 / T4 / Remedial.'},
    {'n': 4, 'name': 'QP Solution', 'logic': 'Enter credit for T1–T3 / T4 / Remedial.'},
    {'n': 5, 'name': 'Evaluation', 'logic': 'Enter credit for T1–T3 / T4 / Remedial.'},
    {'n': 6, 'name': 'Paper showing', 'logic': 'Enter credit directly.'},
    {
        'n': 7,
        'name': 'Verified paper',
        'logic': 'Verified T1–T3 count ÷ 100 · Verified T4 count × 1.5 ÷ 100.',
    },
    {
        'n': 8,
        'name': 'Practical (EPE)',
        'logic': 'EPE evaluation credit + EPE coordination credit (enter credit).',
    },
    {
        'n': 9,
        'name': 'Stay back hours',
        'logic': '1 credit = 5 hours.',
    },
    {
        'n': 10,
        'name': 'Defined Stay back',
        'logic': '1 credit = 3 hours.',
    },
    {
        'n': 11,
        'name': 'HOD section',
        'logic': (
            'Leave / error / delay / comment / refusal / argument / other minus (−); '
            'extra / other plus (+). Optional refusal −5 / argument −2.'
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


HOD_MINUS_FIELDS = frozenset(
    {
        'hod_leave_credit',
        'hod_error_credit',
        'hod_delay_credit',
        'hod_comment_credit',
        'hod_refusal_credit',
        'hod_argument_credit',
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


VALUE_FIELDS = (
    'supervision_t1_t3_count',
    'supervision_t4_count',
    'supervision_rem_count',
    'coord_blocks_t1_t3_rem',
    'coord_blocks_t4',
    'paper_showing_coord_credit',
    'paper_verification_coord_credit',
    'qp_setting_t1_t3_credit',
    'qp_setting_t4_credit',
    'qp_setting_rem_credit',
    'qp_solution_t1_t3_credit',
    'qp_solution_t4_credit',
    'qp_solution_rem_credit',
    'eval_t1_t3_credit',
    'eval_t4_credit',
    'eval_rem_credit',
    'answerbook_showing_credit',
    'verified_t1_t3_count',
    'verified_t4_count',
    'ipe_eval_credit',
    'ipe_coord_credit',
    'ewh_hours',
    'defined_stayback_hours',
    'hod_leave_credit',
    'hod_error_credit',
    'hod_delay_credit',
    'hod_comment_credit',
    'hod_extra_credit',
    'hod_refusal_credit',
    'hod_argument_credit',
    'hod_other_minus',
    'hod_other_plus',
)


def breakdown_from_values(data: dict[str, Any]) -> dict[str, Decimal]:
    supervision = _q(
        D(_i(data.get('supervision_t1_t3_count'))) * D('1')
        + D(_i(data.get('supervision_t4_count'))) * D('1.5')
        + D(_i(data.get('supervision_rem_count'))) * D('2')
    )
    coordination = _q(
        _d(data.get('coord_blocks_t1_t3_rem')) * D('0.25')
        + _d(data.get('coord_blocks_t4')) * D('0.4')
        + _d(data.get('paper_showing_coord_credit'))
        + _d(data.get('paper_verification_coord_credit'))
    )
    qp_setting = _q(
        _d(data.get('qp_setting_t1_t3_credit'))
        + _d(data.get('qp_setting_t4_credit'))
        + _d(data.get('qp_setting_rem_credit'))
    )
    qp_solution = _q(
        _d(data.get('qp_solution_t1_t3_credit'))
        + _d(data.get('qp_solution_t4_credit'))
        + _d(data.get('qp_solution_rem_credit'))
    )
    evaluation = _q(
        _d(data.get('eval_t1_t3_credit'))
        + _d(data.get('eval_t4_credit'))
        + _d(data.get('eval_rem_credit'))
    )
    showing = _q(_d(data.get('answerbook_showing_credit')))
    verified = _q(
        D(_i(data.get('verified_t1_t3_count'))) / D('100')
        + D(_i(data.get('verified_t4_count'))) * D('1.5') / D('100')
    )
    theory = _q(
        supervision + coordination + qp_setting + qp_solution + evaluation + showing + verified
    )

    practical = _q(_d(data.get('ipe_eval_credit')) + _d(data.get('ipe_coord_credit')))

    # Stay back: 1 credit = 5 hours. Defined Stay back: 1 credit = 3 hours.
    ewh = _q(_d(data.get('ewh_hours')) / D('5'))
    defined_stayback = _q(_d(data.get('defined_stayback_hours')) / D('3'))
    aoa = D('0')

    faculty_credit = _q(theory + practical + ewh + defined_stayback)

    hod_credit = _q(
        hod_field_credit('hod_leave_credit', data.get('hod_leave_credit'))
        + hod_field_credit('hod_error_credit', data.get('hod_error_credit'))
        + hod_field_credit('hod_delay_credit', data.get('hod_delay_credit'))
        + hod_field_credit('hod_comment_credit', data.get('hod_comment_credit'))
        + hod_field_credit('hod_extra_credit', data.get('hod_extra_credit'))
        + hod_field_credit('hod_refusal_credit', data.get('hod_refusal_credit'))
        + hod_field_credit('hod_argument_credit', data.get('hod_argument_credit'))
        + hod_field_credit('hod_other_minus', data.get('hod_other_minus'))
        + hod_field_credit('hod_other_plus', data.get('hod_other_plus'))
    )
    total = _q(faculty_credit + hod_credit)

    return {
        'supervision': supervision,
        'coordination': coordination,
        'qp_setting': qp_setting,
        'qp_solution': qp_solution,
        'evaluation': evaluation,
        'showing': showing,
        'verified': verified,
        'theory': theory,
        'practical': practical,
        'ewh': ewh,
        'defined_stayback': defined_stayback,
        'stayback_total': _q(ewh + defined_stayback),
        'aoa': aoa,
        'faculty_credit': faculty_credit,
        'hod_credit': hod_credit,
        'total': total,
    }


def values_from_entry(entry) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for f in VALUE_FIELDS:
        try:
            out[f] = getattr(entry, f, 0)
        except Exception:
            out[f] = 0
    return out


def apply_credits(entry) -> dict[str, Decimal]:
    normalize_hod_credits_on_entry(entry)
    bd = breakdown_from_values(values_from_entry(entry))
    entry.faculty_credit = bd['faculty_credit']
    entry.hod_credit = bd['hod_credit']
    entry.total_exam_credit = bd['total']
    return bd


def hod_faculty_penalty(data: dict[str, Any]) -> Decimal:
    """Positive total deducted from faculty via HOD section (becomes plus for attributed HOD)."""
    total = D('0')
    for name in (
        'hod_leave_credit',
        'hod_error_credit',
        'hod_delay_credit',
        'hod_comment_credit',
        'hod_refusal_credit',
        'hod_argument_credit',
        'hod_other_minus',
    ):
        v = hod_field_credit(name, data.get(name))
        if v < 0:
            total += abs(v)
    return _q(total)


def hod_attributed_minus(data: dict[str, Any]) -> Decimal:
    return hod_faculty_penalty(data)


def hod_attributed_plus(data: dict[str, Any]) -> Decimal:
    return _q(
        hod_field_credit('hod_extra_credit', data.get('hod_extra_credit'))
        + hod_field_credit('hod_other_plus', data.get('hod_other_plus'))
    )
