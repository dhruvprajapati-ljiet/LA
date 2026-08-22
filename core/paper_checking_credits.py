"""Paper checking credit rules, totals for faculty rows, and Daily Report export helpers."""
from __future__ import annotations

from collections import defaultdict
from datetime import date
from decimal import Decimal

from django.db.models import Prefetch

from core.models import (
    DepartmentExamCreditRule,
    Faculty,
    PaperCheckingAdjustedShare,
    PaperCheckingAllocation,
    PaperCheckingCompletionRequest,
    PaperCheckingSubjectCredit,
)
from core.paper_setting_credits import (
    paper_setting_phase_bucket,
    resolve_exam_credit,
    resolve_exam_remuneration,
)

from core.credit_display import CREDIT_QUANT

_QUANT = CREDIT_QUANT


def piecewise_paper_credit_component(n_papers: int, low_rate: Decimal) -> Decimal:
    """
    Matches Excel:
    IF(n<=60, low_rate*n/30, (low_rate*2)+((n-60)*low_rate/30)*2)
    """
    n = int(n_papers)
    if n <= 0:
        return Decimal('0')
    lr = Decimal(low_rate)
    if n <= 60:
        return (lr * Decimal(n) / Decimal('30')).quantize(_QUANT)
    return (
        lr * Decimal('2')
        + (Decimal(n) - Decimal('60')) * lr / Decimal('30') * Decimal('2')
    ).quantize(_QUANT)


def get_subject_credit(phase_id: int, subject_name: str) -> PaperCheckingSubjectCredit | None:
    sn = (subject_name or '').strip()
    if not sn:
        return None
    return PaperCheckingSubjectCredit.objects.filter(
        phase_id=phase_id, subject_name__iexact=sn
    ).first()


def eval_credit_column_for_phase(phase_name: str) -> int:
    """Workbook column: 23 = T1–T3, 24 = SEE/T4, 25 = REM (matches exam.xlsx)."""
    n = (phase_name or '').upper()
    if 'REM' in n:
        return 25
    if 'SEE' in n or 'T4' in n:
        return 24
    return 23


def is_t4_see_paper_check_bucket(phase_name: str) -> bool:
    """T4 / SEE uses higher piecewise coefficients (column 24 in DR workbook)."""
    return eval_credit_column_for_phase(phase_name or '') == 24


def paper_check_low_rate_for_phase(phase_name: str) -> Decimal:
    """
    Theory subjects (Excel Test Eval Credit):
    - T1–T3: 25 marks → low_rate 1.5
    - T4 / SEE: 50 marks → low_rate 2.5
    """
    return Decimal('2.5') if is_t4_see_paper_check_bucket(phase_name) else Decimal('1.5')


def paper_check_practical_rates_for_phase(phase_name: str) -> tuple[Decimal, Decimal]:
    """
    Practical subjects: separate online + offline piecewise rates.
    Returns (online_rate, offline_rate).
    T1–T3: 0.81 online + 0.96 offline; T4/SEE: 1.125 + 1.75.
    """
    if is_t4_see_paper_check_bucket(phase_name):
        return Decimal('1.125'), Decimal('1.75')
    return Decimal('0.81'), Decimal('0.96')


def paper_check_credit_total_for_subject(
    n_papers: int,
    *,
    phase_name: str,
    is_practical: bool = False,
    n_offline: int | None = None,
    n_online: int | None = None,
) -> Decimal:
    """
    Credit for evaluated papers.

    Theory: single piecewise with phase low_rate (25-mark T1–T3 / 50-mark T4–SEE).
    Practical: offline piecewise + online piecewise (separate counts):
      IF(n<=60, rate*n/30, (rate*2)+((n-60)*rate/30)*2) for each, then add.
    """
    if is_practical:
        on_r, off_r = paper_check_practical_rates_for_phase(phase_name)
        off_n = int(n_offline if n_offline is not None else n_papers)
        on_n = int(n_online if n_online is not None else n_papers)
        if off_n <= 0 and on_n <= 0:
            return Decimal('0')
        return (
            piecewise_paper_credit_component(off_n, off_r)
            + piecewise_paper_credit_component(on_n, on_r)
        ).quantize(_QUANT)
    n = int(n_papers)
    if n <= 0:
        return Decimal('0')
    return piecewise_paper_credit_component(n, paper_check_low_rate_for_phase(phase_name))


def allocated_paper_count_for_completion(req: PaperCheckingCompletionRequest) -> int:
    """Allocated papers on the duty row (before faculty submits actual counts)."""
    if hasattr(req, 'allocated_paper_count'):
        return req.allocated_paper_count()
    sh = PaperCheckingAdjustedShare.objects.filter(
        duty_id=req.duty_id, faculty_id=req.faculty_id
    ).first()
    if sh:
        return sh.paper_count
    return req.duty.total_students


def paper_count_for_completion(req: PaperCheckingCompletionRequest) -> int:
    """Primary paper count for display / remuneration fallback."""
    counts = completion_paper_counts(req)
    if counts['is_practical']:
        return max(counts['offline'], counts['online'])
    return counts['theory']


def completion_paper_counts(req: PaperCheckingCompletionRequest) -> dict:
    """
    Actual evaluated counts from faculty submission, else allocated fallback.
    Keys: is_practical, theory, offline, online.
    """
    duty = req.duty
    is_practical = subject_is_practical_for_duty(duty)
    allocated = allocated_paper_count_for_completion(req)
    if is_practical:
        if req.papers_offline is not None or req.papers_online is not None:
            offline = int(req.papers_offline or 0)
            online = int(req.papers_online or 0)
        else:
            offline = online = allocated
        return {
            'is_practical': True,
            'theory': max(offline, online),
            'offline': offline,
            'online': online,
        }
    checked = req.papers_checked if req.papers_checked is not None else allocated
    return {
        'is_practical': False,
        'theory': int(checked),
        'offline': 0,
        'online': 0,
    }


def subject_is_practical_for_duty(duty) -> bool:
    """True when this phase+subject was marked Practical in the subject type table."""
    rule = get_subject_credit(duty.phase_id, duty.subject_name or '')
    return bool(rule and rule.is_practical)


def credit_for_completion_request(req: PaperCheckingCompletionRequest) -> Decimal:
    """Credit from faculty-submitted actual paper counts."""
    duty = req.duty
    counts = completion_paper_counts(req)
    ph = duty.phase.name if duty.phase else ''
    if counts['is_practical']:
        if counts['offline'] <= 0 and counts['online'] <= 0:
            return Decimal('0')
        return paper_check_credit_total_for_subject(
            0,
            phase_name=ph,
            is_practical=True,
            n_offline=counts['offline'],
            n_online=counts['online'],
        )
    if counts['theory'] <= 0:
        return Decimal('0')
    return paper_check_credit_total_for_subject(
        counts['theory'],
        phase_name=ph,
        is_practical=False,
    )


def remuneration_for_completion_request(req: PaperCheckingCompletionRequest) -> Decimal:
    """₹ using same rule rows as credit: scale by credits when rule credit > 0, else papers × ₹/paper."""
    cred = credit_for_completion_request(req)
    if cred <= 0:
        return Decimal('0')
    duty = req.duty
    fac = req.faculty
    papers = paper_count_for_completion(req)
    bucket = paper_setting_phase_bucket(duty.phase.name if duty.phase else '')
    dept_id = fac.department_id if fac else None
    subj = duty.subject_name or ''
    rc = resolve_exam_credit(
        dept_id,
        DepartmentExamCreditRule.TASK_PAPER_CHECKING,
        bucket,
        subj,
    )
    rr = resolve_exam_remuneration(
        dept_id,
        DepartmentExamCreditRule.TASK_PAPER_CHECKING,
        bucket,
        subj,
    )
    if rc and rc > 0:
        return cred * (rr / rc)
    if papers and rr:
        return Decimal(papers) * rr
    return Decimal('0')


def dr_activity_line_for_completion(req: PaperCheckingCompletionRequest) -> str:
    """Not-defined-LJU activity column (block - subject - phase - papers)."""
    duty = req.duty
    fac = req.faculty
    counts = completion_paper_counts(req)
    block = '-'
    allocs = list(duty.allocations.all())
    for a in allocs:
        if fac.department_id and a.department_id == fac.department_id:
            block = (a.block_range or '-').strip() or '-'
            break
    if block == '-' and allocs:
        block = (allocs[0].block_range or '-').strip() or '-'
    ph = duty.phase.name if duty.phase else ''
    sub = (duty.subject_name or '').strip() or '-'
    cr = credit_for_completion_request(req)
    if counts['is_practical']:
        papers_txt = f"{counts['offline']} off / {counts['online']} on"
        on_r, off_r = paper_check_practical_rates_for_phase(ph)
        kind = f'practical offline {off_r}+online {on_r}'
    elif is_t4_see_paper_check_bucket(ph):
        papers_txt = str(counts['theory'])
        kind = 'theory 50 marks (T4/SEE)'
    else:
        papers_txt = str(counts['theory'])
        kind = 'theory 25 marks (T1–T3)'
    return f'{block} - {sub} - {ph} - {papers_txt} papers evaluated ({kind} → {cr} cr)'


def paper_eval_approved_by_faculty_date(
    report_date: date,
    *,
    faculty_id_filter: set[int] | None = None,
    hub_coordinator_id: int | None = None,
    hub_institute_semester_id: int | None = None,
    duty_phase_semester_ids: list[int] | None = None,
) -> dict[int, dict]:
    """
    Per faculty: sums for DR columns 23–25 and text lines for col 42.
    Uses coordinator approval date (decided_at) as the DR reporting day.
    """
    qs = PaperCheckingCompletionRequest.objects.filter(
        status=PaperCheckingCompletionRequest.APPROVED,
        decided_at__date=report_date,
    )
    if hub_coordinator_id is not None:
        qs = qs.filter(duty__phase__hub_coordinator_id=hub_coordinator_id)
        if hub_institute_semester_id is not None:
            qs = qs.filter(duty__phase__institute_semester_id=hub_institute_semester_id)
    if duty_phase_semester_ids:
        from core.semester_scope import q_completion_duty_phase_in_semesters

        qs = qs.filter(q_completion_duty_phase_in_semesters(duty_phase_semester_ids))
    qs = (
        qs
        .select_related('duty', 'duty__phase', 'faculty')
        .prefetch_related(
            Prefetch(
                'duty__allocations',
                queryset=PaperCheckingAllocation.objects.select_related('department'),
            ),
        )
    )
    out: dict[int, dict] = defaultdict(
        lambda: {'23': Decimal('0'), '24': Decimal('0'), '25': Decimal('0'), 'lines': []}
    )
    for req in qs:
        fid = req.faculty_id
        if faculty_id_filter is not None and fid not in faculty_id_filter:
            continue
        col = eval_credit_column_for_phase(req.duty.phase.name if req.duty.phase else '')
        cred = credit_for_completion_request(req)
        key = str(col)
        ent = out[fid]
        ent[key] = ent[key] + cred
        ent['lines'].append(dr_activity_line_for_completion(req))
    return {k: dict(v) for k, v in out.items()}


def department_approved_paper_credit_rows(department_id: int) -> list[dict]:
    """Faculty in department with summed approved paper-check credits (for coordinator dashboards)."""
    reqs = (
        PaperCheckingCompletionRequest.objects.filter(
            status=PaperCheckingCompletionRequest.APPROVED,
            faculty__department_id=department_id,
        )
        .select_related('faculty', 'duty', 'duty__phase')
        .prefetch_related(
            Prefetch(
                'duty__allocations',
                queryset=PaperCheckingAllocation.objects.select_related('department'),
            ),
        )
    )
    by_fac: dict[int, Decimal] = defaultdict(lambda: Decimal('0'))
    for r in reqs:
        by_fac[r.faculty_id] += credit_for_completion_request(r)
    if not by_fac:
        return []
    fmap = Faculty.objects.in_bulk(by_fac.keys())
    rows = [{'faculty': fmap[fid], 'credits': by_fac[fid]} for fid in by_fac if fid in fmap]
    rows.sort(key=lambda x: x['faculty'].full_name)
    return rows


def aggregate_paper_check_credits_for_compile(
    dates: list[date],
    faculty_id_filter: set[int] | None,
    *,
    hub_coordinator_id: int | None = None,
    hub_institute_semester_id: int | None = None,
    duty_phase_semester_ids: list[int] | None = None,
) -> dict[int, dict[str, Decimal]]:
    """Approved paper-check credits per faculty across days, by answerbook-eval column bucket (23/24/25)."""
    ds = set(dates)
    qs = PaperCheckingCompletionRequest.objects.filter(
        status=PaperCheckingCompletionRequest.APPROVED,
        decided_at__date__in=ds,
    )
    if hub_coordinator_id is not None:
        qs = qs.filter(duty__phase__hub_coordinator_id=hub_coordinator_id)
        if hub_institute_semester_id is not None:
            qs = qs.filter(duty__phase__institute_semester_id=hub_institute_semester_id)
    if duty_phase_semester_ids:
        from core.semester_scope import q_completion_duty_phase_in_semesters

        qs = qs.filter(q_completion_duty_phase_in_semesters(duty_phase_semester_ids))
    qs = (
        qs.select_related('duty', 'duty__phase', 'faculty')
        .prefetch_related(
            Prefetch(
                'duty__allocations',
                queryset=PaperCheckingAllocation.objects.select_related('department'),
            ),
        )
    )
    out: dict[int, dict[str, Decimal]] = {}
    for r in qs:
        fid = r.faculty_id
        if faculty_id_filter is not None and fid not in faculty_id_filter:
            continue
        ent = out.setdefault(
            fid,
            {'23': Decimal('0'), '24': Decimal('0'), '25': Decimal('0'), 'total': Decimal('0')},
        )
        col = str(eval_credit_column_for_phase(r.duty.phase.name if r.duty.phase else ''))
        c = credit_for_completion_request(r)
        ent[col] = ent[col] + c
        ent['total'] = ent['total'] + c
    return out
