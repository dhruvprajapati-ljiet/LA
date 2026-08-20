"""Paper solution credits from DepartmentExamCreditRule."""
from __future__ import annotations

from decimal import Decimal

from core.models import DepartmentExamCreditRule, PaperSolutionCompletionRequest
from core.paper_setting_credits import resolve_exam_credit, resolve_exam_remuneration


def paper_solution_phase_bucket(phase_name: str) -> str:
    n = (phase_name or '').upper()
    if 'FAST' in n or ' FT' in f' {n}' or n.startswith('FT'):
        return DepartmentExamCreditRule.BUCKET_FAST_TRACK
    if 'REM' in n:
        return DepartmentExamCreditRule.BUCKET_REMEDIAL
    if 'SEE' in n or 'T4' in n:
        return DepartmentExamCreditRule.BUCKET_SEE
    return DepartmentExamCreditRule.BUCKET_T1_T3


def credit_for_paper_solution_request(req: PaperSolutionCompletionRequest) -> Decimal:
    duty = req.duty
    fac = req.faculty
    bucket = paper_solution_phase_bucket(duty.phase.name if duty.phase else '')
    return resolve_exam_credit(
        fac.department_id,
        DepartmentExamCreditRule.TASK_PAPER_SOLUTION,
        bucket,
        duty.subject_name or '',
    )


def remuneration_for_paper_solution_request(req: PaperSolutionCompletionRequest) -> Decimal:
    duty = req.duty
    fac = req.faculty
    bucket = paper_solution_phase_bucket(duty.phase.name if duty.phase else '')
    return resolve_exam_remuneration(
        fac.department_id,
        DepartmentExamCreditRule.TASK_PAPER_SOLUTION,
        bucket,
        duty.subject_name or '',
    )


def dr_line_for_paper_solution_completion(req: PaperSolutionCompletionRequest) -> str:
    duty = req.duty
    ph = duty.phase.name if duty.phase else ''
    sub = (duty.subject_name or '').strip() or '-'
    cr = credit_for_paper_solution_request(req)
    return f'{sub} — paper solution — {ph} — {cr} cr (approved)'


def department_paper_solution_credit_rows(department_id: int) -> list[dict]:
    reqs = (
        PaperSolutionCompletionRequest.objects.filter(
            status=PaperSolutionCompletionRequest.APPROVED,
            faculty__department_id=department_id,
        )
        .select_related('faculty', 'duty', 'duty__phase')
        .order_by('-decided_at')
    )
    return [{'req': r, 'credit': credit_for_paper_solution_request(r)} for r in reqs]
