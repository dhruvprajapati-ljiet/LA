"""Shared queries for paper duty phases (no view imports — avoids circular deps)."""
from __future__ import annotations

from django.db.models import Prefetch, Q

from core.semester_scope import (
    departments_for_exam_section_scope,
    exam_section_working_semester_ids,
    get_managed_institute_semester,
    is_exam_section_operator,
)

from core.models import (
    Department,
    Faculty,
    PaperCheckingAdjustedShare,
    PaperCheckingAllocation,
    PaperCheckingCompletionRequest,
    PaperCheckingDuty,
    PaperCheckingPhase,
    PaperSettingCompletionRequest,
    PaperSettingDuty,
    PaperSettingPhase,
    PaperSolutionCompletionRequest,
    PaperSolutionDuty,
    PaperSolutionPhase,
)
from core.exam_subunit_scope import hub_user_id_for_subunit_parent
from core.paper_checking_credits import credit_for_completion_request, subject_is_practical_for_duty
from core.paper_setting_credits import credit_for_paper_setting_request
from core.paper_solution_credits import credit_for_paper_solution_request


def checking_phases_institute():
    return PaperCheckingPhase.objects.filter(institute_scope=True).order_by('name')


def checking_phases_exam_section_scoped(request):
    ids = exam_section_working_semester_ids(request)
    if not ids:
        return PaperCheckingPhase.objects.none()
    dept_ids = departments_for_exam_section_scope(request).values_list('pk', flat=True)
    return (
        PaperCheckingPhase.objects.filter(
            Q(institute_scope=True)
            & (Q(institute_semester__isnull=True) | Q(institute_semester_id__in=ids))
            | Q(department_id__in=dept_ids)
            | Q(hub_coordinator__isnull=False, institute_semester_id__in=ids)
        )
        .distinct()
        .order_by('name')
    )


def setting_phases_exam_section_scoped(request):
    ids = exam_section_working_semester_ids(request)
    if not ids:
        return PaperSettingPhase.objects.none()
    dept_ids = departments_for_exam_section_scope(request).values_list('pk', flat=True)
    return (
        PaperSettingPhase.objects.filter(
            Q(institute_scope=True)
            & (Q(institute_semester__isnull=True) | Q(institute_semester_id__in=ids))
            | Q(department_id__in=dept_ids)
            | Q(hub_coordinator__isnull=False, institute_semester_id__in=ids)
        )
        .distinct()
        .order_by('name')
    )


def checking_phases_institute_for_request(request):
    if is_exam_section_operator(request):
        return checking_phases_exam_section_scoped(request)
    managed = get_managed_institute_semester(request)
    if managed:
        ids = [managed.pk]
        dept_ids = Department.objects.filter(institute_semester_id__in=ids).values_list('pk', flat=True)
        return (
            PaperCheckingPhase.objects.filter(
                Q(institute_scope=True)
                & (Q(institute_semester__isnull=True) | Q(institute_semester_id__in=ids))
                | Q(department_id__in=dept_ids)
                | Q(hub_coordinator__isnull=False, institute_semester_id__in=ids)
            )
            .distinct()
            .order_by('name')
        )
    return PaperCheckingPhase.objects.filter(institute_scope=True).order_by('name')


def checking_phases_hub_user(user, institute_semester_id: int | None = None):
    qs = PaperCheckingPhase.objects.filter(hub_coordinator=user)
    if institute_semester_id:
        qs = qs.filter(institute_semester_id=institute_semester_id)
    return qs.order_by('name')


def checking_phases_department(dept):
    return PaperCheckingPhase.objects.filter(department=dept).order_by('name')


def setting_phases_institute():
    return PaperSettingPhase.objects.filter(institute_scope=True).order_by('name')


def setting_phases_institute_for_request(request):
    if is_exam_section_operator(request):
        return setting_phases_exam_section_scoped(request)
    managed = get_managed_institute_semester(request)
    if managed:
        ids = [managed.pk]
        dept_ids = Department.objects.filter(institute_semester_id__in=ids).values_list('pk', flat=True)
        return (
            PaperSettingPhase.objects.filter(
                Q(institute_scope=True)
                & (Q(institute_semester__isnull=True) | Q(institute_semester_id__in=ids))
                | Q(department_id__in=dept_ids)
                | Q(hub_coordinator__isnull=False, institute_semester_id__in=ids)
            )
            .distinct()
            .order_by('name')
        )
    return PaperSettingPhase.objects.filter(institute_scope=True).order_by('name')


def setting_phases_hub_user(user, institute_semester_id: int | None = None):
    qs = PaperSettingPhase.objects.filter(hub_coordinator=user)
    if institute_semester_id:
        qs = qs.filter(institute_semester_id=institute_semester_id)
    return qs.order_by('name')


def setting_phases_department(dept):
    return PaperSettingPhase.objects.filter(department=dept).order_by('name')


def _phase_q_for_child_prof(prof):
    """Department-local phases plus this child's parent hub (examsy / examfy) phases."""
    parent = getattr(prof, 'parent', None)
    parts: list[Q] = []
    if getattr(prof, 'department_id', None):
        parts.append(Q(department_id=prof.department_id))
    hub_uid = hub_user_id_for_subunit_parent(parent)
    sem_id = getattr(parent, 'institute_semester_id', None) if parent else None
    if hub_uid and sem_id:
        parts.append(Q(hub_coordinator_id=hub_uid, institute_semester_id=sem_id))
    elif hub_uid:
        parts.append(Q(hub_coordinator_id=hub_uid))
    if not parts:
        return Q(pk__in=[])
    out = parts[0]
    for p in parts[1:]:
        out |= p
    return out


def checking_phases_for_child_prof(prof):
    """T1/T2/SEE created on the hub apply to every sub-unit under that hub."""
    return PaperCheckingPhase.objects.filter(_phase_q_for_child_prof(prof)).distinct().order_by('name')


def setting_phases_for_child_prof(prof):
    """Paper showing/setting phases created on the hub apply to that hub's sub-units."""
    return PaperSettingPhase.objects.filter(_phase_q_for_child_prof(prof)).distinct().order_by('name')


def solution_phases_institute():
    return PaperSolutionPhase.objects.filter(institute_scope=True).order_by('name')


def solution_phases_exam_section_scoped(request):
    ids = exam_section_working_semester_ids(request)
    if not ids:
        return PaperSolutionPhase.objects.none()
    dept_ids = departments_for_exam_section_scope(request).values_list('pk', flat=True)
    return (
        PaperSolutionPhase.objects.filter(
            Q(institute_scope=True)
            & (Q(institute_semester__isnull=True) | Q(institute_semester_id__in=ids))
            | Q(department_id__in=dept_ids)
            | Q(hub_coordinator__isnull=False, institute_semester_id__in=ids)
        )
        .distinct()
        .order_by('name')
    )


def solution_phases_institute_for_request(request):
    if is_exam_section_operator(request):
        return solution_phases_exam_section_scoped(request)
    managed = get_managed_institute_semester(request)
    if managed:
        ids = [managed.pk]
        dept_ids = Department.objects.filter(institute_semester_id__in=ids).values_list('pk', flat=True)
        return (
            PaperSolutionPhase.objects.filter(
                Q(institute_scope=True)
                & (Q(institute_semester__isnull=True) | Q(institute_semester_id__in=ids))
                | Q(department_id__in=dept_ids)
                | Q(hub_coordinator__isnull=False, institute_semester_id__in=ids)
            )
            .distinct()
            .order_by('name')
        )
    return PaperSolutionPhase.objects.filter(institute_scope=True).order_by('name')


def solution_phases_hub_user(user, institute_semester_id: int | None = None):
    qs = PaperSolutionPhase.objects.filter(hub_coordinator=user)
    if institute_semester_id:
        qs = qs.filter(institute_semester_id=institute_semester_id)
    return qs.order_by('name')


def solution_phases_department(dept):
    return PaperSolutionPhase.objects.filter(department=dept).order_by('name')


def solution_phases_for_child_prof(prof):
    return PaperSolutionPhase.objects.filter(_phase_q_for_child_prof(prof)).distinct().order_by('name')


def paper_checking_duties_for_child_prof(prof):
    """Duties where evaluators are assigned blocks for this sub-unit's attendance department only."""
    dept_id = prof.department_id
    q_phase = _phase_q_for_child_prof(prof) | Q(institute_scope=True)
    phase_ids = PaperCheckingPhase.objects.filter(q_phase).values_list('id', flat=True)
    return (
        PaperCheckingDuty.objects.filter(phase_id__in=phase_ids)
        .filter(allocations__department_id=dept_id)
        .select_related('phase', 'faculty')
        .prefetch_related('allocations__department')
        .distinct()
        .order_by('exam_date', 'subject_name')
    )


def pending_paper_check_completion_requests_for_child(prof):
    base_ids = paper_checking_duties_for_child_prof(prof).values_list('id', flat=True)
    return (
        PaperCheckingCompletionRequest.objects.filter(
            duty_id__in=base_ids,
            status=PaperCheckingCompletionRequest.PENDING,
        )
        .select_related('duty', 'duty__phase', 'faculty', 'faculty__department')
        .prefetch_related(
            Prefetch(
                'duty__adjusted_shares',
                queryset=PaperCheckingAdjustedShare.objects.select_related('faculty'),
            ),
        )
        .order_by('submitted_at')
    )


def history_paper_check_completion_requests_for_child(prof, limit: int = 250):
    """Accepted (approved) and dismissed completion requests for this sub-unit’s scope."""
    base_ids = paper_checking_duties_for_child_prof(prof).values_list('id', flat=True)
    return (
        PaperCheckingCompletionRequest.objects.filter(
            duty_id__in=base_ids,
            status__in=(
                PaperCheckingCompletionRequest.APPROVED,
                PaperCheckingCompletionRequest.REJECTED,
            ),
        )
        .select_related('duty', 'duty__phase', 'faculty', 'decided_by')
        .prefetch_related(
            Prefetch(
                'duty__adjusted_shares',
                queryset=PaperCheckingAdjustedShare.objects.select_related('faculty'),
            ),
        )
        .order_by('-decided_at', '-submitted_at', '-id')[:limit]
    )


def _paper_row_approved_credit(faculty: Faculty, duty: PaperCheckingDuty):
    req = (
        PaperCheckingCompletionRequest.objects.filter(
            duty_id=duty.pk, faculty=faculty, status=PaperCheckingCompletionRequest.APPROVED
        )
        .select_related('duty', 'duty__phase')
        .prefetch_related(
            Prefetch(
                'duty__allocations',
                queryset=PaperCheckingAllocation.objects.select_related('department'),
            ),
        )
        .order_by('-decided_at', '-id')
        .first()
    )
    return credit_for_completion_request(req) if req else None


def build_faculty_paper_checking_rows(faculty: Faculty) -> list[dict]:
    """Rows for faculty portal: original duties (when duty not split) + adjusted shares with paper_count and badge."""
    duty_ids_split = PaperCheckingAdjustedShare.objects.values_list('duty_id', flat=True).distinct()
    rows: list[dict] = []

    def _row_extras(duty: PaperCheckingDuty) -> dict:
        latest_req = (
            PaperCheckingCompletionRequest.objects.filter(
                duty_id=duty.pk,
                faculty=faculty,
            )
            .order_by('-submitted_at', '-id')
            .first()
        )
        pending = (
            latest_req
            if latest_req and latest_req.status == PaperCheckingCompletionRequest.PENDING
            else None
        )
        approved_req = (
            latest_req
            if latest_req and latest_req.status == PaperCheckingCompletionRequest.APPROVED
            else None
        )
        is_practical = subject_is_practical_for_duty(duty)
        submitted_display = ''
        if pending:
            submitted_display = pending.papers_for_faculty_display()
        elif approved_req:
            submitted_display = approved_req.papers_for_faculty_display()
        return {
            'is_practical': is_practical,
            'pending_submitted': submitted_display if pending else '',
            'approved_submitted': submitted_display if approved_req else '',
        }

    for share in (
        PaperCheckingAdjustedShare.objects.filter(faculty=faculty)
        .select_related('duty', 'duty__phase')
        .prefetch_related('duty__allocations__department')
        .order_by('duty__exam_date', 'duty__subject_name')
    ):
        extras = _row_extras(share.duty)
        rows.append(
            {
                'duty': share.duty,
                'paper_count': share.paper_count,
                'adjusted': True,
                'status': paper_checking_completion_ui_status(faculty, share.duty_id),
                'approved_credit': _paper_row_approved_credit(faculty, share.duty),
                **extras,
            }
        )
    for d in (
        PaperCheckingDuty.objects.filter(faculty=faculty)
        .exclude(pk__in=duty_ids_split)
        .select_related('phase')
        .prefetch_related('allocations__department')
        .order_by('exam_date', 'subject_name')
    ):
        extras = _row_extras(d)
        rows.append(
            {
                'duty': d,
                'paper_count': d.total_students,
                'adjusted': False,
                'status': paper_checking_completion_ui_status(faculty, d.pk),
                'approved_credit': _paper_row_approved_credit(faculty, d),
                **extras,
            }
        )
    rows.sort(key=lambda r: (r['duty'].exam_date, (r['duty'].subject_name or '').upper()))
    return rows


def paper_checking_completion_ui_status(faculty, duty_id: int) -> str:
    r = (
        PaperCheckingCompletionRequest.objects.filter(duty_id=duty_id, faculty=faculty)
        .order_by('-submitted_at', '-id')
        .first()
    )
    if not r:
        return 'open'
    if r.status == PaperCheckingCompletionRequest.APPROVED:
        return 'approved'
    if r.status == PaperCheckingCompletionRequest.PENDING:
        return 'pending'
    return 'open'


def paper_setting_duties_for_child_prof(prof):
    dept_id = prof.department_id
    q_phase = _phase_q_for_child_prof(prof) | Q(institute_scope=True)
    phase_ids = PaperSettingPhase.objects.filter(q_phase).values_list('id', flat=True)
    return (
        PaperSettingDuty.objects.filter(phase_id__in=phase_ids)
        .filter(
            Q(faculty__department_id=dept_id)
            | Q(original_faculty__department_id=dept_id)
        )
        .select_related('phase', 'faculty', 'original_faculty')
        .distinct()
        .order_by('duty_date', 'subject_name')
    )


def hub_managed_department_ids(prof) -> set[int]:
    """Attendance departments in this hub's selected working semester only.

    examsy-style hubs must not pull FY/SY rows from other academic periods
    (e.g. plain SY_1 vs SY_1(ODD 2026)).
    """
    sem_id = getattr(prof, 'institute_semester_id', None)
    if not sem_id:
        return set()
    return set(
        Department.objects.filter(institute_semester_id=sem_id).values_list('pk', flat=True)
    )


def pending_paper_setting_completion_requests_for_child(prof):
    base_ids = paper_setting_duties_for_child_prof(prof).values_list('id', flat=True)
    return (
        PaperSettingCompletionRequest.objects.filter(
            duty_id__in=base_ids,
            status=PaperSettingCompletionRequest.PENDING,
        )
        .select_related('duty', 'duty__phase', 'faculty', 'faculty__department')
        .order_by('submitted_at')
    )


def history_paper_setting_completion_requests_for_child(prof, limit: int = 250):
    base_ids = paper_setting_duties_for_child_prof(prof).values_list('id', flat=True)
    return (
        PaperSettingCompletionRequest.objects.filter(
            duty_id__in=base_ids,
            status__in=(
                PaperSettingCompletionRequest.APPROVED,
                PaperSettingCompletionRequest.REJECTED,
            ),
        )
        .select_related('duty', 'duty__phase', 'faculty', 'decided_by')
        .order_by('-decided_at', '-pk')[:limit]
    )


def pending_paper_setting_completion_requests_for_parent(prof):
    hub = bool(prof.parent_id is None and getattr(prof, 'is_hub_coordinator', False))
    if hub:
        dept_ids = hub_managed_department_ids(prof)
        scope = Q(
            duty__phase__hub_coordinator_id=prof.user_id,
            duty__phase__institute_semester_id=prof.institute_semester_id,
        )
        if dept_ids:
            scope |= Q(faculty__department_id__in=dept_ids)
        return (
            PaperSettingCompletionRequest.objects.filter(
                status=PaperSettingCompletionRequest.PENDING,
            )
            .filter(scope)
            .select_related('duty', 'duty__phase', 'faculty', 'faculty__department')
            .distinct()
            .order_by('submitted_at')
        )
    if not prof.department_id:
        return PaperSettingCompletionRequest.objects.none()
    return (
        PaperSettingCompletionRequest.objects.filter(
            status=PaperSettingCompletionRequest.PENDING,
            faculty__department_id=prof.department_id,
        )
        .select_related('duty', 'duty__phase', 'faculty', 'faculty__department')
        .order_by('submitted_at')
    )


def history_paper_setting_completion_requests_for_parent(prof, limit: int = 200):
    hub = bool(prof.parent_id is None and getattr(prof, 'is_hub_coordinator', False))
    qs = PaperSettingCompletionRequest.objects.filter(
        status__in=(
            PaperSettingCompletionRequest.APPROVED,
            PaperSettingCompletionRequest.REJECTED,
        )
    ).select_related('duty', 'duty__phase', 'faculty', 'decided_by')
    if hub:
        dept_ids = hub_managed_department_ids(prof)
        scope = Q(
            duty__phase__hub_coordinator_id=prof.user_id,
            duty__phase__institute_semester_id=prof.institute_semester_id,
        )
        if dept_ids:
            scope |= Q(faculty__department_id__in=dept_ids)
        qs = qs.filter(scope)
    elif prof.department_id:
        qs = qs.filter(faculty__department_id=prof.department_id)
    else:
        return []
    return list(qs.order_by('-decided_at', '-pk')[:limit])


def paper_setting_completion_ui_status(faculty, duty_id: int) -> str:
    r = (
        PaperSettingCompletionRequest.objects.filter(duty_id=duty_id, faculty=faculty)
        .order_by('-submitted_at', '-id')
        .first()
    )
    if not r:
        return 'open'
    if r.status == PaperSettingCompletionRequest.APPROVED:
        return 'approved'
    if r.status == PaperSettingCompletionRequest.PENDING:
        return 'pending'
    return 'open'


def _paper_setting_row_approved_credit(faculty, duty_id: int):
    r = (
        PaperSettingCompletionRequest.objects.filter(
            duty_id=duty_id,
            faculty=faculty,
            status=PaperSettingCompletionRequest.APPROVED,
        )
        .order_by('-decided_at')
        .first()
    )
    if r:
        return credit_for_paper_setting_request(r)
    return None


def build_faculty_paper_setting_rows(faculty):
    rows: list[dict] = []
    for d in (
        PaperSettingDuty.objects.filter(faculty=faculty)
        .select_related('phase')
        .order_by('duty_date', 'subject_name')
    ):
        rows.append(
            {
                'duty': d,
                'status': paper_setting_completion_ui_status(faculty, d.pk),
                'approved_credit': _paper_setting_row_approved_credit(faculty, d.pk),
            }
        )
    return rows


def paper_solution_duties_for_child_prof(prof):
    dept_id = prof.department_id
    q_phase = _phase_q_for_child_prof(prof) | Q(institute_scope=True)
    phase_ids = PaperSolutionPhase.objects.filter(q_phase).values_list('id', flat=True)
    return (
        PaperSolutionDuty.objects.filter(phase_id__in=phase_ids)
        .filter(
            Q(faculty__department_id=dept_id)
            | Q(original_faculty__department_id=dept_id)
        )
        .select_related('phase', 'faculty', 'original_faculty')
        .distinct()
        .order_by('duty_date', 'subject_name')
    )


def pending_paper_solution_completion_requests_for_child(prof):
    base_ids = paper_solution_duties_for_child_prof(prof).values_list('id', flat=True)
    return (
        PaperSolutionCompletionRequest.objects.filter(
            duty_id__in=base_ids,
            status=PaperSolutionCompletionRequest.PENDING,
        )
        .select_related('duty', 'duty__phase', 'faculty', 'faculty__department')
        .order_by('submitted_at')
    )


def history_paper_solution_completion_requests_for_child(prof, limit: int = 250):
    base_ids = paper_solution_duties_for_child_prof(prof).values_list('id', flat=True)
    return (
        PaperSolutionCompletionRequest.objects.filter(
            duty_id__in=base_ids,
            status__in=(
                PaperSolutionCompletionRequest.APPROVED,
                PaperSolutionCompletionRequest.REJECTED,
            ),
        )
        .select_related('duty', 'duty__phase', 'faculty', 'decided_by')
        .order_by('-decided_at', '-pk')[:limit]
    )


def pending_paper_solution_completion_requests_for_parent(prof):
    hub = bool(prof.parent_id is None and getattr(prof, 'is_hub_coordinator', False))
    if hub:
        dept_ids = hub_managed_department_ids(prof)
        scope = Q(
            duty__phase__hub_coordinator_id=prof.user_id,
            duty__phase__institute_semester_id=prof.institute_semester_id,
        )
        if dept_ids:
            scope |= Q(faculty__department_id__in=dept_ids)
        return (
            PaperSolutionCompletionRequest.objects.filter(
                status=PaperSolutionCompletionRequest.PENDING,
            )
            .filter(scope)
            .select_related('duty', 'duty__phase', 'faculty', 'faculty__department')
            .distinct()
            .order_by('submitted_at')
        )
    if not prof.department_id:
        return PaperSolutionCompletionRequest.objects.none()
    return (
        PaperSolutionCompletionRequest.objects.filter(
            status=PaperSolutionCompletionRequest.PENDING,
            faculty__department_id=prof.department_id,
        )
        .select_related('duty', 'duty__phase', 'faculty', 'faculty__department')
        .order_by('submitted_at')
    )


def history_paper_solution_completion_requests_for_parent(prof, limit: int = 200):
    hub = bool(prof.parent_id is None and getattr(prof, 'is_hub_coordinator', False))
    qs = PaperSolutionCompletionRequest.objects.filter(
        status__in=(
            PaperSolutionCompletionRequest.APPROVED,
            PaperSolutionCompletionRequest.REJECTED,
        )
    ).select_related('duty', 'duty__phase', 'faculty', 'decided_by')
    if hub:
        dept_ids = hub_managed_department_ids(prof)
        scope = Q(
            duty__phase__hub_coordinator_id=prof.user_id,
            duty__phase__institute_semester_id=prof.institute_semester_id,
        )
        if dept_ids:
            scope |= Q(faculty__department_id__in=dept_ids)
        qs = qs.filter(scope)
    elif prof.department_id:
        qs = qs.filter(faculty__department_id=prof.department_id)
    else:
        return []
    return list(qs.order_by('-decided_at', '-pk')[:limit])


def paper_solution_completion_ui_status(faculty, duty_id: int) -> str:
    r = (
        PaperSolutionCompletionRequest.objects.filter(duty_id=duty_id, faculty=faculty)
        .order_by('-submitted_at', '-id')
        .first()
    )
    if not r:
        return 'open'
    if r.status == PaperSolutionCompletionRequest.APPROVED:
        return 'approved'
    if r.status == PaperSolutionCompletionRequest.PENDING:
        return 'pending'
    return 'open'


def _paper_solution_row_approved_credit(faculty, duty_id: int):
    r = (
        PaperSolutionCompletionRequest.objects.filter(
            duty_id=duty_id,
            faculty=faculty,
            status=PaperSolutionCompletionRequest.APPROVED,
        )
        .order_by('-decided_at')
        .first()
    )
    if r:
        return credit_for_paper_solution_request(r)
    return None


def build_faculty_paper_solution_rows(faculty):
    rows: list[dict] = []
    for d in (
        PaperSolutionDuty.objects.filter(faculty=faculty)
        .select_related('phase')
        .order_by('duty_date', 'subject_name')
    ):
        rows.append(
            {
                'duty': d,
                'status': paper_solution_completion_ui_status(faculty, d.pk),
                'approved_credit': _paper_solution_row_approved_credit(faculty, d.pk),
            }
        )
    return rows
