"""Paper solution phases, duty assignment, and completion (exam hub / dept coordinators)."""
from __future__ import annotations

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db import IntegrityError
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone
from django.views.decorators.http import require_http_methods

from core.exam_coordination_views import (
    _child_profile,
    _dept_child_only,
    _dept_parent_only,
    _is_hub_coordinator,
    _parent_profile,
)
from core.models import (
    Department,
    Faculty,
    PaperSolutionCompletionRequest,
    PaperSolutionDuty,
    PaperSolutionPhase,
    SupervisionDuty,
)
from core.paper_duty_scope import (
    history_paper_solution_completion_requests_for_child,
    paper_solution_duties_for_child_prof,
    pending_paper_solution_completion_requests_for_child,
    solution_phases_for_child_prof,
)
from core.paper_duty_views import (
    _institute_paper_access,
    _paper_coord_access,
)
from core.paper_solution_credits import credit_for_paper_solution_request
from core.semester_scope import institute_semester_for_exam_portal


def _solution_phases_for_user(request):
    if _institute_paper_access(request):
        from core.paper_duty_scope import solution_phases_institute_for_request

        return solution_phases_institute_for_request(request)
    if not _dept_parent_only(request):
        return PaperSolutionPhase.objects.none()
    prof = _parent_profile(request)
    if not prof:
        return PaperSolutionPhase.objects.none()
    if _is_hub_coordinator(prof):
        sem = institute_semester_for_exam_portal(request)
        if not sem:
            return PaperSolutionPhase.objects.none()
        return PaperSolutionPhase.objects.filter(
            hub_coordinator=request.user, institute_semester=sem
        ).order_by('name')
    return PaperSolutionPhase.objects.filter(department=prof.department).order_by('name')


def _get_solution_phase(request, phase_id) -> PaperSolutionPhase:
    return get_object_or_404(_solution_phases_for_user(request).filter(pk=phase_id))


def _faculty_choices_for_phase(request, phase: PaperSolutionPhase) -> list[Faculty]:
    prof = _parent_profile(request) if _dept_parent_only(request) else None
    if prof and _is_hub_coordinator(prof) and prof.institute_semester_id:
        dept_ids = Department.objects.filter(
            institute_semester_id=prof.institute_semester_id
        ).values_list('pk', flat=True)
        return list(Faculty.objects.filter(department_id__in=dept_ids).order_by('full_name'))
    if prof and prof.department_id:
        return list(Faculty.objects.filter(department_id=prof.department_id).order_by('full_name'))
    if phase.department_id:
        return list(Faculty.objects.filter(department_id=phase.department_id).order_by('full_name'))
    return list(Faculty.objects.all().order_by('full_name')[:500])


def _subject_choices_for_solution(request, phase: PaperSolutionPhase) -> list[str]:
    qs = SupervisionDuty.objects.exclude(subject_name='').exclude(subject_name__isnull=True)
    if _institute_paper_access(request):
        pass
    else:
        prof = _parent_profile(request)
        if prof and _is_hub_coordinator(prof):
            qs = qs.filter(
                phase__hub_coordinator=request.user,
                phase__institute_semester_id=prof.institute_semester_id,
            )
        elif prof and prof.department_id:
            qs = qs.filter(phase__department_id=prof.department_id)
        elif phase.department_id:
            qs = qs.filter(phase__department_id=phase.department_id)
    raw = qs.values_list('subject_name', flat=True).distinct()
    return sorted({(x or '').strip() for x in raw if (x or '').strip()}, key=str.upper)


@login_required
def paper_solution_dashboard(request):
    if _dept_child_only(request):
        prof = _child_profile(request)
        if not prof:
            messages.error(request, 'No profile.')
            return redirect('accounts:role_redirect')
        base = paper_solution_duties_for_child_prof(prof)
        phases = list(solution_phases_for_child_prof(prof))
        phase_id_set = {p.pk for p in phases}
        raw_phase = (request.GET.get('phase_id') or '').strip()
        selected_phase_id = None
        if raw_phase:
            try:
                selected_phase_id = int(raw_phase)
            except (TypeError, ValueError):
                selected_phase_id = None
        if selected_phase_id and selected_phase_id not in phase_id_set:
            selected_phase_id = None
        duties = base.filter(phase_id=selected_phase_id) if selected_phase_id else base
        pending = list(pending_paper_solution_completion_requests_for_child(prof))
        if selected_phase_id:
            pending = [r for r in pending if r.duty.phase_id == selected_phase_id]
        pending_enriched = [
            {'r': r, 'credit': credit_for_paper_solution_request(r)} for r in pending
        ]
        history = list(history_paper_solution_completion_requests_for_child(prof))
        if selected_phase_id:
            history = [r for r in history if r.duty.phase_id == selected_phase_id]
        history_enriched = []
        for r in history:
            cr = (
                credit_for_paper_solution_request(r)
                if r.status == PaperSolutionCompletionRequest.APPROVED
                else None
            )
            history_enriched.append({'r': r, 'credit': cr})
        return render(
            request,
            'core/exam_paper/solution_child_view.html',
            {
                'duties': duties,
                'profile': prof,
                'department_name': prof.department.name if prof.department_id else '',
                'pending_solution': pending,
                'pending_solution_enriched': pending_enriched,
                'history_solution_enriched': history_enriched,
                'phases': phases,
                'selected_phase_id': selected_phase_id,
            },
        )
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    phases = _solution_phases_for_user(request)
    return render(
        request,
        'core/exam_paper/solution_dashboard.html',
        {
            'phases': phases,
            'institute_scope_active': _institute_paper_access(request),
        },
    )


@login_required
@require_http_methods(['POST'])
def paper_solution_phase_add(request):
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    name = (request.POST.get('name') or '').strip()
    if not name:
        messages.error(request, 'Phase name is required.')
        return redirect('core:paper_solution_dashboard')
    if _dept_parent_only(request):
        prof = _parent_profile(request)
        if not prof:
            return redirect('accounts:role_redirect')
        if _is_hub_coordinator(prof):
            sem = institute_semester_for_exam_portal(request)
            if not sem:
                messages.error(request, 'Set an active academic semester first.')
                return redirect('core:paper_solution_dashboard')
            _, created = PaperSolutionPhase.objects.get_or_create(
                hub_coordinator=request.user,
                name=name,
                institute_semester=sem,
                department=None,
                institute_scope=False,
                defaults={'created_by': request.user},
            )
        else:
            if not prof.department_id:
                messages.error(request, 'Link a department first.')
                return redirect('core:dept_exam_dashboard')
            dept = prof.department
            _, created = PaperSolutionPhase.objects.get_or_create(
                department=dept,
                name=name,
                institute_scope=False,
                defaults={
                    'created_by': request.user,
                    'hub_coordinator': None,
                    'institute_semester': dept.institute_semester,
                },
            )
    elif _institute_paper_access(request):
        _, created = PaperSolutionPhase.objects.get_or_create(
            institute_scope=True,
            name=name,
            defaults={'created_by': request.user},
        )
    else:
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    if created:
        messages.success(request, f'Phase "{name}" created.')
    else:
        messages.info(request, f'Phase "{name}" already exists.')
    return redirect('core:paper_solution_dashboard')


@login_required
@require_http_methods(['POST'])
def paper_solution_phase_rename(request, phase_id):
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    phase = _get_solution_phase(request, phase_id)
    name = (request.POST.get('name') or '').strip()
    if not name:
        messages.error(request, 'Phase name is required.')
        return redirect('core:paper_solution_dashboard')
    phase.name = name
    try:
        phase.save(update_fields=['name'])
    except IntegrityError:
        messages.error(request, 'That phase name already exists in your scope.')
        return redirect('core:paper_solution_dashboard')
    messages.success(request, 'Phase renamed.')
    return redirect('core:paper_solution_dashboard')


@login_required
@require_http_methods(['POST'])
def paper_solution_phase_delete(request, phase_id):
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    phase = _get_solution_phase(request, phase_id)
    if phase.duties.exists():
        messages.error(request, 'Delete all duties in this phase first.')
        return redirect('core:paper_solution_phase_detail', phase_id=phase.id)
    phase.delete()
    messages.success(request, 'Phase deleted.')
    return redirect('core:paper_solution_dashboard')


@login_required
def paper_solution_phase_detail(request, phase_id):
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    phase = _get_solution_phase(request, phase_id)
    prof = _parent_profile(request) if _dept_parent_only(request) else None
    duties = phase.duties.select_related('faculty', 'faculty__department').order_by(
        'duty_date', 'subject_name', 'faculty_short_raw'
    )
    faculty_choices = _faculty_choices_for_phase(request, phase)
    subject_choices = _subject_choices_for_solution(request, phase)
    return render(
        request,
        'core/exam_paper/solution_phase_detail.html',
        {
            'phase': phase,
            'duties': duties,
            'profile': prof,
            'faculty_choices': faculty_choices,
            'subject_choices': subject_choices,
        },
    )


@login_required
@require_http_methods(['POST'])
def paper_solution_duty_add(request, phase_id):
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    phase = _get_solution_phase(request, phase_id)
    selected_ids = request.POST.getlist('faculty_ids')
    if not selected_ids:
        messages.error(request, 'Select at least one faculty member.')
        return redirect('core:paper_solution_phase_detail', phase_id=phase.id)
    subject = (request.POST.get('subject_name') or '').strip()
    if not subject:
        messages.error(request, 'Select a subject first.')
        return redirect('core:paper_solution_phase_detail', phase_id=phase.id)
    notes = (request.POST.get('notes') or '').strip()
    faculties = list(Faculty.objects.filter(pk__in=selected_ids))
    if not faculties:
        messages.error(request, 'Selected faculty were not found.')
        return redirect('core:paper_solution_phase_detail', phase_id=phase.id)
    created = 0
    for fac in faculties:
        PaperSolutionDuty.objects.create(
            phase=phase,
            faculty=fac,
            original_faculty=fac,
            faculty_short_raw=fac.short_name or '',
            subject_name=subject,
            notes=notes,
        )
        created += 1
    messages.success(request, f'Assigned paper solution duty for {subject} to {created} faculty member(s).')
    return redirect('core:paper_solution_phase_detail', phase_id=phase.id)


@login_required
@require_http_methods(['POST'])
def paper_solution_duty_delete(request, phase_id, duty_id):
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    phase = _get_solution_phase(request, phase_id)
    duty = get_object_or_404(PaperSolutionDuty, pk=duty_id, phase=phase)
    duty.delete()
    messages.success(request, 'Duty removed.')
    return redirect('core:paper_solution_phase_detail', phase_id=phase.id)


@login_required
@require_http_methods(['POST'])
def paper_solution_phase_clear(request, phase_id):
    if not _paper_coord_access(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    phase = _get_solution_phase(request, phase_id)
    n = phase.duties.count()
    phase.duties.all().delete()
    messages.success(request, f'Cleared {n} paper solution duty row(s).')
    return redirect('core:paper_solution_phase_detail', phase_id=phase.id)


@login_required
@require_http_methods(['POST'])
def paper_solution_completion_approve(request, pk):
    if not _paper_coord_access(request) and not _dept_child_only(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    req = get_object_or_404(
        PaperSolutionCompletionRequest.objects.select_related('duty', 'faculty'),
        pk=pk,
        status=PaperSolutionCompletionRequest.PENDING,
    )
    req.status = PaperSolutionCompletionRequest.APPROVED
    req.decided_at = timezone.now()
    req.decided_by = request.user
    req.save(update_fields=['status', 'decided_at', 'decided_by'])
    messages.success(request, 'Paper solution duty marked complete (approved).')
    nxt = (request.POST.get('next') or '').strip()
    if nxt:
        return redirect(nxt)
    return redirect('core:paper_solution_dashboard')


@login_required
@require_http_methods(['POST'])
def paper_solution_completion_dismiss(request, pk):
    if not _paper_coord_access(request) and not _dept_child_only(request):
        messages.error(request, 'Access denied.')
        return redirect('accounts:role_redirect')
    req = get_object_or_404(
        PaperSolutionCompletionRequest,
        pk=pk,
        status=PaperSolutionCompletionRequest.PENDING,
    )
    req.status = PaperSolutionCompletionRequest.REJECTED
    req.decided_at = timezone.now()
    req.decided_by = request.user
    req.save(update_fields=['status', 'decided_at', 'decided_by'])
    messages.info(request, 'Completion request dismissed.')
    return redirect('core:paper_solution_dashboard')
