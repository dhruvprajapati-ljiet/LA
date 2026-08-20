"""Mark duties complete (room/block) and combined fingertip analytics.

Completion pages work for sub-unit logins and hub/department coordinators
(e.g. examsy2026).
"""
from __future__ import annotations

from collections import defaultdict
from decimal import Decimal
from io import BytesIO

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db import transaction
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_http_methods
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.exam_proxy_adjustment import _child_or_redirect
from core.exam_subunit_scope import (
    duty_visible_to_subunit,
    group_supervision_duties_by_date,
    subunit_supervision_duty_filter_q,
)
from core.models import (
    PaperCheckingCompletionRequest,
    PaperCheckingDuty,
    PaperSettingCompletionRequest,
    PaperSettingDuty,
    PaperSolutionCompletionRequest,
    PaperSolutionDuty,
    SupervisionDuty,
)
from core.paper_checking_credits import credit_for_completion_request
from core.paper_duty_scope import (
    checking_phases_department,
    checking_phases_hub_user,
    paper_checking_duties_for_child_prof,
    paper_setting_duties_for_child_prof,
    paper_solution_duties_for_child_prof,
    setting_phases_department,
    setting_phases_hub_user,
    solution_phases_department,
    solution_phases_hub_user,
)
from core.paper_setting_credits import (
    credit_for_paper_setting_request,
    supervision_credit_for_phase,
)
from core.semester_scope import (
    child_must_select_exam_context,
    coordinator_child_profiles_qs,
    coordinator_must_select_exam_context,
    coordinator_parent_profiles_qs,
    get_active_child_exam_profile,
    get_active_parent_exam_profile,
)


def _is_hub_prof(prof) -> bool:
    return bool(prof and prof.parent_id is None and getattr(prof, 'is_hub_coordinator', False))


def _is_child_prof(prof) -> bool:
    return bool(prof and prof.parent_id)


def _completion_actor_or_redirect(request):
    """Hub / department coordinator or sub-unit can mark duties complete."""
    try:
        role = request.user.role_profile.role
    except Exception:
        role = ''
    if role == 'dept_exam_child':
        if child_must_select_exam_context(request):
            return None, redirect('core:dept_exam_child_select_context')
        prof = get_active_child_exam_profile(request)
        if not prof:
            messages.error(request, 'Your account has no department exam profile.')
            return None, redirect('accounts:role_redirect')
        return prof, None
    if role == 'dept_exam_parent':
        if coordinator_must_select_exam_context(request):
            return None, redirect('core:dept_exam_select_context')
        prof = get_active_parent_exam_profile(request)
        if not prof:
            messages.error(request, 'Your account has no department exam profile. Contact exam section.')
            return None, redirect('accounts:role_redirect')
        if prof.department_id is None and not _is_hub_prof(prof):
            return None, redirect('core:dept_exam_link_department')
        return prof, None
    messages.error(request, 'Access denied.')
    return None, redirect('accounts:role_redirect')


def _base_ctx(request, prof, *, title: str, blurb: str):
    is_child = _is_child_prof(prof)
    is_hub = _is_hub_prof(prof)
    subunit = (prof.subunit_code or '').strip().upper()
    if not subunit:
        subunit = 'HUB' if is_hub else 'DEPT'
    dept_label = ''
    if prof.department_id:
        dept_label = prof.department.name
    elif is_hub:
        dept_label = 'Hub — all sub-units'
    return {
        'profile': prof,
        'coord_child_profiles': list(
            coordinator_child_profiles_qs(request) if is_child else coordinator_parent_profiles_qs(request)
        ),
        'context_post_url': (
            'core:dept_exam_child_select_context' if is_child else 'core:dept_exam_select_context'
        ),
        'subunit': subunit,
        'dept_label': dept_label,
        'is_hub_completion': is_hub,
        'is_child_completion': is_child,
        'page_title': title,
        'page_blurb': blurb,
        'allow_bulk_complete': True,
    }


def _supervision_duties_qs(prof):
    if _is_child_prof(prof):
        return SupervisionDuty.objects.filter(subunit_supervision_duty_filter_q(prof))
    if _is_hub_prof(prof):
        return SupervisionDuty.objects.filter(
            phase__hub_coordinator_id=prof.user_id,
            phase__institute_semester_id=prof.institute_semester_id,
        )
    if prof.department_id:
        return SupervisionDuty.objects.filter(phase__department_id=prof.department_id)
    return SupervisionDuty.objects.none()


def _paper_checking_duties_qs(prof):
    if _is_child_prof(prof):
        return paper_checking_duties_for_child_prof(prof)
    if _is_hub_prof(prof):
        phase_ids = checking_phases_hub_user(prof.user, prof.institute_semester_id).values_list('id', flat=True)
        return (
            PaperCheckingDuty.objects.filter(phase_id__in=phase_ids)
            .select_related('phase', 'faculty')
            .prefetch_related('allocations__department')
            .distinct()
            .order_by('exam_date', 'subject_name')
        )
    if not prof.department_id:
        return PaperCheckingDuty.objects.none()
    phase_ids = checking_phases_department(prof.department).values_list('id', flat=True)
    return (
        PaperCheckingDuty.objects.filter(phase_id__in=phase_ids)
        .filter(allocations__department_id=prof.department_id)
        .select_related('phase', 'faculty')
        .prefetch_related('allocations__department')
        .distinct()
        .order_by('exam_date', 'subject_name')
    )


def _paper_setting_duties_qs(prof):
    if _is_child_prof(prof):
        return paper_setting_duties_for_child_prof(prof)
    if _is_hub_prof(prof):
        phase_ids = setting_phases_hub_user(prof.user, prof.institute_semester_id).values_list('id', flat=True)
        return (
            PaperSettingDuty.objects.filter(phase_id__in=phase_ids)
            .select_related('phase', 'faculty', 'original_faculty')
            .distinct()
            .order_by('duty_date', 'subject_name')
        )
    if not prof.department_id:
        return PaperSettingDuty.objects.none()
    phase_ids = setting_phases_department(prof.department).values_list('id', flat=True)
    return (
        PaperSettingDuty.objects.filter(phase_id__in=phase_ids)
        .filter(faculty__department_id=prof.department_id)
        .select_related('phase', 'faculty', 'original_faculty')
        .distinct()
        .order_by('duty_date', 'subject_name')
    )


def _supervision_visible(prof, duty) -> bool:
    if _is_child_prof(prof):
        return duty_visible_to_subunit(prof, duty)
    if _is_hub_prof(prof):
        return (
            duty.phase_id
            and duty.phase.hub_coordinator_id == prof.user_id
            and duty.phase.institute_semester_id == prof.institute_semester_id
        )
    return bool(prof.department_id and duty.phase_id and duty.phase.department_id == prof.department_id)


def _paper_checking_visible(prof, duty) -> bool:
    return _paper_checking_duties_qs(prof).filter(pk=duty.pk).exists()


def _paper_setting_visible(prof, duty) -> bool:
    return _paper_setting_duties_qs(prof).filter(pk=duty.pk).exists()


def _faculties_for_pc_complete(duty: PaperCheckingDuty, prof) -> list:
    from core.exam_coordination_views import _faculties_for_bulk_paper_check_child

    if _is_child_prof(prof) and prof.department_id:
        return _faculties_for_bulk_paper_check_child(duty, prof.department_id)
    facs = []
    seen = set()
    for sh in duty.adjusted_shares.all():
        if sh.faculty_id and sh.faculty_id not in seen:
            seen.add(sh.faculty_id)
            facs.append(sh.faculty)
    if facs:
        return facs
    if duty.faculty_id:
        return [duty.faculty]
    return []


def _parse_duty_ids(request) -> list[int]:
    ids = []
    for raw in request.POST.getlist('duty_ids'):
        try:
            ids.append(int(raw))
        except (TypeError, ValueError):
            continue
    return ids


def _completion_redirect(dest_name: str, iso: str = '', extra_get: str = ''):
    url = reverse(dest_name)
    q = extra_get or (f'date={iso}' if iso else '')
    if q:
        return redirect(f'{url}?{q}#date-{iso}' if iso else f'{url}?{q}')
    return redirect(url)


def _mark_supervision_complete(duty, room_no: str, block_no: str) -> bool:
    if duty.completion_status == SupervisionDuty.COMPLETED:
        return False
    duty.completion_status = SupervisionDuty.COMPLETED
    duty.room_no = room_no
    duty.block_no = block_no
    duty.completed_at = timezone.now()
    duty.save(update_fields=['completion_status', 'room_no', 'block_no', 'completed_at'])
    return True


def _pc_row_status(duty: PaperCheckingDuty) -> str:
    reqs = list(duty.completion_requests.all())
    approved = [r for r in reqs if r.status == PaperCheckingCompletionRequest.APPROVED]
    if approved:
        stamps = [r.decided_at or r.submitted_at for r in approved if (r.decided_at or r.submitted_at)]
        duty.completed_stamp = max(stamps) if stamps else None
        return 'done'
    if any(r.status == PaperCheckingCompletionRequest.PENDING for r in reqs):
        duty.completed_stamp = None
        return 'pending'
    duty.completed_stamp = None
    return 'open'


def _ps_row_status(duty: PaperSettingDuty) -> str:
    reqs = list(duty.completion_requests.all())
    approved = [r for r in reqs if r.status == PaperSettingCompletionRequest.APPROVED]
    if approved:
        stamps = [r.decided_at or r.submitted_at for r in approved if (r.decided_at or r.submitted_at)]
        duty.completed_stamp = max(stamps) if stamps else None
        return 'done'
    if any(r.status == PaperSettingCompletionRequest.PENDING for r in reqs):
        duty.completed_stamp = None
        return 'pending'
    duty.completed_stamp = None
    return 'open'


def _group_by_date(duties, date_attr: str) -> list[dict]:
    buckets: dict = {}
    order = []
    for d in duties:
        key = getattr(d, date_attr, None)
        if key not in buckets:
            buckets[key] = []
            order.append(key)
        buckets[key].append(d)
    groups = []
    for key in order:
        items = buckets[key]
        open_n = sum(1 for d in items if getattr(d, 'row_status', 'open') == 'open')
        pending_n = sum(1 for d in items if getattr(d, 'row_status', '') == 'pending')
        done_n = sum(1 for d in items if getattr(d, 'row_status', '') == 'done')
        iso = key.isoformat() if key else 'none'
        groups.append(
            {
                'date': key,
                'anchor': f'date-{iso}',
                'duties': items,
                'total': len(items),
                'open': open_n,
                'pending': pending_n,
                'done': done_n,
            }
        )
    return groups


@login_required
def dept_exam_completion_hub(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    ctx = _base_ctx(
        request,
        prof,
        title='Completion of duty report',
        blurb='Mark supervision complete with room and block. Approve paper checking and paper showing from the same place. Use bulk complete to mark many rows at once (testing).',
    )
    return render(request, 'core/exam_dept/completion_hub.html', ctx)


@login_required
def dept_exam_completion_supervision(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    duties = list(
        _supervision_duties_qs(prof)
        .select_related('faculty', 'original_faculty', 'phase')
        .order_by('supervision_date', 'time_slot', 'faculty__full_name')
    )
    focus = (request.GET.get('date') or '').strip()
    groups = group_supervision_duties_by_date(duties)
    if focus:
        groups = [g for g in groups if g['date'] and g['date'].isoformat() == focus]
    ctx = _base_ctx(
        request,
        prof,
        title='Supervision duty — mark complete',
        blurb='Tick rows and use Bulk complete, or enter Block / Room on one row. Empty bulk Block/Room is stored as — for testing.',
    )
    ctx['duty_date_groups'] = groups
    ctx['all_dates'] = [g['date'] for g in group_supervision_duties_by_date(duties)]
    ctx['focus_date'] = focus
    ctx['stats'] = {
        'total': len(duties),
        'open': sum(1 for d in duties if d.completion_status != SupervisionDuty.COMPLETED),
        'done': sum(1 for d in duties if d.completion_status == SupervisionDuty.COMPLETED),
    }
    return render(request, 'core/exam_dept/completion_supervision.html', ctx)


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_supervision_save(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    try:
        duty_id = int(request.POST.get('duty_id', ''))
    except (TypeError, ValueError):
        messages.error(request, 'Invalid duty.')
        return redirect('core:dept_exam_completion_supervision')
    duty = get_object_or_404(
        SupervisionDuty.objects.select_related('faculty', 'phase'),
        pk=duty_id,
    )
    if not _supervision_visible(prof, duty):
        messages.error(request, 'This duty is outside your scope.')
        return redirect('core:dept_exam_completion_supervision')
    if duty.completion_status == SupervisionDuty.COMPLETED:
        messages.info(request, 'This duty is already marked complete.')
        return redirect('core:dept_exam_completion_supervision')
    room_no = (request.POST.get('room_no') or '').strip()
    block_no = (request.POST.get('block_no') or '').strip()
    if not room_no or not block_no:
        messages.error(request, 'Room number and block number are required.')
        return redirect('core:dept_exam_completion_supervision')
    _mark_supervision_complete(duty, room_no, block_no)
    messages.success(
        request,
        f'Marked complete: {duty.faculty.full_name if duty.faculty_id else duty.faculty_name_raw} — Block {block_no}, Room {room_no}.',
    )
    iso = duty.supervision_date.isoformat() if duty.supervision_date else ''
    return _completion_redirect('core:dept_exam_completion_supervision', iso)


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_supervision_bulk(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    room_no = (request.POST.get('room_no') or '').strip() or '—'
    block_no = (request.POST.get('block_no') or '').strip() or '—'
    scope = (request.POST.get('scope') or 'selected').strip()
    qs = _supervision_duties_qs(prof).select_related('faculty', 'phase')
    focus = (request.POST.get('focus_date') or '').strip()
    if scope == 'all':
        duties = list(qs.exclude(completion_status=SupervisionDuty.COMPLETED))
    elif scope.startswith('date:'):
        iso = scope.split(':', 1)[1]
        duties = [
            d
            for d in qs.exclude(completion_status=SupervisionDuty.COMPLETED)
            if d.supervision_date and d.supervision_date.isoformat() == iso
        ]
        focus = iso
    else:
        wanted = set(_parse_duty_ids(request))
        duties = [d for d in qs.filter(pk__in=wanted) if d.completion_status != SupervisionDuty.COMPLETED]
    n = 0
    with transaction.atomic():
        for duty in duties:
            if not _supervision_visible(prof, duty):
                continue
            if _mark_supervision_complete(duty, room_no, block_no):
                n += 1
    if n:
        messages.success(request, f'Bulk complete: {n} supervision slot(s) marked done (Block {block_no}, Room {room_no}).')
    else:
        messages.info(request, 'No open supervision slots were selected.')
    return _completion_redirect('core:dept_exam_completion_supervision', focus)


@login_required
def dept_exam_completion_checking(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    duties = list(
        _paper_checking_duties_qs(prof)
        .select_related('faculty', 'original_faculty', 'phase')
        .prefetch_related('completion_requests', 'adjusted_shares__faculty')
    )
    for d in duties:
        d.row_status = _pc_row_status(d)
    focus = (request.GET.get('date') or '').strip()
    groups = _group_by_date(duties, 'exam_date')
    if focus:
        groups = [g for g in groups if (g['date'].isoformat() if g['date'] else 'none') == focus]
    ctx = _base_ctx(
        request,
        prof,
        title='Paper checking — mark complete',
        blurb='Tick rows and bulk-complete, or mark one duty. That approves the allocated faculty (same as coordinator approval).',
    )
    ctx['duty_date_groups'] = groups
    ctx['all_dates'] = [g['date'] for g in _group_by_date(duties, 'exam_date') if g['date']]
    ctx['focus_date'] = focus
    ctx['stats'] = {
        'total': len(duties),
        'open': sum(1 for d in duties if d.row_status == 'open'),
        'pending': sum(1 for d in duties if d.row_status == 'pending'),
        'done': sum(1 for d in duties if d.row_status == 'done'),
    }
    return render(request, 'core/exam_dept/completion_checking.html', ctx)


def _complete_checking_duty(duty, prof, user) -> int:
    from core.exam_coordination_views import _bulk_approve_paper_check_row

    facs = _faculties_for_pc_complete(duty, prof)
    n = 0
    for fac in facs:
        n += _bulk_approve_paper_check_row(duty, fac, user)
    return n


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_checking_save(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    try:
        duty_id = int(request.POST.get('duty_id', ''))
    except (TypeError, ValueError):
        messages.error(request, 'Invalid duty.')
        return redirect('core:dept_exam_completion_checking')
    duty = get_object_or_404(
        PaperCheckingDuty.objects.select_related('faculty', 'phase').prefetch_related(
            'adjusted_shares__faculty'
        ),
        pk=duty_id,
    )
    if not _paper_checking_visible(prof, duty):
        messages.error(request, 'This duty is outside your scope.')
        return redirect('core:dept_exam_completion_checking')
    facs = _faculties_for_pc_complete(duty, prof)
    if not facs:
        messages.error(request, 'Link this row to a faculty first.')
        return redirect('core:dept_exam_completion_checking')
    n = _complete_checking_duty(duty, prof, request.user)
    if n:
        messages.success(request, f'Paper checking marked complete for {n} faculty.')
    else:
        messages.info(request, 'This paper-checking duty is already approved.')
    iso = duty.exam_date.isoformat() if duty.exam_date else ''
    return _completion_redirect('core:dept_exam_completion_checking', iso)


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_checking_bulk(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    scope = (request.POST.get('scope') or 'selected').strip()
    focus = (request.POST.get('focus_date') or '').strip()
    qs = _paper_checking_duties_qs(prof).select_related('faculty', 'phase').prefetch_related(
        'completion_requests', 'adjusted_shares__faculty'
    )
    if scope == 'all':
        duties = list(qs)
    elif scope.startswith('date:'):
        iso = scope.split(':', 1)[1]
        if iso:
            duties = [d for d in qs if d.exam_date and d.exam_date.isoformat() == iso]
        else:
            duties = [d for d in qs if not d.exam_date]
        focus = iso
    else:
        wanted = set(_parse_duty_ids(request))
        duties = list(qs.filter(pk__in=wanted))
    n_duties = n_fac = 0
    with transaction.atomic():
        for duty in duties:
            if not _paper_checking_visible(prof, duty):
                continue
            if _pc_row_status(duty) == 'done':
                continue
            added = _complete_checking_duty(duty, prof, request.user)
            if added:
                n_duties += 1
                n_fac += added
    if n_duties:
        messages.success(
            request,
            f'Bulk complete: {n_duties} paper-checking dut(ies) approved ({n_fac} faculty row(s)).',
        )
    else:
        messages.info(request, 'No open paper-checking duties were selected.')
    return _completion_redirect('core:dept_exam_completion_checking', focus)


@login_required
def dept_exam_completion_showing(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    duties = list(
        _paper_setting_duties_qs(prof)
        .select_related('faculty', 'original_faculty', 'phase')
        .prefetch_related('completion_requests')
    )
    for d in duties:
        d.row_status = _ps_row_status(d)
    focus = (request.GET.get('date') or '').strip()
    groups = _group_by_date(duties, 'duty_date')
    if focus:
        groups = [g for g in groups if (g['date'].isoformat() if g['date'] else 'none') == focus]
    ctx = _base_ctx(
        request,
        prof,
        title='Paper showing — mark complete',
        blurb='Tick rows and bulk-complete, or mark one duty. That approves the allocated faculty.',
    )
    ctx['duty_date_groups'] = groups
    ctx['all_dates'] = [g['date'] for g in _group_by_date(duties, 'duty_date') if g['date']]
    ctx['focus_date'] = focus
    ctx['stats'] = {
        'total': len(duties),
        'open': sum(1 for d in duties if d.row_status == 'open'),
        'pending': sum(1 for d in duties if d.row_status == 'pending'),
        'done': sum(1 for d in duties if d.row_status == 'done'),
    }
    return render(request, 'core/exam_dept/completion_showing.html', ctx)


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_showing_save(request):
    from core.exam_coordination_views import _bulk_approve_paper_setting_row

    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    try:
        duty_id = int(request.POST.get('duty_id', ''))
    except (TypeError, ValueError):
        messages.error(request, 'Invalid duty.')
        return redirect('core:dept_exam_completion_showing')
    duty = get_object_or_404(
        PaperSettingDuty.objects.select_related('faculty', 'phase'),
        pk=duty_id,
    )
    if not _paper_setting_visible(prof, duty):
        messages.error(request, 'This duty is outside your scope.')
        return redirect('core:dept_exam_completion_showing')
    if not duty.faculty_id:
        messages.error(request, 'Link this row to a faculty first.')
        return redirect('core:dept_exam_completion_showing')
    n = _bulk_approve_paper_setting_row(duty, duty.faculty, request.user)
    if n:
        messages.success(request, f'Paper showing marked complete for {duty.faculty.full_name}.')
    else:
        messages.info(request, 'This paper-showing duty is already approved.')
    iso = duty.duty_date.isoformat() if duty.duty_date else ''
    return _completion_redirect('core:dept_exam_completion_showing', iso)


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_showing_bulk(request):
    from core.exam_coordination_views import _bulk_approve_paper_setting_row

    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    scope = (request.POST.get('scope') or 'selected').strip()
    focus = (request.POST.get('focus_date') or '').strip()
    qs = _paper_setting_duties_qs(prof).select_related('faculty', 'phase').prefetch_related(
        'completion_requests'
    )
    if scope == 'all':
        duties = list(qs)
    elif scope.startswith('date:'):
        iso = scope.split(':', 1)[1]
        if iso:
            duties = [d for d in qs if d.duty_date and d.duty_date.isoformat() == iso]
        else:
            duties = [d for d in qs if not d.duty_date]
        focus = iso
    else:
        wanted = set(_parse_duty_ids(request))
        duties = list(qs.filter(pk__in=wanted))
    n = 0
    with transaction.atomic():
        for duty in duties:
            if not _paper_setting_visible(prof, duty) or not duty.faculty_id:
                continue
            if _ps_row_status(duty) == 'done':
                continue
            n += _bulk_approve_paper_setting_row(duty, duty.faculty, request.user)
    if n:
        messages.success(request, f'Bulk complete: {n} paper-showing dut(ies) approved.')
    else:
        messages.info(request, 'No open paper-showing duties were selected.')
    return _completion_redirect('core:dept_exam_completion_showing', focus)


# ─── Paper solution completion ───────────────────────────────────────────────

def _paper_solution_duties_qs(prof):
    if _is_child_prof(prof):
        return paper_solution_duties_for_child_prof(prof)
    if _is_hub_prof(prof):
        phase_ids = solution_phases_hub_user(prof.user, prof.institute_semester_id).values_list('id', flat=True)
        return (
            PaperSolutionDuty.objects.filter(phase_id__in=phase_ids)
            .select_related('phase', 'faculty')
            .distinct()
            .order_by('subject_name', 'faculty__full_name')
        )
    if not prof.department_id:
        return PaperSolutionDuty.objects.none()
    phase_ids = solution_phases_department(prof.department).values_list('id', flat=True)
    return (
        PaperSolutionDuty.objects.filter(phase_id__in=phase_ids)
        .filter(faculty__department_id=prof.department_id)
        .select_related('phase', 'faculty')
        .distinct()
        .order_by('subject_name', 'faculty__full_name')
    )


def _paper_solution_visible(prof, duty) -> bool:
    return _paper_solution_duties_qs(prof).filter(pk=duty.pk).exists()


def _pso_row_status(duty: PaperSolutionDuty) -> str:
    reqs = list(duty.completion_requests.all())
    approved = [r for r in reqs if r.status == PaperSolutionCompletionRequest.APPROVED]
    if approved:
        stamps = [r.decided_at or r.submitted_at for r in approved if (r.decided_at or r.submitted_at)]
        duty.completed_stamp = max(stamps) if stamps else None
        return 'done'
    if any(r.status == PaperSolutionCompletionRequest.PENDING for r in reqs):
        duty.completed_stamp = None
        return 'pending'
    duty.completed_stamp = None
    return 'open'


def _approve_paper_solution_row(duty: PaperSolutionDuty, faculty, user) -> int:
    req, created = PaperSolutionCompletionRequest.objects.get_or_create(
        duty=duty,
        faculty=faculty,
        defaults={
            'status': PaperSolutionCompletionRequest.APPROVED,
            'submitted_at': timezone.now(),
            'decided_at': timezone.now(),
            'decided_by': user,
        },
    )
    if not created and req.status != PaperSolutionCompletionRequest.APPROVED:
        req.status = PaperSolutionCompletionRequest.APPROVED
        req.decided_at = timezone.now()
        req.decided_by = user
        req.save(update_fields=['status', 'decided_at', 'decided_by'])
        return 1
    return 1 if created else 0


@login_required
def dept_exam_completion_solution(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    duties = list(
        _paper_solution_duties_qs(prof)
        .select_related('phase', 'faculty')
        .prefetch_related('completion_requests')
    )
    for d in duties:
        d.row_status = _pso_row_status(d)
    focus = (request.GET.get('date') or '').strip()
    groups = _group_by_subject(duties)
    if focus:
        groups = [g for g in groups if g['subject'] == focus]
    ctx = _base_ctx(
        request,
        prof,
        title='Paper solution — mark complete',
        blurb='Approve paper solution duties. Mark one row or bulk-approve all open duties.',
    )
    ctx['duty_groups'] = groups
    ctx['all_subjects'] = sorted({d.subject_name or '' for d in duties if d.subject_name})
    ctx['focus_subject'] = focus
    ctx['stats'] = {
        'total': len(duties),
        'open': sum(1 for d in duties if d.row_status == 'open'),
        'pending': sum(1 for d in duties if d.row_status == 'pending'),
        'done': sum(1 for d in duties if d.row_status == 'done'),
    }
    return render(request, 'core/exam_dept/completion_solution.html', ctx)


def _group_by_subject(duties) -> list[dict]:
    buckets: dict = {}
    order = []
    for d in duties:
        key = d.subject_name or ''
        if key not in buckets:
            buckets[key] = []
            order.append(key)
        buckets[key].append(d)
    groups = []
    for key in order:
        items = buckets[key]
        open_n = sum(1 for d in items if getattr(d, 'row_status', 'open') == 'open')
        pending_n = sum(1 for d in items if getattr(d, 'row_status', '') == 'pending')
        done_n = sum(1 for d in items if getattr(d, 'row_status', '') == 'done')
        groups.append({
            'subject': key,
            'duties': items,
            'total': len(items),
            'open': open_n,
            'pending': pending_n,
            'done': done_n,
        })
    return groups


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_solution_save(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    try:
        duty_id = int(request.POST.get('duty_id', ''))
    except (TypeError, ValueError):
        messages.error(request, 'Invalid duty.')
        return redirect('core:dept_exam_completion_solution')
    duty = get_object_or_404(
        PaperSolutionDuty.objects.select_related('faculty', 'phase').prefetch_related('completion_requests'),
        pk=duty_id,
    )
    if not _paper_solution_visible(prof, duty):
        messages.error(request, 'This duty is outside your scope.')
        return redirect('core:dept_exam_completion_solution')
    if not duty.faculty_id:
        messages.error(request, 'No faculty linked to this duty.')
        return redirect('core:dept_exam_completion_solution')
    n = _approve_paper_solution_row(duty, duty.faculty, request.user)
    if n:
        messages.success(request, f'Paper solution marked complete for {duty.faculty.full_name}.')
    else:
        messages.info(request, 'This paper solution duty is already approved.')
    return redirect('core:dept_exam_completion_solution')


@login_required
@require_http_methods(['POST'])
def dept_exam_completion_solution_bulk(request):
    prof, redir = _completion_actor_or_redirect(request)
    if redir:
        return redir
    scope = (request.POST.get('scope') or 'selected').strip()
    qs = _paper_solution_duties_qs(prof).select_related('faculty', 'phase').prefetch_related('completion_requests')
    if scope == 'all':
        duties = list(qs)
    else:
        wanted = set(_parse_duty_ids(request))
        duties = list(qs.filter(pk__in=wanted))
    n = 0
    with transaction.atomic():
        for duty in duties:
            if not _paper_solution_visible(prof, duty) or not duty.faculty_id:
                continue
            if _pso_row_status(duty) == 'done':
                continue
            n += _approve_paper_solution_row(duty, duty.faculty, request.user)
    if n:
        messages.success(request, f'Bulk complete: {n} paper-solution dut(ies) approved.')
    else:
        messages.info(request, 'No open paper-solution duties were selected.')
    return redirect('core:dept_exam_completion_solution')


def _build_child_analytics(prof):
    duties = list(
        SupervisionDuty.objects.filter(subunit_supervision_duty_filter_q(prof))
        .select_related('faculty', 'original_faculty', 'phase')
        .order_by('supervision_date', 'faculty__full_name')
    )
    pc_duties = list(
        paper_checking_duties_for_child_prof(prof)
        .select_related('faculty', 'phase')
        .prefetch_related('completion_requests__faculty', 'completion_requests__duty__phase')
    )
    ps_duties = list(
        paper_setting_duties_for_child_prof(prof)
        .select_related('faculty', 'phase')
        .prefetch_related('completion_requests__faculty', 'completion_requests__duty__phase')
    )
    fac_map = {}

    def row_for(fac):
        if not fac:
            return None
        if fac.pk not in fac_map:
            fac_map[fac.pk] = {
                'faculty': fac,
                'sup_total': 0,
                'sup_open': 0,
                'sup_done': 0,
                'sup_proxy': 0,
                'sup_credit': Decimal('0'),
                'pc_total': 0,
                'pc_done': 0,
                'pc_credit': Decimal('0'),
                'ps_total': 0,
                'ps_done': 0,
                'ps_credit': Decimal('0'),
            }
        return fac_map[fac.pk]

    for d in duties:
        r = row_for(d.faculty)
        if not r:
            continue
        r['sup_total'] += 1
        if d.completion_status == SupervisionDuty.COMPLETED:
            r['sup_done'] += 1
            r['sup_credit'] += supervision_credit_for_phase(
                d.faculty.department_id if d.faculty_id else None,
                d.phase.name if d.phase_id else '',
            )
        else:
            r['sup_open'] += 1
        if d.is_proxy:
            r['sup_proxy'] += 1

    pc_approved = []
    for d in pc_duties:
        r = row_for(d.faculty)
        if r:
            r['pc_total'] += 1
        d.row_status = _pc_row_status(d)
        for req in d.completion_requests.all():
            if req.status != PaperCheckingCompletionRequest.APPROVED:
                continue
            rr = row_for(req.faculty)
            if not rr:
                continue
            cr = credit_for_completion_request(req)
            rr['pc_done'] += 1
            rr['pc_credit'] += cr
            pc_approved.append({'req': req, 'credit': cr, 'duty': d})

    ps_approved = []
    for d in ps_duties:
        r = row_for(d.faculty)
        if r:
            r['ps_total'] += 1
        d.row_status = _ps_row_status(d)
        for req in d.completion_requests.all():
            if req.status != PaperSettingCompletionRequest.APPROVED:
                continue
            rr = row_for(req.faculty)
            if not rr:
                continue
            cr = credit_for_paper_setting_request(req)
            rr['ps_done'] += 1
            rr['ps_credit'] += cr
            ps_approved.append({'req': req, 'credit': cr, 'duty': d})

    faculty_rows = []
    for r in fac_map.values():
        r['total_credit'] = r['sup_credit'] + r['pc_credit'] + r['ps_credit']
        faculty_rows.append(r)
    faculty_rows.sort(key=lambda x: x['faculty'].full_name)

    date_groups = group_supervision_duties_by_date(duties)
    stats = {
        'sup_total': len(duties),
        'sup_open': sum(1 for d in duties if d.completion_status != SupervisionDuty.COMPLETED),
        'sup_done': sum(1 for d in duties if d.completion_status == SupervisionDuty.COMPLETED),
        'sup_dates': len(date_groups),
        'pc_total': len(pc_duties),
        'pc_done': sum(1 for d in pc_duties if d.row_status == 'done'),
        'ps_total': len(ps_duties),
        'ps_done': sum(1 for d in ps_duties if d.row_status == 'done'),
        'faculty_n': len(faculty_rows),
        'credit_total': sum((r['total_credit'] for r in faculty_rows), Decimal('0')),
    }
    return {
        'duties': duties,
        'pc_duties': pc_duties,
        'ps_duties': ps_duties,
        'faculty_rows': faculty_rows,
        'date_groups': date_groups,
        'pc_approved': pc_approved,
        'ps_approved': ps_approved,
        'stats': stats,
    }


@login_required
def dept_exam_child_analytics(request):
    prof, redir = _child_or_redirect(request)
    if redir:
        return redir
    data = _build_child_analytics(prof)
    ctx = _base_ctx(
        request,
        prof,
        title='Analytics',
        blurb='Faculty-wise slots, completion, and credits for supervision, paper checking, and paper showing. Download Excel for the full report.',
    )
    ctx.update(data)
    return render(request, 'core/exam_dept/child_analytics.html', ctx)


@login_required
def dept_exam_child_analytics_excel(request):
    prof, redir = _child_or_redirect(request)
    if redir:
        return redir
    data = _build_child_analytics(prof)
    code = (prof.subunit_code or '').strip().upper() or 'SUBUNIT'
    wb = Workbook()
    head_fill = PatternFill('solid', fgColor='1E293B')
    head_font = Font(bold=True, color='FFFFFF')

    def style_header(ws, ncols):
        for col in range(1, ncols + 1):
            cell = ws.cell(1, col)
            cell.fill = head_fill
            cell.font = head_font
            cell.alignment = Alignment(horizontal='center')
        for col in range(1, ncols + 1):
            ws.column_dimensions[get_column_letter(col)].width = 18

    ws = wb.active
    ws.title = 'Faculty summary'
    headers = [
        'Faculty',
        'Short',
        'Department',
        'Sup slots',
        'Sup open',
        'Sup done',
        'Sup proxy',
        'Sup credits',
        'PC duties',
        'PC approved',
        'PC credits',
        'PS duties',
        'PS approved',
        'PS credits',
        'Total credits',
    ]
    ws.append(headers)
    for r in data['faculty_rows']:
        f = r['faculty']
        ws.append(
            [
                f.full_name,
                f.short_name,
                f.department.name if f.department_id else '',
                r['sup_total'],
                r['sup_open'],
                r['sup_done'],
                r['sup_proxy'],
                float(r['sup_credit']),
                r['pc_total'],
                r['pc_done'],
                float(r['pc_credit']),
                r['ps_total'],
                r['ps_done'],
                float(r['ps_credit']),
                float(r['total_credit']),
            ]
        )
    style_header(ws, len(headers))

    ws2 = wb.create_sheet('Supervision duties')
    h2 = ['Date', 'Time', 'Phase', 'Faculty', 'Short name', 'Original', 'Proxy', 'Status', 'Block', 'Room', 'Subject', 'Completed at']
    ws2.append(h2)
    for d in data['duties']:
        ws2.append(
            [
                d.supervision_date.isoformat() if d.supervision_date else '',
                d.time_slot or '',
                d.phase.name if d.phase_id else '',
                d.faculty.full_name if d.faculty_id else (d.faculty_name_raw or ''),
                d.faculty.short_name if d.faculty_id else (d.faculty_short_raw or ''),
                d.original_faculty.full_name if d.original_faculty_id else '',
                'Y' if d.is_proxy else '',
                d.get_completion_status_display(),
                d.block_no or '',
                d.room_no or '',
                d.subject_name or '',
                timezone.localtime(d.completed_at).strftime('%d %b %Y, %I:%M %p') if d.completed_at else '',
            ]
        )
    style_header(ws2, len(h2))

    ws3 = wb.create_sheet('Paper checking')
    h3 = ['Exam date', 'Phase', 'Faculty', 'Short name', 'Subject', 'Papers', 'Status', 'Approved credit']
    ws3.append(h3)
    pc_credit_by_duty = defaultdict(lambda: Decimal('0'))
    for item in data['pc_approved']:
        pc_credit_by_duty[item['duty'].pk] += item['credit']
    for d in data['pc_duties']:
        ws3.append(
            [
                d.exam_date.isoformat() if d.exam_date else '',
                d.phase.name if d.phase_id else '',
                d.faculty.full_name if d.faculty_id else (d.faculty_name_raw or ''),
                d.faculty.short_name if d.faculty_id else (d.evaluator_short_raw or ''),
                d.subject_name or '',
                d.total_students,
                d.row_status,
                float(pc_credit_by_duty.get(d.pk, Decimal('0'))),
            ]
        )
    style_header(ws3, len(h3))

    ws4 = wb.create_sheet('Paper showing')
    h4 = ['Date', 'Phase', 'Faculty', 'Short name', 'Subject', 'Status', 'Approved credit']
    ws4.append(h4)
    ps_credit_by_duty = defaultdict(lambda: Decimal('0'))
    for item in data['ps_approved']:
        ps_credit_by_duty[item['duty'].pk] += item['credit']
    for d in data['ps_duties']:
        ws4.append(
            [
                d.duty_date.isoformat() if d.duty_date else '',
                d.phase.name if d.phase_id else '',
                d.faculty.full_name if d.faculty_id else (d.faculty_name_raw or ''),
                d.faculty.short_name if d.faculty_id else (d.faculty_short_raw or ''),
                d.subject_name or '',
                d.row_status,
                float(ps_credit_by_duty.get(d.pk, Decimal('0'))),
            ]
        )
    style_header(ws4, len(h4))

    ws5 = wb.create_sheet('Dates')
    ws5.append(['Date', 'Slots', 'Open', 'Done'])
    for g in data['date_groups']:
        ws5.append(
            [
                g['date'].isoformat() if g['date'] else '',
                g['total'],
                g['open'],
                g['done'],
            ]
        )
    style_header(ws5, 4)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    resp = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{code}_exam_analytics.xlsx"'
    return resp
