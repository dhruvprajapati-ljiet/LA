"""Sub-unit proxy adjustment: supervision, paper checking, and paper showing."""
from __future__ import annotations

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db import transaction
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.http import require_http_methods

from core.exam_subunit_scope import duty_visible_to_subunit, subunit_supervision_duty_filter_q
from core.models import (
    Faculty,
    PaperCheckingAdjustedShare,
    PaperCheckingCompletionRequest,
    PaperCheckingDuty,
    PaperSettingCompletionRequest,
    PaperSettingDuty,
    SupervisionDuty,
)
from core.paper_duty_scope import (
    paper_checking_duties_for_child_prof,
    paper_setting_duties_for_child_prof,
)
from core.semester_scope import (
    child_must_select_exam_context,
    coordinator_child_profiles_qs,
    get_active_child_exam_profile,
)
from core.supervision_excel import ensure_visiting_faculty, match_faculty_global


def _dept_child_only(request) -> bool:
    try:
        return request.user.role_profile.role == 'dept_exam_child'
    except Exception:
        return False


def _child_or_redirect(request):
    if not _dept_child_only(request):
        messages.error(request, 'Only sub-unit exam coordinators can use proxy adjustment.')
        return None, redirect('accounts:role_redirect')
    if child_must_select_exam_context(request):
        return None, redirect('core:dept_exam_child_select_context')
    prof = get_active_child_exam_profile(request)
    if not prof:
        messages.error(request, 'Your account has no department exam profile.')
        return None, redirect('accounts:role_redirect')
    return prof, None


def _global_faculty_qs():
    return Faculty.objects.select_related('department').order_by('department__name', 'full_name')


def resolve_proxy_faculty(request, prof) -> tuple[Faculty | None, str | None]:
    """Return (faculty, error). Supports dropdown id or Others + typed name."""
    raw_id = (request.POST.get('to_faculty_id') or '').strip()
    other_name = (request.POST.get('other_faculty_name') or '').strip()
    if raw_id.lower() in ('others', 'other'):
        if not other_name:
            return None, 'Enter the faculty name for Others.'
        fac = match_faculty_global(other_name, '')
        if fac:
            return fac, None
        sem = getattr(prof, 'institute_semester', None)
        if not sem and prof.department_id:
            sem = prof.department.institute_semester
        if not sem:
            return None, 'Cannot create a visiting faculty without an academic semester.'
        return ensure_visiting_faculty(sem, other_name, ''), None
    try:
        fid = int(raw_id)
    except (TypeError, ValueError):
        return None, 'Choose a faculty to assign as proxy, or pick Others and type the name.'
    fac = Faculty.objects.filter(pk=fid).select_related('department').first()
    if not fac:
        return None, 'Invalid faculty selected.'
    return fac, None


def _keep_original(duty, old_faculty):
    if not duty.original_faculty_id and old_faculty:
        duty.original_faculty = old_faculty


def apply_supervision_proxy(prof, duty: SupervisionDuty, new_fac: Faculty) -> str:
    if not duty_visible_to_subunit(prof, duty):
        return 'This duty is outside your sub-unit.'
    if not duty.faculty_id:
        return 'Link this row to a faculty first (parent phase screen).'
    if new_fac.id == duty.faculty_id:
        return 'Choose a different faculty to assign as proxy.'
    old = duty.faculty
    duty.faculty = new_fac
    duty.is_proxy = True
    _keep_original(duty, old)
    duty.completion_status = SupervisionDuty.OPEN
    duty.room_no = ''
    duty.block_no = ''
    duty.completed_at = None
    duty.save()
    return ''


def apply_checking_proxy(prof, duty: PaperCheckingDuty, new_fac: Faculty) -> str:
    if not paper_checking_duties_for_child_prof(prof).filter(pk=duty.pk).exists():
        return 'This paper-checking duty is outside your sub-unit.'
    old = duty.faculty
    if old and new_fac.id == old.id:
        return 'Choose a different faculty to assign as proxy.'
    with transaction.atomic():
        duty.faculty = new_fac
        duty.is_proxy = True
        _keep_original(duty, old)
        duty.save()
        PaperCheckingAdjustedShare.objects.filter(duty=duty).delete()
        PaperCheckingCompletionRequest.objects.filter(
            duty=duty, status=PaperCheckingCompletionRequest.PENDING
        ).delete()
    return ''


def apply_showing_proxy(prof, duty: PaperSettingDuty, new_fac: Faculty) -> str:
    if not paper_setting_duties_for_child_prof(prof).filter(pk=duty.pk).exists():
        return 'This paper-showing duty is outside your sub-unit.'
    old = duty.faculty
    if old and new_fac.id == old.id:
        return 'Choose a different faculty to assign as proxy.'
    with transaction.atomic():
        duty.faculty = new_fac
        duty.is_proxy = True
        _keep_original(duty, old)
        duty.save()
        PaperSettingCompletionRequest.objects.filter(
            duty=duty, status=PaperSettingCompletionRequest.PENDING
        ).delete()
    return ''


def _page_context(request, prof, *, kind: str):
    code = (prof.subunit_code or '').strip().upper()
    ctx = {
        'profile': prof,
        'coord_child_profiles': list(coordinator_child_profiles_qs(request)),
        'subunit': code,
        'kind': kind,
        'global_faculty': _global_faculty_qs(),
    }
    if kind == 'supervision':
        duties = list(
            SupervisionDuty.objects.filter(subunit_supervision_duty_filter_q(prof))
            .select_related('faculty', 'original_faculty', 'phase')
            .order_by('supervision_date', 'time_slot', 'faculty__full_name')
        )
        ctx['duties'] = duties
        ctx['duty_dates'] = sorted({d.supervision_date for d in duties if d.supervision_date})
        ctx['page_title'] = 'Supervision duty adjustment'
        ctx['page_blurb'] = (
            'First pick the exam date. Then only that day’s allocated slots appear. '
            'Choose the proxy faculty, or Others to type a name.'
        )
    elif kind == 'checking':
        duties = list(
            paper_checking_duties_for_child_prof(prof).select_related(
                'faculty', 'original_faculty', 'phase'
            )
        )
        ctx['duties'] = duties
        ctx['duty_dates'] = sorted({d.exam_date for d in duties if d.exam_date})
        ctx['page_title'] = 'Paper checking adjustment'
        ctx['page_blurb'] = (
            'First pick the exam date. Then only that day’s allocated paper-checking duties appear. '
            'Pending submissions on the chosen row are cleared so the new faculty can submit.'
        )
    else:
        duties = list(
            paper_setting_duties_for_child_prof(prof).select_related(
                'faculty', 'original_faculty', 'phase'
            )
        )
        ctx['duties'] = duties
        ctx['duty_dates'] = sorted({d.duty_date for d in duties if d.duty_date})
        ctx['page_title'] = 'Paper showing adjustment'
        ctx['page_blurb'] = (
            'First pick the date. Then only that day’s allocated paper-showing duties appear. '
            'Pending submissions on the chosen row are cleared so the new faculty can submit.'
        )
    return ctx


@login_required
def dept_exam_proxy_hub(request):
    prof, redir = _child_or_redirect(request)
    if redir:
        return redir
    code = (prof.subunit_code or '').strip().upper()
    return render(
        request,
        'core/exam_dept/proxy_hub.html',
        {
            'profile': prof,
            'coord_child_profiles': list(coordinator_child_profiles_qs(request)),
            'subunit': code,
        },
    )


def _handle_proxy_post(request, prof, kind: str):
    new_fac, err = resolve_proxy_faculty(request, prof)
    fail_name = {
        'supervision': 'core:dept_exam_proxy_supervision_page',
        'checking': 'core:dept_exam_proxy_checking',
        'showing': 'core:dept_exam_proxy_showing',
    }[kind]
    if err:
        messages.error(request, err)
        return redirect(fail_name)
    try:
        duty_id = int(request.POST.get('duty_id', ''))
    except (TypeError, ValueError):
        messages.error(request, 'Select an allocated duty first.')
        return redirect(fail_name)
    if kind == 'supervision':
        duty = get_object_or_404(SupervisionDuty.objects.select_related('faculty'), pk=duty_id)
        err = apply_supervision_proxy(prof, duty, new_fac)
        old_name = duty.original_faculty.full_name if duty.original_faculty_id else 'allocated faculty'
    elif kind == 'checking':
        duty = get_object_or_404(PaperCheckingDuty.objects.select_related('faculty'), pk=duty_id)
        err = apply_checking_proxy(prof, duty, new_fac)
        old_name = (
            duty.original_faculty.full_name
            if duty.original_faculty_id
            else (duty.faculty_name_raw or 'allocated faculty')
        )
    else:
        duty = get_object_or_404(PaperSettingDuty.objects.select_related('faculty'), pk=duty_id)
        err = apply_showing_proxy(prof, duty, new_fac)
        old_name = (
            duty.original_faculty.full_name
            if duty.original_faculty_id
            else (duty.faculty_name_raw or 'allocated faculty')
        )
    if err:
        messages.error(request, err)
        return redirect(fail_name)
    messages.success(
        request,
        f'Proxy set: duty moved to {new_fac.full_name} (original: {old_name}).',
    )
    return redirect(fail_name)


@login_required
@require_http_methods(['GET', 'POST'])
def dept_exam_proxy_supervision_page(request):
    prof, redir = _child_or_redirect(request)
    if redir:
        return redir
    if request.method == 'POST':
        return _handle_proxy_post(request, prof, 'supervision')
    return render(
        request,
        'core/exam_dept/proxy_adjustment.html',
        _page_context(request, prof, kind='supervision'),
    )


@login_required
@require_http_methods(['GET', 'POST'])
def dept_exam_proxy_checking(request):
    prof, redir = _child_or_redirect(request)
    if redir:
        return redir
    if request.method == 'POST':
        return _handle_proxy_post(request, prof, 'checking')
    return render(
        request,
        'core/exam_dept/proxy_adjustment.html',
        _page_context(request, prof, kind='checking'),
    )


@login_required
@require_http_methods(['GET', 'POST'])
def dept_exam_proxy_showing(request):
    prof, redir = _child_or_redirect(request)
    if redir:
        return redir
    if request.method == 'POST':
        return _handle_proxy_post(request, prof, 'showing')
    return render(
        request,
        'core/exam_dept/proxy_adjustment.html',
        _page_context(request, prof, kind='showing'),
    )
