"""Sub-unit proxy adjustment: supervision, paper checking, and paper showing."""
from __future__ import annotations

import re
from collections import defaultdict

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db import transaction
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.http import require_http_methods

from core.exam_subunit_scope import duty_visible_to_subunit, subunit_supervision_duty_filter_q
from core.models import (
    Faculty,
    PaperCheckingAdjustedShare,
    PaperCheckingAllocation,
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


def expand_block_range(raw: str) -> list[str]:
    """Expand sheet block text into individual selectable blocks."""
    text = (raw or '').strip()
    if not text:
        return []
    out: list[str] = []
    for chunk in re.split(r'\s*,\s*', text):
        chunk = chunk.strip()
        if not chunk:
            continue
        m = re.match(r'^(\d+)\s*(?:to|-)\s*(\d+)$', chunk, re.I)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            lo, hi = (a, b) if a <= b else (b, a)
            out.extend(str(i) for i in range(lo, hi + 1))
            continue
        if re.fullmatch(r'\d+(?:\.\d+)+', chunk):
            out.extend(p for p in chunk.split('.') if p)
            continue
        out.append(chunk)
    seen: set[str] = set()
    unique: list[str] = []
    for b in out:
        if b in seen:
            continue
        seen.add(b)
        unique.append(b)
    return unique


def format_block_list(blocks: list[str]) -> str:
    return ','.join(blocks)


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
    """Full-row proxy (legacy). Prefer apply_checking_block_proxy for block splits."""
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


def apply_checking_block_proxy(
    prof,
    *,
    duty: PaperCheckingDuty,
    allocation: PaperCheckingAllocation,
    block: str,
    paper_count: int,
    new_fac: Faculty,
) -> str:
    """
    Move one block + N papers from the allocated faculty to a proxy faculty.
    Source duty papers/blocks shrink; proxy gets a duty row with that block/papers.
    """
    if not paper_checking_duties_for_child_prof(prof).filter(pk=duty.pk).exists():
        return 'This paper-checking duty is outside your sub-unit.'
    if allocation.duty_id != duty.id:
        return 'Selected block does not belong to this duty.'

    block = (block or '').strip()
    if paper_count < 1:
        return 'Enter a positive number of papers.'

    old = duty.faculty
    if not old:
        return 'This duty has no allocated faculty to take papers from.'
    if new_fac.id == old.id:
        return 'Choose a different faculty to assign as proxy.'

    with transaction.atomic():
        duty = (
            PaperCheckingDuty.objects.select_for_update()
            .select_related('faculty', 'original_faculty', 'phase')
            .get(pk=duty.pk)
        )
        allocation = PaperCheckingAllocation.objects.select_for_update().get(pk=allocation.pk)
        if paper_count > duty.total_students:
            return f'Paper count cannot exceed the duty total ({duty.total_students}).'
        blocks = expand_block_range(allocation.block_range)
        if block not in blocks:
            return 'Selected block is not assigned on this duty.'

        remaining_blocks = [b for b in blocks if b != block]
        remaining_papers = duty.total_students - paper_count

        target = (
            PaperCheckingDuty.objects.select_for_update()
            .filter(
                phase_id=duty.phase_id,
                exam_date=duty.exam_date,
                subject_name=duty.subject_name,
                faculty_id=new_fac.id,
            )
            .first()
        )
        if target is None:
            target = PaperCheckingDuty.objects.create(
                phase_id=duty.phase_id,
                faculty=new_fac,
                original_faculty=duty.original_faculty or old,
                is_proxy=True,
                faculty_name_raw=duty.faculty_name_raw,
                evaluator_short_raw=new_fac.short_name or '',
                exam_date=duty.exam_date,
                subject_name=duty.subject_name,
                total_students=paper_count,
                deadline_date=duty.deadline_date,
                practical_evaluation_mode=duty.practical_evaluation_mode,
            )
        else:
            target.total_students = int(target.total_students or 0) + paper_count
            target.is_proxy = True
            if not target.original_faculty_id:
                target.original_faculty = duty.original_faculty or old
            target.save(update_fields=['total_students', 'is_proxy', 'original_faculty'])

        target_alloc = (
            PaperCheckingAllocation.objects.select_for_update()
            .filter(
                duty=target,
                department_id=allocation.department_id,
                department_code_raw=allocation.department_code_raw,
            )
            .first()
        )
        if target_alloc is None:
            PaperCheckingAllocation.objects.create(
                duty=target,
                department_id=allocation.department_id,
                department_code_raw=allocation.department_code_raw,
                block_range=block,
            )
        else:
            merged = expand_block_range(target_alloc.block_range)
            if block not in merged:
                merged.append(block)
            target_alloc.block_range = format_block_list(merged)
            target_alloc.save(update_fields=['block_range'])

        if remaining_blocks:
            allocation.block_range = format_block_list(remaining_blocks)
            allocation.save(update_fields=['block_range'])
        else:
            allocation.delete()

        PaperCheckingAdjustedShare.objects.filter(duty=duty).delete()
        PaperCheckingCompletionRequest.objects.filter(
            duty=duty, status=PaperCheckingCompletionRequest.PENDING
        ).delete()
        PaperCheckingAdjustedShare.objects.filter(duty=target).delete()
        PaperCheckingCompletionRequest.objects.filter(
            duty=target, status=PaperCheckingCompletionRequest.PENDING
        ).delete()

        if remaining_papers <= 0 or not duty.allocations.exists():
            duty.delete()
        else:
            duty.total_students = remaining_papers
            duty.save(update_fields=['total_students'])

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


def _checking_block_options(prof, duties: list[PaperCheckingDuty]) -> list[dict]:
    """
    Build selectable blocks for paper-checking proxy.

    One Excel evaluator row can have blocks under SY1–SY4 columns. Each block is listed
    individually with its department code, e.g. VHA / FCSP-2:
      SY1 — Block 3
      SY3 — Block 1
      SY3 — Block 9
      SY4 — Block 4
      SY4 — Block 5
      SY4 — Block 6
    """
    options = []
    for d in duties:
        if not d.faculty_id or not d.exam_date:
            continue
        for alloc in d.allocations.all():
            dept_code = (alloc.department_code_raw or '').strip().upper()
            if not dept_code and alloc.department_id:
                dept_code = (alloc.department.name or '').strip()
            if not dept_code:
                dept_code = 'DEPT'
            for block in expand_block_range(alloc.block_range):
                options.append(
                    {
                        'date': d.exam_date.isoformat(),
                        'faculty_id': d.faculty_id,
                        'faculty_label': (
                            f'{d.faculty.short_name} — {d.faculty.full_name}'
                            if d.faculty_id
                            else (d.evaluator_short_raw or d.faculty_name_raw or 'Unassigned')
                        ),
                        'duty_id': d.pk,
                        'allocation_id': alloc.pk,
                        'block': block,
                        'dept_code': dept_code,
                        'subject': d.subject_name or '',
                        'phase': d.phase.name if d.phase_id else '',
                        'papers': int(d.total_students or 0),
                        'label': (
                            f'{dept_code} — Block {block} — {d.subject_name} — {d.phase.name} '
                            f'(duty total {d.total_students} papers)'
                        ),
                    }
                )

    def _sort_key(opt):
        block = opt['block']
        try:
            block_key = (0, int(block))
        except (TypeError, ValueError):
            block_key = (1, str(block))
        return (opt['date'], opt['faculty_label'], opt['dept_code'], block_key, opt['subject'])

    options.sort(key=_sort_key)
    return options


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
        block_options = _checking_block_options(prof, duties)
        ctx['duties'] = duties
        ctx['duty_dates'] = sorted({d.exam_date for d in duties if d.exam_date})
        ctx['checking_block_options'] = block_options
        fac_map: dict[str, dict[int, str]] = defaultdict(dict)
        for opt in block_options:
            fac_map[opt['date']][opt['faculty_id']] = opt['faculty_label']
        ctx['checking_faculties_by_date'] = {
            dt: [
                {'id': fid, 'label': label}
                for fid, label in sorted(facs.items(), key=lambda x: x[1])
            ]
            for dt, facs in fac_map.items()
        }
        ctx['page_title'] = 'Paper checking adjustment'
        ctx['page_blurb'] = (
            'Pick date → faculty → one block (shown per SY1–SY4 column) → papers to move → proxy. '
            'Example: VHA with SY1:3, SY3:1,9, SY4:4,5,6 shows as 6 separate blocks. '
            'Only the chosen block and paper count leave the allocated faculty.'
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


def _handle_checking_block_post(request, prof):
    new_fac, err = resolve_proxy_faculty(request, prof)
    if err:
        messages.error(request, err)
        return redirect('core:dept_exam_proxy_checking')
    try:
        duty_id = int(request.POST.get('duty_id', ''))
        allocation_id = int(request.POST.get('allocation_id', ''))
        paper_count = int(request.POST.get('paper_count', ''))
    except (TypeError, ValueError):
        messages.error(request, 'Select faculty, block, and a valid paper count.')
        return redirect('core:dept_exam_proxy_checking')
    block = (request.POST.get('block') or '').strip()
    duty = get_object_or_404(
        PaperCheckingDuty.objects.select_related('faculty', 'original_faculty', 'phase'),
        pk=duty_id,
    )
    allocation = get_object_or_404(PaperCheckingAllocation, pk=allocation_id, duty=duty)
    old_name = (
        duty.faculty.full_name
        if duty.faculty_id
        else (duty.faculty_name_raw or 'allocated faculty')
    )
    err = apply_checking_block_proxy(
        prof,
        duty=duty,
        allocation=allocation,
        block=block,
        paper_count=paper_count,
        new_fac=new_fac,
    )
    if err:
        messages.error(request, err)
        return redirect('core:dept_exam_proxy_checking')
    messages.success(
        request,
        f'Proxy saved: Block {block} with {paper_count} paper(s) moved from {old_name} to {new_fac.full_name}.',
    )
    return redirect('core:dept_exam_proxy_checking')


def _handle_proxy_post(request, prof, kind: str):
    if kind == 'checking':
        return _handle_checking_block_post(request, prof)

    new_fac, err = resolve_proxy_faculty(request, prof)
    fail_name = {
        'supervision': 'core:dept_exam_proxy_supervision_page',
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
