"""Hub / department-coordinator fingertip analytics: faculty, phase, department, division."""
from __future__ import annotations

from decimal import Decimal
from io import BytesIO

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db.models import Prefetch
from django.http import HttpResponse
from django.shortcuts import redirect, render
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.exam_child_reports import _pc_row_status, _ps_row_status
from core.exam_daily_dr_export import _phase_supervision_bucket
from core.exam_subunit_scope import canonical_division_code, department_stream_key, group_supervision_duties_by_date
from core.models import (
    Department,
    DepartmentExamProfile,
    Faculty,
    PaperCheckingCompletionRequest,
    PaperCheckingDuty,
    PaperSettingCompletionRequest,
    PaperSettingDuty,
    SupervisionDuty,
)
from core.paper_checking_credits import credit_for_completion_request
from core.paper_duty_scope import (
    checking_phases_department,
    checking_phases_hub_user,
    setting_phases_department,
    setting_phases_hub_user,
)
from core.paper_setting_credits import (
    credit_for_paper_setting_request,
    supervision_credit_for_phase,
)
from core.semester_scope import coordinator_must_select_exam_context, get_active_parent_exam_profile


def _pct(done: int, total: int) -> int:
    if not total:
        return 0
    return int(round(100.0 * done / total))


def _empty_fac_row(fac: Faculty, display_dept=None) -> dict:
    dept = display_dept if display_dept is not None else (fac.department if fac.department_id else None)
    return {
        'faculty': fac,
        'dept_name': dept.name if dept else '—',
        'dept_id': dept.pk if dept else None,
        'sup_total': 0,
        'sup_open': 0,
        'sup_done': 0,
        'sup_proxy': 0,
        'sup_credit': Decimal('0'),
        'bucket_j': 0,
        'bucket_k': 0,
        'bucket_l': 0,
        'pc_total': 0,
        'pc_done': 0,
        'pc_credit': Decimal('0'),
        'ps_total': 0,
        'ps_done': 0,
        'ps_credit': Decimal('0'),
        'total_credit': Decimal('0'),
        'sup_pct': 0,
    }


def _build_hub_analytics(prof) -> dict:
    """Full analytics for a hub (institute-wide phases) or single-department coordinator."""
    is_hub = bool(prof and prof.parent_id is None and getattr(prof, 'is_hub_coordinator', False))
    user = prof.user
    sem_id = prof.institute_semester_id

    if is_hub:
        sup_qs = SupervisionDuty.objects.filter(
            phase__hub_coordinator_id=user.pk,
            phase__institute_semester_id=sem_id,
        )
        pc_phases = list(checking_phases_hub_user(user, sem_id))
        ps_phases = list(setting_phases_hub_user(user, sem_id))
        working_depts = list(
            Department.objects.filter(institute_semester_id=sem_id)
            .select_related('institute_semester')
            .order_by('name')
        )
        working_ids = {d.pk for d in working_depts}
        working_by_stream = {}
        for d in working_depts:
            working_by_stream.setdefault(department_stream_key(d.name), d)
        managed_ids = working_ids
        roster = list(
            Faculty.objects.filter(department_id__in=managed_ids)
            .select_related('department')
            .order_by('department__name', 'short_name', 'full_name')
        )

        def display_dept_for(fac):
            if not fac:
                return None
            if fac.department_id in working_ids:
                return fac.department
            if fac.department_id and fac.department:
                return working_by_stream.get(department_stream_key(fac.department.name))
            return None
    else:
        sup_qs = SupervisionDuty.objects.filter(phase__department_id=prof.department_id)
        pc_phases = list(checking_phases_department(prof.department)) if prof.department_id else []
        ps_phases = list(setting_phases_department(prof.department)) if prof.department_id else []
        roster = list(
            Faculty.objects.filter(department_id=prof.department_id)
            .select_related('department')
            .order_by('short_name', 'full_name')
        ) if prof.department_id else []
        working_depts = []

        def display_dept_for(fac):
            return fac.department if fac and fac.department_id else None

    duties = list(
        sup_qs.select_related('faculty', 'faculty__department', 'original_faculty', 'phase').order_by(
            'supervision_date', 'time_slot', 'faculty__short_name', 'pk'
        )
    )
    pc_phase_ids = [p.pk for p in pc_phases]
    ps_phase_ids = [p.pk for p in ps_phases]
    pc_duties = list(
        PaperCheckingDuty.objects.filter(phase_id__in=pc_phase_ids)
        .select_related('faculty', 'faculty__department', 'phase')
        .prefetch_related(
            Prefetch(
                'completion_requests',
                queryset=PaperCheckingCompletionRequest.objects.select_related('faculty', 'duty__phase'),
            )
        )
        .order_by('exam_date', 'subject_name')
    ) if pc_phase_ids else []
    ps_duties = list(
        PaperSettingDuty.objects.filter(phase_id__in=ps_phase_ids)
        .select_related('faculty', 'faculty__department', 'phase')
        .prefetch_related(
            Prefetch(
                'completion_requests',
                queryset=PaperSettingCompletionRequest.objects.select_related('faculty', 'duty__phase'),
            )
        )
        .order_by('duty_date', 'subject_name')
    ) if ps_phase_ids else []

    fac_map: dict[int, dict] = {}
    for fac in roster:
        fac_map[fac.pk] = _empty_fac_row(fac, display_dept_for(fac))

    def row_for(fac):
        if not fac:
            return None
        if fac.pk in fac_map:
            return fac_map[fac.pk]
        disp = display_dept_for(fac)
        if is_hub and disp is None:
            return None
        fac_map[fac.pk] = _empty_fac_row(fac, disp)
        return fac_map[fac.pk]

    phase_sup: dict[int, dict] = {}
    for ph in (d.phase for d in duties if d.phase_id):
        if ph.pk not in phase_sup:
            phase_sup[ph.pk] = {
                'phase': ph,
                'kind': 'Supervision',
                'total': 0,
                'open': 0,
                'done': 0,
                'proxy': 0,
                'credit': Decimal('0'),
                'faculty_ids': set(),
            }

    div_map: dict[str, dict] = {}
    unlinked_sup = 0

    for d in duties:
        r = row_for(d.faculty)
        done = d.completion_status == SupervisionDuty.COMPLETED
        if r:
            r['sup_total'] += 1
            if done:
                r['sup_done'] += 1
                r['sup_credit'] += supervision_credit_for_phase(
                    d.faculty.department_id if d.faculty_id else None,
                    d.phase.name if d.phase_id else '',
                )
                b = _phase_supervision_bucket(d.phase.name if d.phase else '')
                if b == 'J':
                    r['bucket_j'] += 1
                elif b == 'K':
                    r['bucket_k'] += 1
                else:
                    r['bucket_l'] += 1
            else:
                r['sup_open'] += 1
            if d.is_proxy:
                r['sup_proxy'] += 1
        else:
            unlinked_sup += 1

        if d.phase_id and d.phase_id in phase_sup:
            p = phase_sup[d.phase_id]
            p['total'] += 1
            if done:
                p['done'] += 1
                if d.faculty_id:
                    p['credit'] += supervision_credit_for_phase(
                        d.faculty.department_id, d.phase.name if d.phase else ''
                    )
            else:
                p['open'] += 1
            if d.is_proxy:
                p['proxy'] += 1
            if d.faculty_id:
                p['faculty_ids'].add(d.faculty_id)

        raw = (d.division_code or '').strip()
        key = canonical_division_code(raw) or (raw.upper() or '—')
        if key not in div_map:
            div_map[key] = {
                'code': key,
                'total': 0,
                'open': 0,
                'done': 0,
                'proxy': 0,
                'faculty_ids': set(),
            }
        dv = div_map[key]
        dv['total'] += 1
        if done:
            dv['done'] += 1
        else:
            dv['open'] += 1
        if d.is_proxy:
            dv['proxy'] += 1
        if d.faculty_id:
            dv['faculty_ids'].add(d.faculty_id)

    phase_pc: dict[int, dict] = {}
    for ph in pc_phases:
        phase_pc[ph.pk] = {
            'phase': ph,
            'kind': 'Paper checking',
            'total': 0,
            'open': 0,
            'done': 0,
            'proxy': 0,
            'credit': Decimal('0'),
            'faculty_ids': set(),
        }
    for d in pc_duties:
        r = row_for(d.faculty)
        if r:
            r['pc_total'] += 1
        d.row_status = _pc_row_status(d)
        st = d.row_status
        if d.phase_id in phase_pc:
            p = phase_pc[d.phase_id]
            p['total'] += 1
            if st == 'done':
                p['done'] += 1
            else:
                p['open'] += 1
            if d.faculty_id:
                p['faculty_ids'].add(d.faculty_id)
        for req in d.completion_requests.all():
            if req.status != PaperCheckingCompletionRequest.APPROVED:
                continue
            rr = row_for(req.faculty)
            cr = credit_for_completion_request(req)
            if rr:
                rr['pc_done'] += 1
                rr['pc_credit'] += cr
            if d.phase_id in phase_pc:
                phase_pc[d.phase_id]['credit'] += cr

    phase_ps: dict[int, dict] = {}
    for ph in ps_phases:
        phase_ps[ph.pk] = {
            'phase': ph,
            'kind': 'Paper showing',
            'total': 0,
            'open': 0,
            'done': 0,
            'proxy': 0,
            'credit': Decimal('0'),
            'faculty_ids': set(),
        }
    for d in ps_duties:
        r = row_for(d.faculty)
        if r:
            r['ps_total'] += 1
        d.row_status = _ps_row_status(d)
        st = d.row_status
        if d.phase_id in phase_ps:
            p = phase_ps[d.phase_id]
            p['total'] += 1
            if st == 'done':
                p['done'] += 1
            else:
                p['open'] += 1
            if d.faculty_id:
                p['faculty_ids'].add(d.faculty_id)
        for req in d.completion_requests.all():
            if req.status != PaperSettingCompletionRequest.APPROVED:
                continue
            rr = row_for(req.faculty)
            cr = credit_for_paper_setting_request(req)
            if rr:
                rr['ps_done'] += 1
                rr['ps_credit'] += cr
            if d.phase_id in phase_ps:
                phase_ps[d.phase_id]['credit'] += cr

    faculty_rows = []
    for r in fac_map.values():
        r['total_credit'] = r['sup_credit'] + r['pc_credit'] + r['ps_credit']
        r['sup_pct'] = _pct(r['sup_done'], r['sup_total'])
        faculty_rows.append(r)
    faculty_rows.sort(
        key=lambda x: (
            x['dept_name'] or '',
            (x['faculty'].short_name or '').upper(),
            x['faculty'].full_name or '',
        )
    )

    dept_acc: dict[int | None, dict] = {}
    for r in faculty_rows:
        did = r['dept_id']
        if did not in dept_acc:
            dept_acc[did] = {
                'dept_id': did,
                'name': r['dept_name'],
                'faculty_n': 0,
                'sup_total': 0,
                'sup_open': 0,
                'sup_done': 0,
                'pc_done': 0,
                'ps_done': 0,
                'credit': Decimal('0'),
            }
        a = dept_acc[did]
        a['faculty_n'] += 1
        a['sup_total'] += r['sup_total']
        a['sup_open'] += r['sup_open']
        a['sup_done'] += r['sup_done']
        a['pc_done'] += r['pc_done']
        a['ps_done'] += r['ps_done']
        a['credit'] += r['total_credit']
    department_rows = []
    for a in dept_acc.values():
        a['sup_pct'] = _pct(a['sup_done'], a['sup_total'])
        department_rows.append(a)
    if is_hub:
        have = {a['dept_id'] for a in department_rows}
        for d in working_depts:
            if d.pk not in have:
                department_rows.append(
                    {
                        'dept_id': d.pk,
                        'name': d.name,
                        'faculty_n': 0,
                        'sup_total': 0,
                        'sup_open': 0,
                        'sup_done': 0,
                        'pc_done': 0,
                        'ps_done': 0,
                        'credit': Decimal('0'),
                        'sup_pct': 0,
                    }
                )
    department_rows.sort(key=lambda x: x['name'] or '')

    phase_rows = []
    for src in (phase_sup, phase_pc, phase_ps):
        for p in src.values():
            p['faculty_n'] = len(p.pop('faculty_ids'))
            p['pct'] = _pct(p['done'], p['total'])
            phase_rows.append(p)
    phase_rows.sort(key=lambda x: (x['kind'], x['phase'].name if x['phase'] else ''))

    division_rows = []
    for dv in div_map.values():
        dv['faculty_n'] = len(dv.pop('faculty_ids'))
        dv['pct'] = _pct(dv['done'], dv['total'])
        division_rows.append(dv)
    division_rows.sort(key=lambda x: x['code'])

    date_groups = group_supervision_duties_by_date(duties)
    stats = {
        'sup_total': len(duties),
        'sup_open': sum(1 for d in duties if d.completion_status != SupervisionDuty.COMPLETED),
        'sup_done': sum(1 for d in duties if d.completion_status == SupervisionDuty.COMPLETED),
        'sup_proxy': sum(1 for d in duties if d.is_proxy),
        'sup_pct': _pct(
            sum(1 for d in duties if d.completion_status == SupervisionDuty.COMPLETED),
            len(duties),
        ),
        'sup_dates': len(date_groups),
        'pc_total': len(pc_duties),
        'pc_done': sum(1 for d in pc_duties if getattr(d, 'row_status', '') == 'done'),
        'ps_total': len(ps_duties),
        'ps_done': sum(1 for d in ps_duties if getattr(d, 'row_status', '') == 'done'),
        'faculty_n': len(faculty_rows),
        'faculty_with_duty': sum(1 for r in faculty_rows if r['sup_total'] or r['pc_total'] or r['ps_total']),
        'dept_n': len(department_rows),
        'div_n': len(division_rows),
        'credit_total': sum((r['total_credit'] for r in faculty_rows), Decimal('0')),
        'unlinked_sup': unlinked_sup,
    }
    return {
        'is_hub_analytics': is_hub,
        'hub_stats': stats,
        'faculty_rows': faculty_rows,
        'department_rows': department_rows,
        'phase_rows': phase_rows,
        'division_rows': division_rows,
        'date_groups': date_groups,
        'duties': duties,
    }


def _parent_or_redirect(request):
    from core.exam_coordination_views import (
        _dept_parent_only,
        _is_hub_coordinator,
        _parent_must_have_department,
        _parent_profile,
    )

    if not _dept_parent_only(request):
        messages.error(request, 'Access denied.')
        return None, redirect('accounts:role_redirect')
    if coordinator_must_select_exam_context(request):
        return None, redirect('core:dept_exam_select_context')
    prof = _parent_profile(request) or get_active_parent_exam_profile(request)
    if not prof:
        messages.error(request, 'Your account has no department exam profile. Contact exam section.')
        return None, redirect('accounts:role_redirect')
    rds = _parent_must_have_department(request, prof)
    if rds:
        return None, rds
    return prof, None


def _analytics_ctx(request, prof, data: dict) -> dict:
    sem = prof.institute_semester
    return {
        'profile': prof,
        'coord_parent_profiles': list(
            DepartmentExamProfile.objects.filter(user=request.user, parent__isnull=True)
            .select_related('institute_semester', 'department')
            .order_by('-institute_semester__sort_order', 'institute_semester_id', 'pk')
        ),
        'page_title': 'Hub analytics' if data.get('is_hub_analytics') else 'Coordinator analytics',
        'page_blurb': (
            f'Faculty-wise, department-wise, phase-wise, and division-wise totals for '
            f'{(sem.label if sem else "this period")}. Credits follow the same rules as DR / credit settings.'
        ),
        **data,
    }


@login_required
def dept_exam_hub_analytics(request):
    prof, redir = _parent_or_redirect(request)
    if redir:
        return redir
    data = _build_hub_analytics(prof)
    return render(
        request,
        'core/exam_dept/hub_analytics.html',
        _analytics_ctx(request, prof, data),
    )


def _style_header(ws, ncols: int):
    head_fill = PatternFill('solid', fgColor='1E293B')
    head_font = Font(bold=True, color='FFFFFF')
    for col in range(1, ncols + 1):
        cell = ws.cell(1, col)
        cell.fill = head_fill
        cell.font = head_font
        cell.alignment = Alignment(horizontal='center')
        ws.column_dimensions[get_column_letter(col)].width = 16


@login_required
def dept_exam_hub_analytics_excel(request):
    prof, redir = _parent_or_redirect(request)
    if redir:
        return redir
    data = _build_hub_analytics(prof)
    stats = data['hub_stats']
    wb = Workbook()

    ws = wb.active
    ws.title = 'Summary'
    ws.append(['Metric', 'Value'])
    for label, val in (
        ('Supervision slots', stats['sup_total']),
        ('Supervision open', stats['sup_open']),
        ('Supervision done', stats['sup_done']),
        ('Supervision proxy', stats['sup_proxy']),
        ('Supervision dates', stats['sup_dates']),
        ('Paper-check duties', stats['pc_total']),
        ('Paper-check approved', stats['pc_done']),
        ('Paper-showing duties', stats['ps_total']),
        ('Paper-showing approved', stats['ps_done']),
        ('Faculty in roster', stats['faculty_n']),
        ('Faculty with a duty', stats['faculty_with_duty']),
        ('Departments', stats['dept_n']),
        ('Divisions', stats['div_n']),
        ('Total credits', float(stats['credit_total'])),
        ('Unlinked supervision rows', stats['unlinked_sup']),
    ):
        ws.append([label, val])
    _style_header(ws, 2)

    ws_f = wb.create_sheet('Faculty')
    fh = [
        'Short',
        'Full name',
        'Department',
        'Sup slots',
        'Sup open',
        'Sup done',
        'Sup %',
        'Proxy',
        'T1–T3',
        'SEE/T4',
        'REM',
        'Sup credits',
        'PC duties',
        'PC approved',
        'PC credits',
        'PS duties',
        'PS approved',
        'PS credits',
        'Total credits',
    ]
    ws_f.append(fh)
    for r in data['faculty_rows']:
        f = r['faculty']
        ws_f.append(
            [
                f.short_name,
                f.full_name,
                r['dept_name'],
                r['sup_total'],
                r['sup_open'],
                r['sup_done'],
                r['sup_pct'],
                r['sup_proxy'],
                r['bucket_j'],
                r['bucket_k'],
                r['bucket_l'],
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
    _style_header(ws_f, len(fh))

    ws_d = wb.create_sheet('Department')
    dh = ['Department', 'Faculty', 'Sup slots', 'Sup open', 'Sup done', 'Sup %', 'PC approved', 'PS approved', 'Credits']
    ws_d.append(dh)
    for a in data['department_rows']:
        ws_d.append(
            [
                a['name'],
                a['faculty_n'],
                a['sup_total'],
                a['sup_open'],
                a['sup_done'],
                a['sup_pct'],
                a['pc_done'],
                a['ps_done'],
                float(a['credit']),
            ]
        )
    _style_header(ws_d, len(dh))

    ws_p = wb.create_sheet('Phase')
    ph = ['Kind', 'Phase', 'Rows', 'Open', 'Done', '%', 'Faculty', 'Credits']
    ws_p.append(ph)
    for p in data['phase_rows']:
        ws_p.append(
            [
                p['kind'],
                p['phase'].name if p['phase'] else '',
                p['total'],
                p['open'],
                p['done'],
                p['pct'],
                p['faculty_n'],
                float(p['credit']),
            ]
        )
    _style_header(ws_p, len(ph))

    ws_v = wb.create_sheet('Division')
    vh = ['Division', 'Slots', 'Open', 'Done', '%', 'Proxy', 'Faculty']
    ws_v.append(vh)
    for dv in data['division_rows']:
        ws_v.append([dv['code'], dv['total'], dv['open'], dv['done'], dv['pct'], dv['proxy'], dv['faculty_n']])
    _style_header(ws_v, len(vh))

    ws_s = wb.create_sheet('Supervision duties')
    sh = ['Date', 'Time', 'Phase', 'Division', 'Faculty', 'Short name', 'Department', 'Subject', 'Status', 'Proxy', 'Block', 'Room']
    ws_s.append(sh)
    for d in data['duties']:
        ws_s.append(
            [
                d.supervision_date.isoformat() if d.supervision_date else '',
                d.time_slot or '',
                d.phase.name if d.phase_id else '',
                d.division_code or '',
                d.faculty.full_name if d.faculty_id else (d.faculty_name_raw or ''),
                d.faculty.short_name if d.faculty_id else (d.faculty_short_raw or ''),
                d.faculty.department.name if d.faculty_id and d.faculty.department_id else '',
                d.subject_name or '',
                'Done' if d.completion_status == SupervisionDuty.COMPLETED else 'Open',
                'Y' if d.is_proxy else '',
                d.block_no or '',
                d.room_no or '',
            ]
        )
    _style_header(ws_s, len(sh))

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    uname = (request.user.username or 'hub').replace(' ', '_')
    fname = f'hub_analytics_{uname}.xlsx'
    resp = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{fname}"'
    return resp
