def _is_super_admin(request):
    """True if admin with no department (can create depts and departmental admins)."""
    if not request.user.is_authenticated:
        return False
    if request.user.is_superuser or request.user.is_staff:
        return True
    try:
        rp = request.user.role_profile
        return rp.role == 'admin' and not rp.department_id
    except Exception:
        return False


def _safe_admin_department(request):
    """Avoid 500 when DB schema lags migrations (sidebar still renders)."""
    from django.db.utils import OperationalError

    from core.views import get_admin_department

    try:
        return get_admin_department(request)
    except OperationalError:
        return None


def _make_link(request, label, url_name, icon, active_name, *, active_name_extra=None, indent=False):
    """Build a link dict with resolved URL so sidebar hrefs always work."""
    from django.urls import reverse
    try:
        path = reverse(url_name)
        url = request.build_absolute_uri(path)
    except Exception:
        url = '#'
    item = {'label': label, 'url': url, 'icon': icon, 'active_name': active_name}
    if active_name_extra:
        item['active_name_extra'] = list(active_name_extra)
    if indent:
        item['indent'] = True
    return item


def _make_sidebar_heading(label):
    return {'label': label, 'url': '#', 'icon': '', 'active_name': '', 'is_heading': True}


def _make_external_link(label, url, icon, *, active_name=''):
    """Sidebar link that opens an external URL in a new tab."""
    return {
        'label': label,
        'url': url,
        'icon': icon,
        'active_name': active_name,
        'target': '_blank',
        'rel': 'noopener noreferrer',
    }


def sidebar_links(request):
    # Context processors can be invoked more than once in a request (error pages,
    # nested renders). Memoize so faculty/admin nav does not re-hit the DB.
    cached = getattr(request, '_sidebar_links_ctx', None)
    if cached is not None:
        return cached
    ctx = _build_sidebar_links(request)
    request._sidebar_links_ctx = ctx
    return ctx


def _build_sidebar_links(request):
    links = []
    empty = {
        'sidebar_links': links,
        'is_super_admin': False,
        'faculty_portal_flags': None,
        'faculty_working_department': None,
        'faculty_department_choices': [],
    }
    if not request.user.is_authenticated:
        return {
            'sidebar_links': [],
            'is_super_admin': False,
            'faculty_portal_flags': None,
            'is_exam_admin': False,
            'is_exam_coordination': False,
            'faculty_working_department': None,
            'faculty_department_choices': [],
        }
    is_super_admin = False
    try:
        from accounts.models import UserRole
        role = request.user.role_profile.role
    except Exception:
        role = 'admin' if (request.user.is_superuser or request.user.is_staff) else None
    if role in ('admin', 'hod') or request.user.is_superuser or request.user.is_staff:
        is_super_admin = _is_super_admin(request)
        links = [
            _make_link(request, 'Dashboard', 'core:admin_dashboard', 'fa-tachometer-alt', 'admin_dashboard'),
            _make_link(request, 'Analytics', 'core:admin_analytics_dashboard', 'fa-chart-line', 'admin_analytics_dashboard'),
            _make_link(
                request,
                'Academic Management',
                'core:admin_academic_management_hub',
                'fa-graduation-cap',
                'admin_academic_management_hub',
                active_name_extra=(
                    'department_list',
                    'department_add',
                    'department_edit',
                    'department_delete',
                    'batch_list',
                    'batch_add',
                    'batch_edit',
                    'batch_delete',
                    'subject_list',
                    'subject_add',
                    'subject_edit',
                    'subject_delete',
                    'subject_merge',
                    'faculty_list',
                    'faculty_add',
                    'faculty_edit',
                    'faculty_delete',
                    'faculty_upload_excel',
                    'faculty_upload_excel_template',
                    'faculty_profile_browse',
                    'faculty_profile_browse_detail',
                    'faculty_profile_detail',
                    'admin_faculty_profile_excel',
                    'generate_credentials_choice',
                    'faculty_generate_credentials',
                    'student_generate_credentials',
                    'admin_student_credentials',
                    'credentials_result',
                    'faculty_credentials_result',
                    'download_credentials_file',
                    'download_credentials_excel',
                    'send_credentials_emails',
                    'send_faculty_existing_emails',
                    'download_faculty_credentials_excel',
                    'download_student_credentials_excel',
                    'student_list',
                    'student_add',
                    'student_edit',
                    'student_delete',
                    'student_bulk_delete',
                    'student_upload',
                    'schedule_list',
                    'schedule_add',
                    'schedule_edit',
                    'schedule_delete',
                    'schedule_clear_all',
                    'upload_timetable',
                    'term_phases',
                ),
            ),
            _make_link(
                request,
                'Student credentials',
                'core:admin_student_credentials',
                'fa-key',
                'admin_student_credentials',
                active_name_extra=(
                    'student_generate_credentials',
                    'admin_student_credentials_change',
                    'admin_student_credentials_generate_one',
                ),
            ),
            _make_link(request, 'Lock Attendance Time', 'core:attendance_lock_setting', 'fa-lock', 'attendance_lock_setting'),
            _make_link(
                request,
                'Lecture Setting',
                'core:admin_lecture_setting_hub',
                'fa-sliders-h',
                'admin_lecture_setting_hub',
                active_name_extra=(
                    'lecture_cancellation',
                    'lecture_cancellation_delete',
                    'extra_lecture',
                    'extra_lecture_delete',
                    'lecture_adjustment',
                ),
            ),
            _make_link(request, 'Manual Attendance', 'core:admin_manual_attendance', 'fa-edit', 'admin_manual_attendance'),
            _make_link(request, 'Daily Absent', 'core:daily_absent', 'fa-file-excel', 'daily_absent'),
            _make_link(
                request,
                'Attendance Reports',
                'core:admin_attendance_reports_hub',
                'fa-file-lines',
                'admin_attendance_reports_hub',
                active_name_extra=(
                    'attendance_sheet_manager',
                    'attendance_sheet_excel',
                    'attendance_sheet_subjectwise_manager',
                    'attendance_sheet_subjectwise_excel',
                    'compile_attendance',
                    'compile_attendance_excel',
                    'overall_attendance',
                    'overall_attendance_excel',
                    'week_wise_attendance',
                    'week_wise_attendance_excel',
                    'particular_days_attendance',
                    'particular_days_attendance_excel',
                    'risk_attendance_data',
                    'risk_attendance_other_reasons_excel',
                    'admin_batchwise_attendance_manager',
                    'admin_batchwise_attendance_excel',
                ),
            ),
            _make_link(request, 'Notifications', 'core:admin_notifications', 'fa-bell', 'admin_notifications'),
            _make_link(
                request,
                'Risk students (Excel)',
                'core:admin_risk_students_export',
                'fa-file-excel',
                'admin_risk_students_export',
                active_name_extra=('admin_risk_students_excel',),
            ),
            _make_link(
                request,
                'Risk student info (logs)',
                'core:admin_risk_student_info',
                'fa-phone',
                'admin_risk_student_info',
                active_name_extra=(
                    'admin_risk_student_info_save',
                    'admin_risk_student_info_excel',
                ),
            ),
            _make_link(
                request,
                'Daily risky student',
                'core:admin_daily_risk_student_info',
                'fa-calendar-day',
                'admin_daily_risk_student_info',
                active_name_extra=(),
            ),
            _make_link(
                request,
                'Risk info (individual + overall)',
                'core:admin_risk_student_info_dual',
                'fa-layer-group',
                'admin_risk_student_info_dual',
                active_name_extra=(
                    'admin_risk_student_info_dual_data',
                    'admin_risk_student_info_dual_excel',
                    'admin_risk_student_info_save',
                    'admin_risk_student_info_save_to_sif',
                ),
            ),
            _make_link(
                request,
                'Performance Students',
                'core:admin_performance_students',
                'fa-chart-pie',
                'admin_performance_students',
                active_name_extra=(
                    'admin_student_analytics',
                    'admin_mark_analytics',
                    'admin_detailed_mark_analytics',
                    'admin_marks_report',
                    'admin_marks_compile_per_department_excel',
                    'admin_marks_compile_subject_wise_excel',
                    'admin_marks_compile_phase_wise_excel',
                    'admin_marks_compile_all_departments_excel',
                    'admin_marks_compile_subject_all_departments_excel',
                    'exam_phases_list',
                    'exam_phase_detail',
                    'exam_phase_upload_marks',
                ),
            ),
        ]
        from core.semester_scope import is_semester_super_admin

        show_sif_nav = role == 'hod' or is_super_admin or is_semester_super_admin(request)
        departmental_admin_semester = None
        departmental_admin_semester_name = ''
        try:
            rp = request.user.role_profile
            if rp.role == 'admin' and rp.department_id:
                from core.models import Department

                dept = Department.objects.select_related('institute_semester').filter(pk=rp.department_id).first()
                if dept:
                    departmental_admin_semester = dept.institute_semester
                    departmental_admin_semester_name = (getattr(rp, 'semester_name', None) or '').strip()
                    if not departmental_admin_semester_name:
                        departmental_admin_semester_name = (dept.dr_export_semester_label or '').strip()
        except Exception:
            pass
        if show_sif_nav:
            links.insert(
                3,
                _make_link(
                    request,
                    'SIF',
                    'core:admin_sif_hub',
                    'fa-id-card',
                    'admin_sif_hub',
                    active_name_extra=(
                        'admin_sif_bulk_import',
                        'admin_sif_import_personal',
                        'admin_sif_import_mooc',
                        'admin_sif_import_project_titles',
                        'admin_sif_import_misc_semester',
                        'admin_sif_import_less_attendance',
                        'admin_sif_import_poor_result',
                        'admin_sif_students',
                        'admin_sif_student_detail',
                        'admin_sif_student_pdf',
                        'admin_sif_student_view',
                        'admin_sif_lock_settings',
                        'admin_sif_data_management_password',
                    ),
                ),
            )
            links.insert(
                4,
                _make_link(
                    request,
                    'SIF Data Mgmt Password',
                    'core:admin_sif_data_management_password',
                    'fa-key',
                    'admin_sif_data_management_password',
                ),
            )
        if is_super_admin:
            links.append(
                _make_link(
                    request,
                    'Suggestions & Reviews',
                    'core:admin_faculty_feedback_inbox',
                    'fa-comments',
                    'admin_faculty_feedback_inbox',
                )
            )
            links.insert(
                2,
                _make_link(
                    request,
                    'User Management',
                    'core:admin_user_management_hub',
                    'fa-users-cog',
                    'admin_user_management_hub',
                    active_name_extra=(
                        'departmental_admin_list',
                        'departmental_admin_create',
                        'departmental_admin_edit',
                        'departmental_admin_delete',
                        'departmental_hod_list',
                        'departmental_hod_create',
                        'semester_super_admin_list',
                        'semester_super_admin_create',
                        'admin_exam_management',
                        'admin_admission_years',
                        'super_admin_admission_user_create',
                        'exam_section_dashboard',
                        'exam_section_working_semesters',
                        'exam_section_create_coordinator',
                        'exam_section_create_operator',
                        'exam_section_delete_coordinator',
                        'exam_section_delete_operator',
                        'exam_section_edit_coordinator',
                        'exam_section_edit_operator',
                        'dept_exam_dr_report_excel',
                        'exam_section_daily_dr_excel',
                        'exam_section_credit_analytics',
                        'exam_section_credit_analytics_excel',
                        'exam_section_supervision_credit_analytics',
                        'exam_section_supervision_credit_analytics_excel',
                        'dr_facilities_dashboard',
                        'dr_facilities_export_department',
                        'dr_facilities_export_faculty',
                        'paper_checking_dashboard',
                        'paper_checking_phase_detail',
                        'paper_checking_phase_upload',
                        'paper_checking_phase_clear',
                        'paper_checking_child_approve_completion',
                        'paper_checking_child_dismiss_completion',
                        'paper_checking_child_save_adjustment',
                        'paper_checking_phase_subject_credits_save',
                        'paper_setting_dashboard',
                        'paper_setting_phase_detail',
                        'paper_setting_phase_upload',
                        'paper_setting_phase_clear',
                        'paper_setting_completion_approve',
                        'paper_setting_completion_dismiss',
                        'exam_credit_settings',
                        'section_credit_report',
                        'section_credit_report_excel',
                        'overall_faculty_report',
                        'overall_faculty_report_excel',
                        'paper_checking_phase_rename',
                        'paper_checking_phase_delete',
                        'paper_setting_phase_rename',
                        'paper_setting_phase_delete',
                    ),
                ),
            )
            try:
                sa_lock_idx = next(i for i, l in enumerate(links) if l.get('active_name') == 'attendance_lock_setting')
            except StopIteration:
                sa_lock_idx = 12
            links.insert(
                sa_lock_idx + 1,
                _make_link(request, 'Lock Admin Access', 'core:hod_lock_admin_weeks', 'fa-user-lock', 'hod_lock_admin_weeks'),
            )
        elif role == 'hod':
            lock_idx = next((i for i, l in enumerate(links) if l.get('active_name') == 'attendance_lock_setting'), 12)
            links.insert(lock_idx + 1, _make_link(request, 'Lock Admin Access', 'core:hod_lock_admin_weeks', 'fa-user-lock', 'hod_lock_admin_weeks'))
            links.insert(
                lock_idx + 2,
                _make_link(
                    request,
                    'Doubt/Extra/Project solving Requests',
                    'core:hod_solving_requests_hub',
                    'fa-comments',
                    'hod_solving_requests_hub',
                    active_name_extra=('hod_project_request_review', 'hod_project_request_delete'),
                ),
            )
            try:
                solve_idx = next(i for i, l in enumerate(links) if l.get('active_name') == 'hod_solving_requests_hub')
            except StopIteration:
                solve_idx = lock_idx + 2
            links[solve_idx]['active_name_extra'] = tuple(
                list(links[solve_idx].get('active_name_extra') or ())
                + [
                    'hod_doubt_requests',
                    'hod_doubt_request_review',
                    'hod_doubt_request_delete',
                    'hod_project_requests',
                    'hod_project_request_review',
                    'hod_project_request_delete',
                    'hod_extra_lecture_requests',
                    'hod_extra_lecture_request_review',
                ]
            )
        from core.nt_dr_views import can_access_nt_dr_admin

        if can_access_nt_dr_admin(request):
            links.append(
                _make_link(
                    request,
                    'Non-teaching DR',
                    'core:hod_nt_dr_hub',
                    'fa-clipboard-list',
                    'hod_nt_dr_hub',
                    active_name_extra=(
                        'hod_nt_dr_management',
                        'hod_nt_dr_details',
                        'hod_nt_dr_hod_section',
                        'hod_nt_dr_edit_faculty',
                        'hod_nt_dr_delete_entry',
                        'hod_nt_dr_reports',
                        'hod_nt_dr_compile',
                        'hod_nt_dr_excel',
                        'hod_nt_dr_multi_week_excel',
                        'hod_nt_dr_analytics',
                    ),
                )
            )
        from core.exam_credit_dr_views import can_access_exam_credit_dr_admin

        if can_access_exam_credit_dr_admin(request):
            links.append(
                _make_link(
                    request,
                    'Exam Credit DR',
                    'core:hod_exam_credit_dr_hub',
                    'fa-graduation-cap',
                    'hod_exam_credit_dr_hub',
                    active_name_extra=(
                        'hod_exam_credit_dr_management',
                        'hod_exam_credit_dr_details',
                        'hod_exam_credit_dr_hod_section',
                        'hod_exam_credit_dr_edit_faculty',
                        'hod_exam_credit_dr_delete_entry',
                        'hod_exam_credit_dr_reports',
                        'hod_exam_credit_dr_compile',
                        'hod_exam_credit_dr_excel',
                        'hod_exam_credit_dr_multi_week_excel',
                    ),
                )
            )
        from core.leave_apply_views import can_access_hod_leave

        if can_access_hod_leave(request):
            links.append(
                _make_link(
                    request,
                    'Leave Apply',
                    'core:hod_leave_apply',
                    'fa-calendar-minus',
                    'hod_leave_apply',
                    active_name_extra=('hod_leave_apply_balance', 'faculty_leave_apply_pdf'),
                )
            )
        try:
            ci = next(i for i, l in enumerate(links) if l.get('active_name') == 'compile_attendance')
        except StopIteration:
            ci = 0
        insert_after_compile = 1
        from core.semester_scope import can_access_dr_weekly_load_report

        show_daily_report_nav = role == 'hod' or is_super_admin
        show_weekly_load_nav = can_access_dr_weekly_load_report(request)
        show_risky_dr_nav = show_weekly_load_nav
        show_dr_nav = role == 'hod' or is_super_admin or is_semester_super_admin(request)
        if show_dr_nav and (show_daily_report_nav or show_weekly_load_nav or show_risky_dr_nav):
            links.insert(
                ci + insert_after_compile,
                _make_link(
                    request,
                    'DR Report',
                    'core:admin_dr_report_hub',
                    'fa-file-lines',
                    'admin_dr_report_hub',
                    active_name_extra=(
                        'daily_report_export',
                        'daily_report_excel',
                        'admin_faculty_teaching_ds_load',
                        'admin_faculty_teaching_ds_load_excel',
                        'admin_faculty_teaching_ds_load_excel_detail',
                        'admin_risky_dr_report',
                    ),
                ),
            )
            insert_after_compile += 1
        from core.semester_scope import is_semester_super_admin
        if role == 'hod' or is_super_admin or is_semester_super_admin(request):
            try:
                pi = next(i for i, l in enumerate(links) if l.get('active_name') == 'admin_performance_students')
            except StopIteration:
                pi = len(links) - 1
            links.insert(
                pi + 1,
                _make_link(
                    request,
                    'Export student data',
                    'core:admin_export_student_data',
                    'fa-file-export',
                    'admin_export_student_data',
                    active_name_extra=('admin_export_student_data_csv', 'admin_export_student_data_excel'),
                ),
            )
            links.insert(
                pi + 2,
                _make_link(request, 'Management', 'core:admin_faculty_portal_management', 'fa-sliders-h', 'admin_faculty_portal_management'),
            )
        try:
            perf_i = next(i for i, l in enumerate(links) if l.get('active_name') == 'admin_performance_students')
        except StopIteration:
            perf_i = max(0, len(links) - 1)
        insert_at = perf_i + 1
        if is_super_admin:
            links.insert(
                insert_at,
                _make_link(
                    request,
                    'Institute risk criteria',
                    'core:admin_institute_risk_criteria',
                    'fa-percentage',
                    'admin_institute_risk_criteria',
                ),
            )
            insert_at += 1
        dept_for_risk = _safe_admin_department(request)
        if dept_for_risk:
            links.insert(
                insert_at,
                _make_link(
                    request,
                    'Department risk criteria',
                    'core:admin_department_risk_criteria',
                    'fa-sliders-h',
                    'admin_department_risk_criteria',
                ),
            )

        _risk_admin_nav = frozenset(
            {
                'admin_risk_students_export',
                'admin_risk_student_info',
            }
        )
        _risk_admin_daily_nav = frozenset(
            {
                'admin_daily_risk_student_info',
            }
        )
        _risk_admin_dual_nav = frozenset(
            {
                'admin_risk_student_info_dual',
            }
        )
        from core.views import get_admin_department_for_sidebar_nav

        _admin_dept_nav = get_admin_department_for_sidebar_nav(request)
        if _admin_dept_nav and not getattr(_admin_dept_nav, 'faculty_show_risk_student_info', True):

            def _keep_admin_nav_item(lk):
                return lk.get('active_name') not in _risk_admin_nav

            links = [lk for lk in links if _keep_admin_nav_item(lk)]
        if _admin_dept_nav and not getattr(_admin_dept_nav, 'faculty_show_daily_risky_student', True):

            def _keep_admin_daily_nav_item(lk):
                return lk.get('active_name') not in _risk_admin_daily_nav

            links = [lk for lk in links if _keep_admin_daily_nav_item(lk)]
        if _admin_dept_nav and not getattr(_admin_dept_nav, 'faculty_show_risk_student_info_dual', False):

            def _keep_admin_dual_nav_item(lk):
                return lk.get('active_name') not in _risk_admin_dual_nav

            links = [lk for lk in links if _keep_admin_dual_nav_item(lk)]
        from core.nt_dr_views import can_access_nt_dr_admin

        if can_access_nt_dr_admin(request) and not any(
            lk.get('active_name') == 'hod_nt_dr_hub' for lk in links
        ):
            links.append(
                _make_link(
                    request,
                    'Non-teaching DR',
                    'core:hod_nt_dr_hub',
                    'fa-clipboard-list',
                    'hod_nt_dr_hub',
                    active_name_extra=(
                        'hod_nt_dr_management',
                        'hod_nt_dr_details',
                        'hod_nt_dr_hod_section',
                        'hod_nt_dr_edit_faculty',
                        'hod_nt_dr_delete_entry',
                        'hod_nt_dr_reports',
                        'hod_nt_dr_compile',
                        'hod_nt_dr_excel',
                        'hod_nt_dr_multi_week_excel',
                        'hod_nt_dr_analytics',
                    ),
                )
            )
        from core.exam_credit_dr_views import can_access_exam_credit_dr_admin

        if can_access_exam_credit_dr_admin(request) and not any(
            lk.get('active_name') == 'hod_exam_credit_dr_hub' for lk in links
        ):
            links.append(
                _make_link(
                    request,
                    'Exam Credit DR',
                    'core:hod_exam_credit_dr_hub',
                    'fa-graduation-cap',
                    'hod_exam_credit_dr_hub',
                    active_name_extra=(
                        'hod_exam_credit_dr_management',
                        'hod_exam_credit_dr_details',
                        'hod_exam_credit_dr_hod_section',
                        'hod_exam_credit_dr_edit_faculty',
                        'hod_exam_credit_dr_delete_entry',
                        'hod_exam_credit_dr_reports',
                        'hod_exam_credit_dr_compile',
                        'hod_exam_credit_dr_excel',
                        'hod_exam_credit_dr_multi_week_excel',
                    ),
                )
            )
        from core.leave_apply_views import can_access_hod_leave

        if can_access_hod_leave(request) and not any(
            lk.get('active_name') == 'hod_leave_apply' for lk in links
        ):
            links.append(
                _make_link(
                    request,
                    'Leave Apply',
                    'core:hod_leave_apply',
                    'fa-calendar-minus',
                    'hod_leave_apply',
                    active_name_extra=('hod_leave_apply_balance', 'faculty_leave_apply_pdf'),
                )
            )
        return {
            'sidebar_links': links,
            'is_super_admin': is_super_admin,
            'departmental_admin_semester': departmental_admin_semester,
            'departmental_admin_semester_name': departmental_admin_semester_name,
            'faculty_portal_flags': None,
            'is_exam_admin': False,
            'is_exam_coordination': False,
            'faculty_working_department': None,
            'faculty_department_choices': [],
        }
    section_report_extra = (
        'section_credit_report',
        'section_credit_report_excel',
        'overall_faculty_report',
        'overall_faculty_report_excel',
    )
    if role == 'exam_section':
        from core.models import InstituteSemester
        from core.semester_scope import exam_section_working_semester_ids, is_exam_section_operator

        exam_section_working_semesters_nav: list[dict] = []
        if is_exam_section_operator(request):
            wids = exam_section_working_semester_ids(request)
            if wids:
                exam_section_working_semesters_nav = list(
                    InstituteSemester.objects.filter(pk__in=wids)
                    .order_by('-sort_order', '-pk')
                    .values('pk', 'label')
                )

        dr_extra = (
            'dr_facilities_export_department',
            'dr_facilities_export_faculty',
        )
        _pex = (
            'paper_checking_phase_detail',
            'paper_checking_phase_upload',
            'paper_checking_phase_clear',
            'paper_checking_child_approve_completion',
            'paper_checking_child_dismiss_completion',
            'paper_checking_child_save_adjustment',
            'paper_checking_phase_subject_credits_save',
            'paper_checking_phase_rename',
            'paper_checking_phase_delete',
        )
        _pse = (
            'paper_setting_phase_detail',
            'paper_setting_phase_upload',
            'paper_setting_phase_clear',
            'paper_setting_completion_approve',
            'paper_setting_completion_dismiss',
            'exam_credit_settings',
            'paper_setting_phase_rename',
            'paper_setting_phase_delete',
        )
        links = [
            _make_link(
                request,
                'Working academic semesters',
                'core:exam_section_working_semesters',
                'fa-calendar-week',
                'exam_section_working_semesters',
            ),
            _make_link(
                request,
                'Exam section',
                'core:exam_section_dashboard',
                'fa-building-columns',
                'exam_section_dashboard',
                active_name_extra=(
                    'exam_section_create_coordinator',
                    'exam_section_create_operator',
                    'exam_section_delete_coordinator',
                    'exam_section_delete_operator',
                    'exam_section_edit_coordinator',
                    'exam_section_edit_operator',
                    'dept_exam_dr_report_excel',
                    'exam_section_daily_dr_excel',
                    'exam_section_credit_analytics',
                    'exam_section_credit_analytics_excel',
                    'exam_section_supervision_credit_analytics',
                    'exam_section_supervision_credit_analytics_excel',
                    'dr_facilities_dashboard',
                    'paper_checking_dashboard',
                    'paper_setting_dashboard',
                    'paper_setting_completion_approve',
                    'paper_setting_completion_dismiss',
                    'exam_credit_settings',
                )
                + dr_extra
                + _pex
                + _pse
                + section_report_extra,
            ),
            _make_link(
                request,
                'Paper-check credits',
                'core:exam_section_credit_analytics',
                'fa-chart-line',
                'exam_section_credit_analytics',
                active_name_extra=('exam_section_credit_analytics_excel',),
            ),
            _make_link(
                request,
                'Supervision credits',
                'core:exam_section_supervision_credit_analytics',
                'fa-user-check',
                'exam_section_supervision_credit_analytics',
                active_name_extra=('exam_section_supervision_credit_analytics_excel',),
            ),
            _make_link(
                request,
                'DR facilities',
                'core:dr_facilities_dashboard',
                'fa-table-list',
                'dr_facilities_dashboard',
                active_name_extra=dr_extra,
            ),
            _make_link(
                request,
                'Paper checking',
                'core:paper_checking_dashboard',
                'fa-check-double',
                'paper_checking_dashboard',
                active_name_extra=_pex,
            ),
            _make_link(
                request,
                'Paper setting',
                'core:paper_setting_dashboard',
                'fa-pen-fancy',
                'paper_setting_dashboard',
                active_name_extra=_pse,
            ),
            _make_link(
                request,
                'Paper solution',
                'core:paper_solution_dashboard',
                'fa-lightbulb',
                'paper_solution_dashboard',
                active_name_extra=(
                    'paper_solution_phase_detail',
                    'paper_solution_phase_upload',
                    'paper_solution_phase_clear',
                    'paper_solution_completion_approve',
                    'paper_solution_completion_dismiss',
                    'paper_solution_phase_rename',
                    'paper_solution_phase_delete',
                    'paper_solution_duty_add',
                ),
            ),
            _make_link(
                request,
                'Credit settings',
                'core:exam_credit_settings',
                'fa-sliders',
                'exam_credit_settings',
            ),
            _make_link(
                request,
                'Section credit report',
                'core:section_credit_report',
                'fa-file-invoice-dollar',
                'section_credit_report',
                active_name_extra=('section_credit_report_excel',),
            ),
            _make_link(
                request,
                'Overall faculty report',
                'core:overall_faculty_report',
                'fa-users-cog',
                'overall_faculty_report',
                active_name_extra=('overall_faculty_report_excel',),
            ),
        ]
        return {
            'sidebar_links': links,
            'is_super_admin': False,
            'faculty_portal_flags': None,
            'is_exam_admin': False,
            'is_exam_coordination': True,
            'faculty_working_department': None,
            'faculty_department_choices': [],
            'exam_section_working_semesters_nav': exam_section_working_semesters_nav,
        }
    if role == 'dept_exam_parent':
        dr_extra = ('dr_facilities_export_department', 'dr_facilities_export_faculty')
        _pex = (
            'paper_checking_phase_detail',
            'paper_checking_phase_upload',
            'paper_checking_phase_clear',
            'paper_checking_child_approve_completion',
            'paper_checking_child_dismiss_completion',
            'paper_checking_child_save_adjustment',
            'paper_checking_phase_subject_credits_save',
            'paper_checking_phase_rename',
            'paper_checking_phase_delete',
        )
        _pse = (
            'paper_setting_phase_detail',
            'paper_setting_phase_upload',
            'paper_setting_phase_clear',
            'paper_setting_completion_approve',
            'paper_setting_completion_dismiss',
            'exam_credit_settings',
            'paper_setting_phase_rename',
            'paper_setting_phase_delete',
        )
        links = [
            _make_link(
                request,
                'Supervision',
                'core:dept_exam_dashboard',
                'fa-clipboard-list',
                'dept_exam_dashboard',
                active_name_extra=(
                    'dept_exam_select_context',
                    'dept_exam_link_department',
                    'dept_exam_phase_detail',
                    'dept_exam_phase_upload',
                    'dept_exam_phase_clear_duties',
                    'dept_exam_phase_create_faculty_assign',
                    'dept_exam_phase_add',
                    'dept_exam_phase_rename',
                    'dept_exam_phase_delete',
                    'dept_exam_credit_analytics',
                    'dept_exam_credit_analytics_excel',
                    'dept_exam_supervision_credit_analytics',
                    'dept_exam_supervision_credit_analytics_excel',
                    'dr_facilities_dashboard',
                    'paper_checking_dashboard',
                    'paper_setting_dashboard',
                    'paper_setting_completion_approve',
                    'paper_setting_completion_dismiss',
                    'exam_credit_settings',
                )
                + dr_extra
                + _pex
                + _pse
                + section_report_extra,
            ),
            _make_link(
                request,
                'User Management',
                'core:dept_exam_user_management',
                'fa-users-cog',
                'dept_exam_user_management',
                active_name_extra=(
                    'dept_exam_child_create',
                    'dept_exam_child_edit',
                    'dept_exam_child_delete',
                    'dept_exam_dr_report_excel',
                    'dept_exam_daily_dr_excel',
                ),
            ),
            _make_link(
                request,
                'Completion of duty',
                'core:dept_exam_completion_hub',
                'fa-clipboard-check',
                'dept_exam_completion_hub',
                active_name_extra=(
                    'dept_exam_completion_supervision',
                    'dept_exam_completion_supervision_save',
                    'dept_exam_completion_supervision_bulk',
                    'dept_exam_completion_checking',
                    'dept_exam_completion_checking_save',
                    'dept_exam_completion_checking_bulk',
                    'dept_exam_completion_showing',
                    'dept_exam_completion_showing_save',
                    'dept_exam_completion_showing_bulk',
                ),
            ),
            _make_link(
                request,
                'Analytics',
                'core:dept_exam_hub_analytics',
                'fa-chart-pie',
                'dept_exam_hub_analytics',
                active_name_extra=('dept_exam_hub_analytics_excel',),
            ),
            _make_link(
                request,
                'Paper-check credits',
                'core:dept_exam_credit_analytics',
                'fa-chart-line',
                'dept_exam_credit_analytics',
                active_name_extra=('dept_exam_credit_analytics_excel',),
            ),
            _make_link(
                request,
                'Supervision credits',
                'core:dept_exam_supervision_credit_analytics',
                'fa-user-check',
                'dept_exam_supervision_credit_analytics',
                active_name_extra=('dept_exam_supervision_credit_analytics_excel',),
            ),
            _make_link(
                request,
                'DR facilities',
                'core:dr_facilities_dashboard',
                'fa-table-list',
                'dr_facilities_dashboard',
                active_name_extra=dr_extra,
            ),
            _make_link(
                request,
                'Paper checking',
                'core:paper_checking_dashboard',
                'fa-check-double',
                'paper_checking_dashboard',
                active_name_extra=_pex,
            ),
            _make_link(
                request,
                'Paper setting',
                'core:paper_setting_dashboard',
                'fa-pen-fancy',
                'paper_setting_dashboard',
                active_name_extra=_pse,
            ),
            _make_link(
                request,
                'Paper solution',
                'core:paper_solution_dashboard',
                'fa-lightbulb',
                'paper_solution_dashboard',
                active_name_extra=(
                    'paper_solution_phase_detail',
                    'paper_solution_phase_upload',
                    'paper_solution_phase_clear',
                    'paper_solution_completion_approve',
                    'paper_solution_completion_dismiss',
                    'paper_solution_phase_rename',
                    'paper_solution_phase_delete',
                    'paper_solution_duty_add',
                ),
            ),
            _make_link(
                request,
                'Credit settings',
                'core:exam_credit_settings',
                'fa-sliders',
                'exam_credit_settings',
            ),
            _make_link(
                request,
                'Section credit report',
                'core:section_credit_report',
                'fa-file-invoice-dollar',
                'section_credit_report',
                active_name_extra=('section_credit_report_excel',),
            ),
            _make_link(
                request,
                'Overall faculty report',
                'core:overall_faculty_report',
                'fa-users-cog',
                'overall_faculty_report',
                active_name_extra=('overall_faculty_report_excel',),
            ),
        ]
        return {
            'sidebar_links': links,
            'is_super_admin': False,
            'faculty_portal_flags': None,
            'is_exam_admin': False,
            'is_exam_coordination': True,
            'faculty_working_department': None,
            'faculty_department_choices': [],
        }
    if role == 'dept_exam_child':
        dr_extra = ('dr_facilities_export_department', 'dr_facilities_export_faculty')
        _pex = (
            'paper_checking_phase_detail',
            'paper_checking_phase_upload',
            'paper_checking_phase_clear',
            'paper_checking_child_approve_completion',
            'paper_checking_child_dismiss_completion',
            'paper_checking_child_save_adjustment',
            'paper_checking_phase_subject_credits_save',
        )
        _pse = (
            'paper_setting_phase_detail',
            'paper_setting_phase_upload',
            'paper_setting_phase_clear',
            'paper_setting_completion_approve',
            'paper_setting_completion_dismiss',
        )
        links = [
            _make_link(
                request,
                'Sub-unit',
                'core:dept_exam_dashboard',
                'fa-layer-group',
                'dept_exam_dashboard',
                active_name_extra=(
                    'dept_exam_child_select_context',
                    'dept_exam_dr_report_excel',
                    'dept_exam_daily_dr_excel',
                    'dept_exam_credit_analytics',
                    'dept_exam_credit_analytics_excel',
                    'dept_exam_supervision_credit_analytics',
                    'dept_exam_supervision_credit_analytics_excel',
                    'dept_exam_proxy_supervision',
                    'dr_facilities_dashboard',
                    'paper_checking_dashboard',
                    'paper_setting_dashboard',
                    'paper_setting_completion_approve',
                    'paper_setting_completion_dismiss',
                    'section_credit_report',
                    'section_credit_report_excel',
                    'overall_faculty_report',
                    'overall_faculty_report_excel',
                )
                + dr_extra
                + _pex
                + _pse,
            ),
            _make_link(
                request,
                'All duties',
                'core:dept_exam_child_duties',
                'fa-calendar-days',
                'dept_exam_child_duties',
            ),
            _make_link(
                request,
                'Attendance sheet generation',
                'core:dept_exam_attendance_sheet_generation',
                'fa-file-signature',
                'dept_exam_attendance_sheet_generation',
                active_name_extra=('dept_exam_attendance_sheet_excel',),
            ),
            _make_link(
                request,
                'Proxy adjustment',
                'core:dept_exam_proxy_hub',
                'fa-people-arrows',
                'dept_exam_proxy_hub',
                active_name_extra=(
                    'dept_exam_proxy_supervision_page',
                    'dept_exam_proxy_checking',
                    'dept_exam_proxy_showing',
                    'dept_exam_proxy_supervision',
                ),
            ),
            _make_link(
                request,
                'Completion of duty',
                'core:dept_exam_completion_hub',
                'fa-clipboard-check',
                'dept_exam_completion_hub',
                active_name_extra=(
                    'dept_exam_completion_supervision',
                    'dept_exam_completion_supervision_save',
                    'dept_exam_completion_supervision_bulk',
                    'dept_exam_completion_checking',
                    'dept_exam_completion_checking_save',
                    'dept_exam_completion_checking_bulk',
                    'dept_exam_completion_showing',
                    'dept_exam_completion_showing_save',
                    'dept_exam_completion_showing_bulk',
                ),
            ),
            _make_link(
                request,
                'Analytics',
                'core:dept_exam_child_analytics',
                'fa-chart-pie',
                'dept_exam_child_analytics',
                active_name_extra=('dept_exam_child_analytics_excel',),
            ),
            _make_link(
                request,
                'Paper-check credits',
                'core:dept_exam_credit_analytics',
                'fa-chart-line',
                'dept_exam_credit_analytics',
                active_name_extra=('dept_exam_credit_analytics_excel',),
            ),
            _make_link(
                request,
                'Supervision credits',
                'core:dept_exam_supervision_credit_analytics',
                'fa-user-check',
                'dept_exam_supervision_credit_analytics',
                active_name_extra=('dept_exam_supervision_credit_analytics_excel',),
            ),
            _make_link(
                request,
                'DR facilities',
                'core:dr_facilities_dashboard',
                'fa-table-list',
                'dr_facilities_dashboard',
                active_name_extra=dr_extra,
            ),
            _make_link(
                request,
                'Paper checking',
                'core:paper_checking_dashboard',
                'fa-check-double',
                'paper_checking_dashboard',
                active_name_extra=_pex,
            ),
            _make_link(
                request,
                'Paper setting',
                'core:paper_setting_dashboard',
                'fa-pen-fancy',
                'paper_setting_dashboard',
                active_name_extra=_pse,
            ),
            _make_link(
                request,
                'Section credit report',
                'core:section_credit_report',
                'fa-file-invoice-dollar',
                'section_credit_report',
                active_name_extra=('section_credit_report_excel',),
            ),
            _make_link(
                request,
                'Overall faculty report',
                'core:overall_faculty_report',
                'fa-users-cog',
                'overall_faculty_report',
                active_name_extra=('overall_faculty_report_excel',),
            ),
        ]
        return {
            'sidebar_links': links,
            'is_super_admin': False,
            'faculty_portal_flags': None,
            'is_exam_admin': False,
            'is_exam_coordination': True,
            'faculty_working_department': None,
            'faculty_department_choices': [],
        }
    if role == 'exam_admin':
        links = [
            _make_link(
                request,
                'Exam Analytics Hub',
                'core:exam_admin_dashboard',
                'fa-chart-line',
                'exam_admin_dashboard',
                active_name_extra=(
                    'exam_admin_excel_compiled_dept',
                    'exam_admin_excel_compiled_all',
                    'exam_admin_excel_subject_by_dept',
                    'exam_admin_excel_subject_all',
                    'exam_admin_excel_phase_compile',
                    'exam_admin_excel_risk',
                    'exam_admin_excel_top10',
                ),
            ),
            _make_link(
                request,
                'Exam phases & uploads',
                'core:exam_admin_exam_phases_list',
                'fa-file-upload',
                'exam_admin_exam_phases_list',
                active_name_extra=('exam_admin_exam_phase_detail',),
            ),
            _make_link(request, 'Mark analytics (table)', 'core:exam_admin_mark_analytics', 'fa-table', 'exam_admin_mark_analytics'),
        ]
        return {
            'sidebar_links': links,
            'is_super_admin': False,
            'faculty_portal_flags': None,
            'is_exam_admin': True,
            'is_exam_coordination': False,
            'faculty_working_department': None,
            'faculty_department_choices': [],
        }
    if role == 'faculty':
        from core.exam_faculty_portal_visibility import faculty_has_exam_portal_history_rows
        from core.faculty_scope import (
            faculty_portal_member_departments_qs,
            get_faculty_exam_context_department,
            get_faculty_sidebar_department,
            get_faculty_working_department,
        )
        from core.views import get_faculty_user, user_can_manage_faculty_portal_settings

        faculty = get_faculty_user(request)
        dept = get_faculty_working_department(request) if faculty else None
        sidebar_dept = get_faculty_sidebar_department(request) if faculty else None
        exam_dept = get_faculty_exam_context_department(request) if faculty else None
        dept_choices_qs = faculty_portal_member_departments_qs(faculty) if faculty else None
        dept_choices = []
        if dept_choices_qs is not None:
            seen_dept_ids = set()
            for d in dept_choices_qs:
                if d.pk in seen_dept_ids:
                    continue
                seen_dept_ids.add(d.pk)
                dept_choices.append(d)
        dept_selected = sidebar_dept or dept or exam_dept
        nav_dept = sidebar_dept or dept
        _sem = getattr(dept, 'institute_semester', None) if dept else None
        _sif_sem_on = getattr(_sem, 'faculty_sif_enabled', True) if _sem else True
        flags = {
            'show_mark_attendance': getattr(nav_dept, 'faculty_show_mark_attendance', True) if nav_dept else True,
            'show_extra_lecture_requests': getattr(nav_dept, 'faculty_show_extra_lecture_requests', True) if nav_dept else True,
            'show_mentorship': getattr(nav_dept, 'faculty_show_mentorship', True) if nav_dept else True,
            'show_student_credentials': getattr(nav_dept, 'faculty_show_student_credentials', False) if nav_dept else False,
            'show_doubt': getattr(nav_dept, 'faculty_show_doubt_solving', True) if nav_dept else True,
            'show_project': getattr(nav_dept, 'faculty_show_project_solving', False) if nav_dept else False,
            'show_dr_load': getattr(nav_dept, 'faculty_show_dr_weekly_load', True) if nav_dept else True,
            'show_nt_dr': getattr(nav_dept, 'faculty_show_nt_dr', True) if nav_dept else True,
            'show_leave_apply': getattr(nav_dept, 'faculty_show_leave_apply', False) if nav_dept else False,
            'show_exam_credit_dr': bool(
                getattr(getattr(nav_dept, 'institute_semester', None), 'faculty_exam_credit_dr_enabled', False)
            )
            if nav_dept
            else False,
            'show_mark_analytics': getattr(nav_dept, 'faculty_show_mark_analytics', True) if nav_dept else True,
            'show_marks_report': getattr(nav_dept, 'faculty_show_marks_report', True) if nav_dept else True,
            'show_student_marksheet': getattr(nav_dept, 'faculty_show_student_marksheet', True) if nav_dept else True,
            'show_exam_duties': getattr(exam_dept, 'faculty_show_exam_duties', False) if exam_dept else False,
            'show_exam_credits': getattr(exam_dept, 'faculty_show_exam_credits_analytics', False)
            if exam_dept
            else False,
            'show_student_analytics_nav': getattr(nav_dept, 'faculty_show_student_analytics', False) if nav_dept else False,
            'show_risk_student_info': getattr(nav_dept, 'faculty_show_risk_student_info', True) if nav_dept else True,
            'show_risk_student_info_dual': getattr(nav_dept, 'faculty_show_risk_student_info_dual', False)
            if nav_dept
            else False,
            'show_daily_risky_student': getattr(nav_dept, 'faculty_show_daily_risky_student', True) if nav_dept else True,
            'show_suggestion_feedback': getattr(nav_dept, 'faculty_show_suggestion_feedback', False) if nav_dept else False,
            'show_exam_history_nav': faculty_has_exam_portal_history_rows(faculty) if faculty else False,
            'show_sif': _sif_sem_on,
        }
        links = [
            _make_link(request, 'Dashboard', 'core:faculty_dashboard', 'fa-tachometer-alt', 'faculty_dashboard'),
        ]
        # Wishes inbox (birthday + work anniversary)
        try:
            from core.faculty_birthday import unread_wish_count_for_faculty

            _wish_n = unread_wish_count_for_faculty(faculty)
        except Exception:
            _wish_n = 0
        _wish_label = f'Wishes ({_wish_n})' if _wish_n else 'Wishes'
        links.append(
            _make_link(
                request,
                _wish_label,
                'core:faculty_birthday_wishes',
                'fa-heart',
                'faculty_birthday_wishes',
                active_name_extra=('send_faculty_birthday_wish',),
            )
        )
        if flags['show_mark_attendance']:
            links.append(
                _make_link(
                    request,
                    'Mark Attendance',
                    'core:faculty_attendance_entry',
                    'fa-edit',
                    'faculty_attendance_entry',
                    active_name_extra=('faculty_attendance_save',),
                )
            )
        if flags['show_mark_attendance'] and flags['show_extra_lecture_requests']:
            links.append(
                _make_link(
                    request,
                    'Extra lecture request',
                    'core:faculty_extra_lecture_requests',
                    'fa-plus-circle',
                    'faculty_extra_lecture_requests',
                )
            )
        if flags['show_doubt']:
            links.append(_make_link(request, 'Doubt solving', 'core:faculty_doubt_solving', 'fa-comments', 'faculty_doubt_solving'))
        if flags['show_project']:
            links.append(_make_link(request, 'Project solving', 'core:faculty_project_solving', 'fa-diagram-project', 'faculty_project_solving'))
        if flags['show_dr_load']:
            links.append(_make_link(request, 'My DR weekly load', 'core:faculty_dr_load', 'fa-chart-bar', 'faculty_dr_load'))
        if flags['show_nt_dr']:
            links.append(
                _make_link(
                    request,
                    'Non-teaching DR',
                    'core:faculty_nt_dr_entry',
                    'fa-clipboard-list',
                    'faculty_nt_dr_entry',
                    active_name_extra=('faculty_nt_dr_department', 'faculty_nt_dr_analytics'),
                )
            )
        if flags['show_exam_credit_dr']:
            links.append(
                _make_link(
                    request,
                    'Exam Credit DR',
                    'core:faculty_exam_credit_dr_entry',
                    'fa-graduation-cap',
                    'faculty_exam_credit_dr_entry',
                    active_name_extra=('faculty_exam_credit_dr_department',),
                )
            )
        if flags['show_leave_apply']:
            links.append(
                _make_link(
                    request,
                    'Leave Apply',
                    'core:faculty_leave_apply',
                    'fa-calendar-minus',
                    'faculty_leave_apply',
                    active_name_extra=('faculty_leave_apply_pdf',),
                )
            )
        if flags['show_mentorship']:
            links.append(_make_link(request, 'Mentorship Students', 'core:faculty_mentorship', 'fa-users', 'faculty_mentorship'))
        if flags['show_student_credentials']:
            links.append(
                _make_link(
                    request,
                    'Student credentials',
                    'core:faculty_student_credentials',
                    'fa-key',
                    'faculty_student_credentials',
                    active_name_extra=(
                        'faculty_student_credentials_change',
                        'faculty_student_credentials_generate_one',
                    ),
                )
            )
        if flags['show_mentorship'] and flags['show_sif']:
            links.append(
                _make_link(
                    request,
                    'SIF',
                    'core:faculty_sif_students',
                    'fa-id-card',
                    'faculty_sif_students',
                    active_name_extra=(
                        'faculty_sif_student_detail',
                        'faculty_sif_student_view',
                        'faculty_sif_data_management',
                        'faculty_sif_import_personal',
                        'faculty_sif_import_mooc',
                        'faculty_sif_import_project_titles',
                        'faculty_sif_import_misc_semester',
                        'faculty_sif_import_less_attendance',
                    ),
                )
            )
        if flags['show_risk_student_info']:
            links.append(
                _make_link(
                    request,
                    'Risk student info',
                    'core:faculty_risk_student_info',
                    'fa-phone',
                    'faculty_risk_student_info',
                    active_name_extra=(
                        'faculty_risk_student_info_excel',
                        'faculty_risk_student_info_save',
                    ),
                )
            )
        if flags['show_daily_risky_student']:
            links.append(
                _make_link(
                    request,
                    'Daily risky student',
                    'core:faculty_daily_risk_student_info',
                    'fa-calendar-day',
                    'faculty_daily_risk_student_info',
                    active_name_extra=(),
                )
            )
        if flags['show_risk_student_info_dual']:
            links.append(
                _make_link(
                    request,
                    'Risk info (individual + overall)',
                    'core:faculty_risk_student_info_dual',
                    'fa-layer-group',
                    'faculty_risk_student_info_dual',
                    active_name_extra=(
                        'faculty_risk_student_info_dual_data',
                        'faculty_risk_student_info_dual_excel',
                        'faculty_risk_student_info_save',
                        'faculty_risk_student_info_save_to_sif',
                    ),
                )
            )
        if flags['show_exam_duties']:
            links.append(
                _make_link(
                    request,
                    'My exam duties',
                    'core:faculty_supervision_duties',
                    'fa-clipboard-check',
                    'faculty_supervision_duties',
                    active_name_extra=(
                        'faculty_supervision_duty_complete',
                        'faculty_paper_checking_completion_request',
                        'faculty_paper_setting_completion_request',
                    ),
                )
            )
        if flags['show_exam_credits']:
            links.append(
                _make_link(
                    request,
                    'Exam credits & analytics',
                    'core:faculty_exam_credits_analytics',
                    'fa-chart-pie',
                    'faculty_exam_credits_analytics',
                )
            )
        if flags['show_exam_history_nav']:
            if flags['show_exam_duties']:
                links.append(
                    _make_link(
                        request,
                        'History — exam duties',
                        'core:faculty_exam_history_duties',
                        'fa-clock-rotate-left',
                        'faculty_exam_history_duties',
                    )
                )
            if flags['show_exam_credits']:
                links.append(
                    _make_link(
                        request,
                        'History — credits & analytics',
                        'core:faculty_exam_history_credits_analytics',
                        'fa-archive',
                        'faculty_exam_history_credits_analytics',
                    )
                )
        if flags['show_student_analytics_nav']:
            links.append(
                _make_link(request, 'Student Analytics', 'core:faculty_student_analytics', 'fa-chart-bar', 'faculty_student_analytics')
            )
        if flags['show_mark_analytics']:
            links.append(_make_link(request, 'Mark Analytics', 'core:faculty_mark_analytics', 'fa-chart-line', 'faculty_mark_analytics'))
        if flags['show_marks_report']:
            links.append(_make_link(request, 'Marks Report', 'core:faculty_marks_report', 'fa-file-alt', 'faculty_marks_report'))
        if flags['show_student_marksheet']:
            links.append(_make_link(request, 'Student Marksheet', 'core:faculty_student_marksheet', 'fa-award', 'faculty_student_marksheet'))
        if flags['show_suggestion_feedback']:
            links.append(
                _make_link(
                    request,
                    'Suggestion & Feedback',
                    'core:faculty_feedback',
                    'fa-comment-dots',
                    'faculty_feedback',
                )
            )
        if user_can_manage_faculty_portal_settings(request):
            links.append(
                _make_link(
                    request,
                    'Management',
                    'core:admin_faculty_portal_management',
                    'fa-sliders-h',
                    'admin_faculty_portal_management',
                )
            )
        return {
            'sidebar_links': links,
            'is_super_admin': False,
            'faculty_portal_flags': flags,
            'is_exam_admin': False,
            'is_exam_coordination': False,
            'faculty_working_department': dept,
            'faculty_exam_context_department': exam_dept,
            'faculty_department_selected': dept_selected,
            'faculty_department_choices': dept_choices,
            'is_admission': False,
        }
    if role == 'admission':
        can_manage_adm_users = False
        try:
            can_manage_adm_users = bool(getattr(request.user.role_profile, 'admission_can_manage_users', False))
        except Exception:
            can_manage_adm_users = False
        links = [
            _make_link(
                request,
                'History',
                'core:admission_dashboard',
                'fa-clipboard-list',
                'admission_dashboard',
                active_name_extra=(
                    'admission_draft_new',
                    'admission_draft_edit',
                    'admission_draft_delete',
                    'admission_draft_print',
                    'admission_draft_pdf',
                ),
            ),
            _make_link(
                request,
                'Analytics',
                'core:admission_analytics',
                'fa-chart-pie',
                'admission_analytics',
            ),
            _make_link(request, 'New draft', 'core:admission_draft_new', 'fa-plus-circle', 'admission_draft_new'),
            _make_link(
                request,
                'Admission management',
                'core:admission_management',
                'fa-sliders-h',
                'admission_management',
                active_name_extra=('admission_save_sif_batch_year',),
            ),
            _make_external_link(
                'Students review form',
                'https://admission-system-eta.vercel.app/review/form',
                'fa-clipboard-check',
            ),
        ]
        if can_manage_adm_users:
            links.append(
                _make_link(
                    request,
                    'Required fields',
                    'core:admission_required_fields_settings',
                    'fa-sliders-h',
                    'admission_required_fields_settings',
                )
            )
            links.append(
                _make_link(
                    request,
                    'Manage users',
                    'core:admission_manage_users',
                    'fa-user-plus',
                    'admission_manage_users',
                )
            )
        admission_year = None
        try:
            admission_year = request.user.role_profile.admission_year
        except Exception:
            pass
        return {
            'sidebar_links': links,
            'is_super_admin': False,
            'faculty_portal_flags': None,
            'is_exam_admin': False,
            'is_exam_coordination': False,
            'faculty_working_department': None,
            'faculty_department_choices': [],
            'is_admission': True,
            'admission_intake': admission_year,
            'admission_can_manage_users': can_manage_adm_users,
        }
    if role == 'student':
        from core.views import get_student_user
        from core.student_portal_views import student_portal_nav_flags

        links = [
            _make_link(request, 'Dashboard', 'core:student_dashboard', 'fa-tachometer-alt', 'student_dashboard'),
        ]
        student = get_student_user(request)
        flags = student_portal_nav_flags(student)
        if flags['show_attendance_analytics']:
            links.append(
                _make_link(
                    request,
                    'Attendance Analytics',
                    'core:student_attendance_analytics',
                    'fa-chart-line',
                    'student_attendance_analytics',
                )
            )
        if flags['show_sif']:
            links.append(
                _make_link(
                    request,
                    'SIF',
                    'core:student_sif_view',
                    'fa-id-card',
                    'student_sif_view',
                    active_name_extra=('student_sif_full_view', 'student_sif_pdf'),
                )
            )
        if flags['show_mentorship']:
            links.append(
                _make_link(
                    request,
                    'Mentorship',
                    'core:student_mentorship',
                    'fa-user-tie',
                    'student_mentorship',
                )
            )
        if flags['show_friends']:
            links.append(
                _make_link(
                    request,
                    'Friends Details',
                    'core:student_friends_details',
                    'fa-user-friends',
                    'student_friends_details',
                )
            )
        if flags['show_hostel']:
            links.append(
                _make_link(
                    request,
                    'Hostel Details',
                    'core:student_hostel_details',
                    'fa-home',
                    'student_hostel_details',
                )
            )
        if flags['show_scholarship']:
            links.append(
                _make_link(
                    request,
                    'Scholarship Details',
                    'core:student_scholarship_details',
                    'fa-hand-holding-usd',
                    'student_scholarship_details',
                )
            )
        if flags['show_cocurricular']:
            links.append(
                _make_link(
                    request,
                    'Co-curricular Activities',
                    'core:student_cocurricular_details',
                    'fa-trophy',
                    'student_cocurricular_details',
                )
            )
        return {
            'sidebar_links': links,
            'is_super_admin': False,
            'faculty_portal_flags': None,
            'is_exam_admin': False,
            'is_exam_coordination': False,
            'faculty_working_department': None,
            'faculty_department_choices': [],
            'is_admission': False,
        }
    return {
        'sidebar_links': links,
        'is_super_admin': is_super_admin,
        'faculty_portal_flags': None,
        'is_exam_admin': False,
        'is_exam_coordination': False,
        'faculty_working_department': None,
        'faculty_department_choices': [],
        'is_admission': False,
    }


def faculty_profile_nav(request):
    from core.faculty_profile_views import navbar_faculty_profile_url

    return {'navbar_faculty_profile_url': navbar_faculty_profile_url(request)}
