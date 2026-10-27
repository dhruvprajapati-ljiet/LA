from django.contrib import admin
from .models import (
    InstituteSemester, InstituteSifUnlockSetting, AdmissionYear, Department, Batch, Subject,
    Faculty, FacultyDepartmentMembership, FacultyPortalReview, FacultyPortalSuggestion, Student,
    AdmissionSifDraft, StudentSifRecord, SifPageLock, RiskStudentMentorLog,
    DrEffectiveLoadRule, InstituteExamPhaseRiskThreshold, DepartmentExamPhaseRiskThreshold,
    ScheduleSlot, TermPhase, PhaseHoliday, FacultyAttendance, FacultyCombineDrCache,
    AttendanceNotificationLog, AttendanceLockSetting,
    LectureCancellation, LectureAdjustment, LectureMerge,
    ExtraLecture, ExtraLectureRequest,
    ExamPhase, ExamPhaseSubject, StudentMark, HODWeekLock, FacultyDoubtSession,
    FacultyDoubtRequest, FacultyDoubtRequestStudent,
    FacultyProjectRequest, FacultyProjectRequestStudent,
    DepartmentExamProfile, SupervisionExamPhase, SupervisionDuty,
    PaperCheckingPhase, PaperCheckingDuty, PaperCheckingAllocation, PaperCheckingAdjustedShare,
    PaperCheckingSubjectCredit,
    PaperCheckingCompletionRequest,
    PaperSettingPhase, PaperSettingDuty, PaperSettingCompletionRequest,
    DepartmentExamCreditRule,
)

@admin.register(InstituteSemester)
class InstituteSemesterAdmin(admin.ModelAdmin):
    list_display = (
        'code',
        'label',
        'sort_order',
        'faculty_portal_active',
        'faculty_sif_enabled',
        'faculty_exam_credit_dr_enabled',
        'created_at',
    )
    list_filter = ('faculty_portal_active', 'faculty_sif_enabled', 'faculty_exam_credit_dr_enabled')


@admin.register(AdmissionYear)
class AdmissionYearAdmin(admin.ModelAdmin):
    list_display = ('name', 'is_active', 'sort_order', 'created_at')
    list_filter = ('is_active',)
    search_fields = ('name',)
    ordering = ('-sort_order', '-pk')


@admin.register(Department)
class DepartmentAdmin(admin.ModelAdmin):
    list_display = ('name', 'institute_semester', 'faculty_portal_enabled', 'faculty_show_risk_student_info', 'dr_export_semester_label')
    list_filter = ('institute_semester', 'faculty_portal_enabled', 'faculty_show_risk_student_info')

@admin.register(Batch)
class BatchAdmin(admin.ModelAdmin):
    list_display = ('name', 'department')
    list_filter = ('department',)

@admin.register(Subject)
class SubjectAdmin(admin.ModelAdmin):
    list_display = ('name', 'code', 'department')
    list_filter = ('department',)

@admin.register(FacultyDepartmentMembership)
class FacultyDepartmentMembershipAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'department')
    list_filter = ('department',)
    search_fields = ('faculty__short_name', 'faculty__full_name', 'department__name')


@admin.register(Faculty)
class FacultyAdmin(admin.ModelAdmin):
    list_display = ('full_name', 'short_name', 'mobile_no', 'date_of_joining', 'department', 'user', 'portal_canonical')
    list_filter = ('department',)
    raw_id_fields = ('portal_canonical',)

@admin.register(Student)
class StudentAdmin(admin.ModelAdmin):
    list_display = ('roll_no', 'name', 'branch', 'batch', 'department')
    list_filter = ('department', 'batch')

@admin.register(ScheduleSlot)
class ScheduleSlotAdmin(admin.ModelAdmin):
    list_display = ('batch', 'day', 'time_slot', 'subject', 'faculty', 'effective_from')
    list_filter = ('department', 'day')

@admin.register(TermPhase)
class TermPhaseAdmin(admin.ModelAdmin):
    list_display = ('department',)

@admin.register(PhaseHoliday)
class PhaseHolidayAdmin(admin.ModelAdmin):
    list_display = ('department', 'phase', 'date')
    list_filter = ('department', 'phase')

@admin.register(FacultyAttendance)
class FacultyAttendanceAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'date', 'batch', 'lecture_slot')
    list_filter = ('date', 'faculty')
    search_fields = ('faculty__short_name', 'batch__name', 'lecture_slot')


@admin.register(LectureCancellation)
class LectureCancellationAdmin(admin.ModelAdmin):
    list_display = ('date', 'batch', 'time_slot')
    list_filter = ('date', 'batch__department')
    search_fields = ('batch__name', 'time_slot')


@admin.register(ExtraLecture)
class ExtraLectureAdmin(admin.ModelAdmin):
    list_display = ('date', 'batch', 'time_slot', 'subject', 'faculty', 'room_number')
    list_filter = ('date', 'batch__department')
    search_fields = ('batch__name', 'time_slot', 'room_number')


@admin.register(ExtraLectureRequest)
class ExtraLectureRequestAdmin(admin.ModelAdmin):
    list_display = ('date', 'batch', 'time_slot', 'subject', 'faculty', 'status', 'department', 'created_at')
    list_filter = ('status', 'department', 'date')
    search_fields = ('batch__name', 'time_slot', 'faculty__short_name')
    raw_id_fields = ('requested_by', 'faculty', 'extra_lecture')


@admin.register(FacultyDoubtSession)
class FacultyDoubtSessionAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'date', 'batch', 'student', 'start_time', 'end_time', 'created_at')
    list_filter = ('date', 'batch__department')
    search_fields = ('faculty__short_name', 'student__roll_no', 'student__name')
    raw_id_fields = ('faculty', 'batch', 'student')
    ordering = ('-date', '-start_time')


class FacultyDoubtRequestStudentInline(admin.TabularInline):
    model = FacultyDoubtRequestStudent
    raw_id_fields = ('student',)
    extra = 0


@admin.register(FacultyDoubtRequest)
class FacultyDoubtRequestAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'date', 'batches_list', 'location', 'status', 'start_time', 'end_time', 'created_at')
    list_filter = ('status', 'date', 'department')
    search_fields = ('faculty__short_name', 'batches__name')
    filter_horizontal = ('batches',)
    raw_id_fields = ('faculty', 'department', 'batch', 'reviewed_by')
    inlines = [FacultyDoubtRequestStudentInline]
    ordering = ('-date', '-pk')

    @admin.display(description='Batches')
    def batches_list(self, obj):
        return obj.batches_label()


class FacultyProjectRequestStudentInline(admin.TabularInline):
    model = FacultyProjectRequestStudent
    raw_id_fields = ('student',)
    extra = 0


@admin.register(FacultyProjectRequest)
class FacultyProjectRequestAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'date', 'batches_list', 'location', 'status', 'start_time', 'end_time', 'created_at')
    list_filter = ('status', 'date', 'department')
    search_fields = ('faculty__short_name', 'batches__name')
    filter_horizontal = ('batches',)
    raw_id_fields = ('faculty', 'department', 'batch', 'reviewed_by')
    inlines = [FacultyProjectRequestStudentInline]
    ordering = ('-date', '-pk')

    @admin.display(description='Batches')
    def batches_list(self, obj):
        return obj.batches_label()


@admin.register(ExamPhase)
class ExamPhaseAdmin(admin.ModelAdmin):
    list_display = ('name', 'department')
    list_filter = ('department',)


@admin.register(ExamPhaseSubject)
class ExamPhaseSubjectAdmin(admin.ModelAdmin):
    list_display = ('exam_phase', 'subject')
    list_filter = ('exam_phase__department',)


@admin.register(StudentMark)
class StudentMarkAdmin(admin.ModelAdmin):
    list_display = ('student', 'exam_phase', 'subject', 'marks_obtained', 'marks_status')
    list_filter = ('exam_phase', 'subject__department', 'marks_status')
    search_fields = ('student__roll_no', 'student__name', 'student__enrollment_no')


@admin.register(HODWeekLock)
class HODWeekLockAdmin(admin.ModelAdmin):
    list_display = ('department', 'phase', 'week_index', 'locked_at')
    list_filter = ('department', 'phase')


@admin.register(DepartmentExamProfile)
class DepartmentExamProfileAdmin(admin.ModelAdmin):
    list_display = ('user', 'department', 'parent', 'subunit_code', 'is_hub_coordinator', 'invited_by')
    list_filter = ('department', 'is_hub_coordinator')
    raw_id_fields = ('user', 'parent', 'invited_by')


@admin.register(SupervisionExamPhase)
class SupervisionExamPhaseAdmin(admin.ModelAdmin):
    list_display = ('name', 'department', 'hub_coordinator', 'created_at')
    list_filter = ('department', 'hub_coordinator')


@admin.register(PaperCheckingPhase)
class PaperCheckingPhaseAdmin(admin.ModelAdmin):
    list_display = ('name', 'institute_scope', 'department', 'hub_coordinator', 'created_at')
    list_filter = ('institute_scope', 'department', 'hub_coordinator')


class PaperCheckingAllocationInline(admin.TabularInline):
    model = PaperCheckingAllocation
    extra = 0


@admin.register(PaperCheckingSubjectCredit)
class PaperCheckingSubjectCreditAdmin(admin.ModelAdmin):
    list_display = ('phase', 'subject_name', 'is_practical', 'credit_per_paper_theory', 'credit_online_per_paper', 'credit_offline_per_paper', 'updated_at')
    list_filter = ('phase', 'is_practical')
    search_fields = ('subject_name',)


@admin.register(PaperCheckingAdjustedShare)
class PaperCheckingAdjustedShareAdmin(admin.ModelAdmin):
    list_display = ('duty', 'faculty', 'paper_count', 'created_by', 'created_at')
    list_filter = ('duty__phase',)
    raw_id_fields = ('duty', 'faculty', 'created_by')


@admin.register(PaperCheckingCompletionRequest)
class PaperCheckingCompletionRequestAdmin(admin.ModelAdmin):
    list_display = ('duty', 'faculty', 'status', 'submitted_at', 'decided_at', 'decided_by')
    list_filter = ('status',)
    raw_id_fields = ('duty', 'faculty', 'decided_by')


@admin.register(PaperCheckingDuty)
class PaperCheckingDutyAdmin(admin.ModelAdmin):
    list_display = ('phase', 'faculty', 'exam_date', 'subject_name', 'total_students', 'deadline_date')
    list_filter = ('phase',)
    search_fields = ('subject_name', 'evaluator_short_raw', 'faculty__full_name')
    inlines = [PaperCheckingAllocationInline]
    raw_id_fields = ('phase', 'faculty')


@admin.register(PaperSettingPhase)
class PaperSettingPhaseAdmin(admin.ModelAdmin):
    list_display = ('name', 'institute_scope', 'department', 'hub_coordinator', 'created_at')
    list_filter = ('institute_scope', 'department', 'hub_coordinator')


@admin.register(PaperSettingDuty)
class PaperSettingDutyAdmin(admin.ModelAdmin):
    list_display = ('phase', 'faculty', 'duty_date', 'deadline_date', 'subject_name')
    list_filter = ('phase',)
    search_fields = ('subject_name', 'faculty_short_raw', 'faculty__full_name')
    raw_id_fields = ('phase', 'faculty')


@admin.register(PaperSettingCompletionRequest)
class PaperSettingCompletionRequestAdmin(admin.ModelAdmin):
    list_display = ('duty', 'faculty', 'status', 'submitted_at', 'decided_at', 'decided_by')
    list_filter = ('status',)
    raw_id_fields = ('duty', 'faculty', 'decided_by')


@admin.register(DepartmentExamCreditRule)
class DepartmentExamCreditRuleAdmin(admin.ModelAdmin):
    list_display = ('department', 'task', 'phase_bucket', 'subject_name', 'credit', 'updated_at')
    list_filter = ('task', 'phase_bucket')
    raw_id_fields = ('department',)


@admin.register(SupervisionDuty)
class SupervisionDutyAdmin(admin.ModelAdmin):
    list_display = (
        'phase',
        'faculty',
        'original_faculty',
        'is_proxy',
        'completion_status',
        'supervision_date',
        'division_code',
        'block_no',
        'room_no',
    )
    list_filter = ('phase__department', 'phase', 'completion_status', 'is_proxy')
    search_fields = ('faculty__full_name', 'faculty_name_raw', 'subject_name')
    raw_id_fields = ('phase', 'faculty', 'original_faculty')


# —— SIF (admission + enrolled students) ——

@admin.register(AdmissionSifDraft)
class AdmissionSifDraftAdmin(admin.ModelAdmin):
    list_display = (
        'merit_number', 'student_name', 'admission_year', 'department',
        'is_approved', 'is_active', 'linked_student', 'updated_at',
    )
    list_filter = ('is_approved', 'is_active', 'admission_year', 'department')
    search_fields = ('merit_number', 'student_name', 'faculty_name')
    raw_id_fields = ('admission_year', 'institute_semester', 'department', 'created_by', 'linked_student', 'approved_by')
    readonly_fields = ('created_at', 'updated_at', 'approved_at')


@admin.register(StudentSifRecord)
class StudentSifRecordAdmin(admin.ModelAdmin):
    list_display = ('student', 'department', 'section_key', 'section_label', 'updated_by', 'updated_at')
    list_filter = ('department', 'section_key')
    search_fields = ('student__roll_no', 'student__name', 'section_key', 'section_label')
    raw_id_fields = ('student', 'department', 'updated_by')
    readonly_fields = ('updated_at',)


@admin.register(SifPageLock)
class SifPageLockAdmin(admin.ModelAdmin):
    list_display = ('institute_semester', 'department', 'section_key', 'section_label', 'is_locked', 'updated_at')
    list_filter = ('institute_semester', 'is_locked')
    search_fields = ('section_key', 'section_label')
    raw_id_fields = ('institute_semester', 'department')
    readonly_fields = ('updated_at',)


@admin.register(InstituteSifUnlockSetting)
class InstituteSifUnlockSettingAdmin(admin.ModelAdmin):
    list_display = ('pk', 'updated_at')
    readonly_fields = ('updated_at',)


# —— Institute / DR / risk thresholds ——

@admin.register(DrEffectiveLoadRule)
class DrEffectiveLoadRuleAdmin(admin.ModelAdmin):
    list_display = (
        'institute_semester', 'lecture_type', 'batch_strength_min', 'batch_strength_max',
        'effective_load', 'name_of_lecture',
    )
    list_filter = ('institute_semester', 'lecture_type')
    raw_id_fields = ('institute_semester',)


@admin.register(InstituteExamPhaseRiskThreshold)
class InstituteExamPhaseRiskThresholdAdmin(admin.ModelAdmin):
    list_display = ('institute_semester', 'phase_name', 'fail_below_marks')
    list_filter = ('institute_semester',)
    raw_id_fields = ('institute_semester',)


@admin.register(DepartmentExamPhaseRiskThreshold)
class DepartmentExamPhaseRiskThresholdAdmin(admin.ModelAdmin):
    list_display = ('department', 'phase_name', 'fail_below_marks')
    list_filter = ('department',)
    raw_id_fields = ('department',)


# —— Faculty portal feedback ——

@admin.register(FacultyPortalReview)
class FacultyPortalReviewAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'department', 'website_rating', 'created_at')
    list_filter = ('department', 'website_rating')
    search_fields = ('faculty__short_name', 'faculty__full_name', 'website_review')
    raw_id_fields = ('faculty', 'department')
    readonly_fields = ('created_at',)


@admin.register(FacultyPortalSuggestion)
class FacultyPortalSuggestionAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'department', 'created_at')
    list_filter = ('department',)
    search_fields = ('faculty__short_name', 'suggestion_text')
    raw_id_fields = ('faculty', 'department')
    readonly_fields = ('created_at',)


# —— Risk / attendance extras ——

@admin.register(RiskStudentMentorLog)
class RiskStudentMentorLogAdmin(admin.ModelAdmin):
    list_display = ('student', 'department', 'faculty', 'kind', 'phase', 'week_index', 'call_date', 'updated_at')
    list_filter = ('kind', 'phase', 'department')
    search_fields = ('student__roll_no', 'student__name', 'subject_name', 'remarks')
    raw_id_fields = ('student', 'department', 'faculty')
    readonly_fields = ('updated_at',)


@admin.register(FacultyCombineDrCache)
class FacultyCombineDrCacheAdmin(admin.ModelAdmin):
    list_display = ('faculty', 'date', 'batch', 'lecture_slot', 'subject', 'effective_load', 'updated_at')
    list_filter = ('department', 'date')
    search_fields = ('faculty__short_name', 'batch__name', 'lecture_slot')
    raw_id_fields = ('department', 'faculty', 'batch', 'subject')
    readonly_fields = ('updated_at',)


@admin.register(AttendanceNotificationLog)
class AttendanceNotificationLogAdmin(admin.ModelAdmin):
    list_display = ('student', 'notification_type', 'sent_at')
    list_filter = ('notification_type',)
    search_fields = ('student__roll_no', 'student__name')
    raw_id_fields = ('student',)
    readonly_fields = ('sent_at',)


@admin.register(AttendanceLockSetting)
class AttendanceLockSettingAdmin(admin.ModelAdmin):
    list_display = ('department', 'enabled', 'lock_hour', 'lock_minute')
    list_filter = ('enabled',)
    raw_id_fields = ('department',)


# —— Lecture schedule overrides ——

@admin.register(LectureAdjustment)
class LectureAdjustmentAdmin(admin.ModelAdmin):
    list_display = ('date', 'batch', 'time_slot', 'new_faculty', 'new_subject', 'created_at')
    list_filter = ('date', 'batch__department')
    search_fields = ('batch__name', 'time_slot')
    raw_id_fields = ('batch', 'original_faculty', 'original_subject', 'new_faculty', 'new_subject')
    readonly_fields = ('created_at',)


@admin.register(LectureMerge)
class LectureMergeAdmin(admin.ModelAdmin):
    list_display = (
        'date', 'host_batch', 'host_time_slot', 'guest_batch', 'guest_time_slot', 'created_at',
    )
    list_filter = ('date',)
    search_fields = ('host_batch__name', 'guest_batch__name')
    raw_id_fields = (
        'host_batch', 'guest_batch', 'guest_original_faculty', 'guest_original_subject',
    )
    readonly_fields = ('created_at',)


# —— Doubt / project request students (standalone browse) ——

@admin.register(FacultyDoubtRequestStudent)
class FacultyDoubtRequestStudentAdmin(admin.ModelAdmin):
    list_display = ('request', 'student')
    raw_id_fields = ('request', 'student')


@admin.register(FacultyProjectRequestStudent)
class FacultyProjectRequestStudentAdmin(admin.ModelAdmin):
    list_display = ('request', 'student')
    raw_id_fields = ('request', 'student')


@admin.register(PaperCheckingAllocation)
class PaperCheckingAllocationAdmin(admin.ModelAdmin):
    list_display = ('duty', 'department', 'department_code_raw', 'block_range')
    list_filter = ('duty__phase', 'department')
    search_fields = ('department_code_raw', 'block_range')
    raw_id_fields = ('duty', 'department')
