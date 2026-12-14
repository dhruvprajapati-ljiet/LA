"""
Core models for LJIET_Attendance.
"""
from datetime import date
from django.db import models
from django.contrib.auth.models import User


class InstituteSemester(models.Model):
    """Academic period for the whole institute (e.g. SY EVEN 2026). All departments, attendance, and exam data belong to one row."""

    code = models.SlugField(
        max_length=64,
        unique=True,
        help_text='Stable id shown in URLs/exports, e.g. SY_EVEN_2026',
    )
    label = models.CharField(max_length=200)
    sort_order = models.PositiveSmallIntegerField(
        default=0,
        help_text='Higher sorts first in pickers.',
    )
    created_at = models.DateTimeField(auto_now_add=True)
    faculty_portal_active = models.BooleanField(
        default=False,
        help_text='When off, faculty users cannot see attendance, mentorship, or other portal data for departments in this period. Super admin and departmental admin views are unchanged. Turn on when the period is ready for faculty. Exam duties and credits for this semester still appear under History (read-only) when exam menu is enabled for the department.',
    )
    faculty_sif_enabled = models.BooleanField(
        default=True,
        help_text='When off, faculty cannot see or use SIF (Student Information Form) for departments in this academic semester. Super admin changes this on Academic semesters (semester super admin: their period only).',
    )
    faculty_exam_credit_dr_enabled = models.BooleanField(
        default=False,
        help_text='When on, Exam Credit DR appears for faculty and HOD for departments in this academic semester. Super admin turns this on/off on Academic semesters (semester super admin: their period only).',
    )
    sif_page_1_locked = models.BooleanField(
        default=False,
        help_text='When on, SIF page 1 is read-only unless unlocked by password for the current browser session.',
    )
    sif_page_2_locked = models.BooleanField(
        default=False,
        help_text='When on, SIF page 2 is read-only unless unlocked by password for the current browser session.',
    )
    sif_page_unlock_password_hash = models.CharField(
        max_length=255,
        blank=True,
        default='',
        help_text=(
            'Optional semester override. If blank, uses the institute-wide common SIF unlock password.'
        ),
    )
    risk_attendance_min_percent = models.DecimalField(
        max_digits=5,
        decimal_places=2,
        default=75,
        help_text='Institute default: cumulative attendance below this %% is at-risk (all term phases). Departments can override.',
    )

    class Meta:
        ordering = ['-sort_order', '-pk']
        verbose_name = 'Academic semester'
        verbose_name_plural = 'Academic semesters'

    def __str__(self):
        return self.label


class InstituteSifUnlockSetting(models.Model):
    """Singleton row (pk=1): institute-wide default SIF page unlock password for all semesters."""

    unlock_password_hash = models.CharField(
        max_length=255,
        blank=True,
        default='',
        help_text='Default unlock password for all semesters/departments unless overridden.',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = 'Institute SIF unlock (default)'
        verbose_name_plural = 'Institute SIF unlock (default)'

    def __str__(self):
        return 'Institute SIF unlock (default)'

    @classmethod
    def get_singleton(cls):
        obj, _ = cls.objects.get_or_create(pk=1, defaults={'unlock_password_hash': ''})
        return obj


class InstituteSifDataManagementSetting(models.Model):
    """Singleton row (pk=1): institute-wide default password for faculty SIF Data Management uploads."""

    access_password_hash = models.CharField(
        max_length=255,
        blank=True,
        default='',
        help_text='Default password for SIF Data Management (bulk/import). HOD may override per department.',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = 'Institute SIF data management password (default)'
        verbose_name_plural = 'Institute SIF data management password (default)'

    def __str__(self):
        return 'Institute SIF data management password (default)'

    @classmethod
    def get_singleton(cls):
        obj, _ = cls.objects.get_or_create(pk=1, defaults={'access_password_hash': ''})
        return obj


class AdmissionYear(models.Model):
    """
    Named admission intake (e.g. Admission 2026 Regular). Standalone — not tied to an academic semester;
    admission portal users are assigned one intake. Drafts still use a department (and its semester) for data.
    """

    name = models.CharField(max_length=200)
    is_active = models.BooleanField(
        default=True,
        help_text='Inactive intakes are hidden when assigning new admission logins.',
    )
    sort_order = models.PositiveSmallIntegerField(default=0)
    sif_batch_year = models.CharField(
        max_length=4,
        blank=True,
        default='',
        help_text='SIF title start year for this intake (e.g. 2026).',
    )
    sif_batch_end_year = models.CharField(
        max_length=4,
        blank=True,
        default='',
        help_text='SIF title end year for this intake (e.g. 2030).',
    )
    sif_admission_type = models.CharField(
        max_length=10,
        blank=True,
        default='regular',
        choices=(
            ('regular', 'Regular'),
            ('d2d', 'D2D'),
        ),
        help_text='Shown in SIF masthead as Regular Batch or D2D Batch (not both).',
    )
    subuser_history_password_hash = models.CharField(
        max_length=255,
        blank=True,
        default='',
        help_text='Optional: common password required for admission sub-users to open History for this intake.',
    )
    sif_page_1_locked = models.BooleanField(
        default=False,
        help_text='When on, approved Admission SIF page 1 is read-only unless unlocked by password for the current session.',
    )
    sif_page_2_locked = models.BooleanField(
        default=False,
        help_text='When on, approved Admission SIF page 2 is read-only unless unlocked by password for the current session.',
    )
    sif_page_3_locked = models.BooleanField(
        default=False,
        help_text='When on, approved Admission SIF page 3 is read-only unless unlocked by password for the current session.',
    )
    sif_page_4_locked = models.BooleanField(
        default=False,
        help_text='When on, approved Admission SIF page 4 is read-only unless unlocked by password for the current session.',
    )
    sif_page_5_locked = models.BooleanField(
        default=False,
        help_text='When on, approved Admission SIF page 5 (mentor) is read-only unless unlocked by password for the current session.',
    )
    required_sif_field_keys = models.JSONField(
        null=True,
        blank=True,
        default=None,
        help_text=(
            'Per-intake required SIF fields as composite keys "section_key::field_key". '
            'Null = built-in defaults; a saved list (even empty) is used as configured.'
        ),
    )
    most_important_sif_field_keys = models.JSONField(
        null=True,
        blank=True,
        default=None,
        help_text=(
            'Per-intake most-important SIF fields as composite keys "section_key::field_key". '
            'Shown in green on SIF forms; can overlap with required (compulsory) fields.'
        ),
    )
    institute_semester = models.ForeignKey(
        'InstituteSemester',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='admission_intakes',
        help_text=(
            'Which academic semester’s Admin → SIF lock/unlock password applies to this intake. '
            'Example: link Admission 2026 to SY EVEN 2026 so the same unlock password works.'
        ),
    )
    sif_page_unlock_password_hash = models.CharField(
        max_length=255,
        blank=True,
        default='',
        help_text=(
            'Optional intake-only unlock password. If blank, uses the linked semester’s '
            'password from Admin → SIF lock/unlock.'
        ),
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-sort_order', '-pk']
        verbose_name = 'Admission year (intake)'
        verbose_name_plural = 'Admission years (intakes)'

    def __str__(self):
        return self.name


class DrEffectiveLoadRule(models.Model):
    """Per academic semester: DR weekly effective load by lecture type (TL/PTL/ETL) and batch strength (total enrolled)."""

    LECTURE_TL = 'TL'
    LECTURE_PTL = 'PTL'
    LECTURE_ETL = 'ETL'
    LECTURE_TYPE_CHOICES = [
        (LECTURE_TL, 'TL — Timetable (regular)'),
        (LECTURE_PTL, 'PTL — Proxy / adjustment'),
        (LECTURE_ETL, 'ETL — Extra lecture'),
    ]

    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='dr_effective_load_rules',
    )
    lecture_type = models.CharField(max_length=8, choices=LECTURE_TYPE_CHOICES)
    batch_strength_min = models.PositiveIntegerField(
        default=0,
        help_text='Inclusive: applies when the batch has at least this many students (enrolled total).',
    )
    batch_strength_max = models.PositiveIntegerField(
        null=True,
        blank=True,
        help_text='Inclusive upper bound; leave blank for no maximum.',
    )
    effective_load = models.FloatField()
    name_of_lecture = models.CharField(
        max_length=120,
        blank=True,
        default='',
        help_text='Shown in Daily Report “Lecture type” when this rule matches (batch total in min–max inclusive). Leave blank to show TL/PTL/ETL.',
    )

    class Meta:
        ordering = ['institute_semester', 'lecture_type', 'batch_strength_min', 'pk']
        indexes = [
            models.Index(fields=['institute_semester', 'lecture_type']),
        ]
        verbose_name = 'DR effective load rule'
        verbose_name_plural = 'DR effective load rules'

    def __str__(self):
        band = (
            f'{self.batch_strength_min}–{self.batch_strength_max}'
            if self.batch_strength_max is not None
            else f'{self.batch_strength_min}+'
        )
        tag = (self.name_of_lecture or '').strip() or self.lecture_type
        return f'{self.institute_semester} {tag} students {band} → {self.effective_load}'


class Department(models.Model):
    name = models.CharField(max_length=200)
    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='departments',
    )
    dr_export_semester_label = models.CharField(
        max_length=20,
        blank=True,
        help_text='Short label for Daily Report exports (e.g. Roman IV) — not the institute semester record.',
    )
    include_extra_lectures_in_attendance = models.BooleanField(
        default=False,
        help_text='If on, extra lectures count in held/percentages like regular slots. If off, faculty can still mark attendance but totals exclude extras.',
    )
    faculty_show_mark_attendance = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Mark Attendance and saving attendance is blocked.',
    )
    faculty_show_extra_lecture_requests = models.BooleanField(
        default=True,
        help_text='If off, faculty cannot submit extra-lecture requests and HOD review is hidden; admin “Add Extra Lecture” is unchanged.',
    )
    faculty_show_mentorship = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Mentorship Students.',
    )
    faculty_show_student_credentials = models.BooleanField(
        default=False,
        help_text='If on, faculty sidebar shows Student credentials (mentees’ username / password).',
    )
    risk_attendance_min_percent = models.DecimalField(
        max_digits=5,
        decimal_places=2,
        null=True,
        blank=True,
        help_text='If set, overrides institute semester default for at-risk attendance %.',
    )
    faculty_show_doubt_solving = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Doubt solving and the feature is blocked.',
    )
    faculty_show_project_solving = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Project solving and the feature is blocked.',
    )
    faculty_show_dr_weekly_load = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides My DR weekly load.',
    )
    faculty_show_nt_dr = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Non-teaching DR and faculty cannot open entry, department table, or analytics.',
    )
    faculty_show_leave_apply = models.BooleanField(
        default=False,
        help_text='If off, faculty sidebar hides Leave Apply and HOD leave tools for this department are hidden.',
    )
    faculty_show_exam_credit_dr = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Exam Credit DR and faculty cannot open entry or department table.',
    )
    faculty_show_mark_analytics = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Mark analytics and related exports.',
    )
    faculty_show_marks_report = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Marks report.',
    )
    faculty_show_student_marksheet = models.BooleanField(
        default=True,
        help_text='If off, faculty sidebar hides Student marksheet.',
    )
    faculty_show_exam_duties = models.BooleanField(
        default=False,
        help_text='If off, faculty sidebar hides My exam duties and related actions.',
    )
    faculty_show_exam_credits_analytics = models.BooleanField(
        default=False,
        help_text='If off, faculty sidebar hides Exam credits & analytics.',
    )
    faculty_show_student_analytics = models.BooleanField(
        default=False,
        help_text='If off, faculty sidebar hides Student Analytics.',
    )
    faculty_show_risk_student_info = models.BooleanField(
        default=True,
        help_text='If off, Risk student info (faculty + admin), student-wise Excel, and admin Risk students (Excel) export are hidden and blocked.',
    )
    faculty_show_daily_risky_student = models.BooleanField(
        default=False,
        help_text='If off, Daily risky student sidebar/tools (faculty + admin/HOD) are hidden and blocked.',
    )
    faculty_show_risk_student_info_dual = models.BooleanField(
        default=False,
        help_text=(
            'If on, faculty see an extra sidebar item: Risk student info (individual + overall) — '
            'shows cumulative at-risk students and those at-risk for the selected week only (badges). '
            'The original Risk student info page is unchanged.'
        ),
    )
    faculty_show_suggestion_feedback = models.BooleanField(
        default=False,
        help_text='If off, Suggestion & Feedback sidebar and page are hidden for faculty in this department.',
    )
    student_show_attendance_analytics = models.BooleanField(
        default=False,
        help_text='If off, student sidebar hides Attendance Analytics.',
    )
    student_show_sif = models.BooleanField(
        default=False,
        help_text='If off, student sidebar hides SIF (even when SIF data exists).',
    )
    student_show_mentorship = models.BooleanField(
        default=False,
        help_text='If off, student sidebar hides Mentorship.',
    )
    student_show_friends_details = models.BooleanField(
        default=False,
        help_text='If on, student sidebar shows Friends Details (semester-wise friends circle synced to SIF page 40).',
    )
    student_show_hostel_details = models.BooleanField(
        default=False,
        help_text='If on, student sidebar shows Hostel Details (semester-wise PG/hostel synced to SIF page 34).',
    )
    student_show_scholarship_details = models.BooleanField(
        default=False,
        help_text='If on, student sidebar shows Scholarship Details (Sem 1–4 → SIF 36, Sem 5–8 → SIF 37).',
    )
    student_show_cocurricular_details = models.BooleanField(
        default=False,
        help_text='If on, student sidebar shows Co-curricular Activities (semester-wise events synced to SIF page 35).',
    )
    faculty_portal_enabled = models.BooleanField(
        default=False,
        help_text='Master switch: when off, this department is hidden from faculty portal (attendance, mentorship, etc.). HOD / super admin dashboards are unchanged. Enable in Management when this division should use the faculty portal.',
    )
    sif_page_unlock_password_hash = models.CharField(
        max_length=255,
        blank=True,
        default='',
        help_text=(
            'Optional department override. If blank, uses semester override or institute common password.'
        ),
    )
    sif_data_management_password_hash = models.CharField(
        max_length=255,
        blank=True,
        default='',
        help_text=(
            'Optional department override for faculty SIF Data Management (uploads). '
            'If blank, uses institute default password.'
        ),
    )

    class Meta:
        ordering = ['name']

    def __str__(self):
        return self.name


class InstituteExamPhaseRiskThreshold(models.Model):
    """Super-admin defaults: marks below this value are at-risk for the phase (per academic semester)."""

    institute_semester = models.ForeignKey(
        InstituteSemester, on_delete=models.CASCADE, related_name='exam_phase_risk_thresholds'
    )
    phase_name = models.CharField(max_length=50, help_text='Exam phase name, e.g. T1, T2, SEE')
    fail_below_marks = models.DecimalField(
        max_digits=6,
        decimal_places=2,
        default=9,
        help_text='At-risk if marks obtained is strictly less than this (same as legacy &lt; 9).',
    )

    class Meta:
        ordering = ['institute_semester', 'phase_name']
        unique_together = [('institute_semester', 'phase_name')]
        verbose_name = 'Institute mark at-risk threshold (phase)'
        verbose_name_plural = 'Institute mark at-risk thresholds (phase)'

    def __str__(self):
        return f'{self.institute_semester} {self.phase_name} < {self.fail_below_marks}'


class DepartmentExamPhaseRiskThreshold(models.Model):
    """Department override for mark at-risk cutoff per exam phase (HOD / super admin)."""

    department = models.ForeignKey(
        Department, on_delete=models.CASCADE, related_name='exam_phase_risk_thresholds'
    )
    phase_name = models.CharField(max_length=50)
    fail_below_marks = models.DecimalField(
        max_digits=6,
        decimal_places=2,
        default=9,
        help_text='At-risk if marks strictly less than this.',
    )

    class Meta:
        ordering = ['department', 'phase_name']
        unique_together = [('department', 'phase_name')]
        verbose_name = 'Department mark at-risk threshold (phase)'
        verbose_name_plural = 'Department mark at-risk thresholds (phase)'

    def __str__(self):
        return f'{self.department} {self.phase_name} < {self.fail_below_marks}'


class Batch(models.Model):
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    name = models.CharField(max_length=100)  # e.g. A1, B2, CE-A

    class Meta:
        ordering = ['name']
        unique_together = ('department', 'name')

    def __str__(self):
        return f"{self.name} ({self.department.name})"


class Subject(models.Model):
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    name = models.CharField(max_length=150)
    code = models.CharField(max_length=30, blank=True)

    class Meta:
        ordering = ['name']
        unique_together = ('department', 'name')

    def __str__(self):
        return self.name


class Faculty(models.Model):
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    full_name = models.CharField(max_length=200)
    short_name = models.CharField(max_length=30)  # e.g. UMS, PSK
    email = models.EmailField(blank=True)
    mobile_no = models.CharField(max_length=20, blank=True)
    date_of_joining = models.DateField(null=True, blank=True)
    date_of_birth = models.DateField(
        null=True,
        blank=True,
        help_text='Used for birthday wishes on the HOD/admin dashboard.',
    )
    designation = models.CharField(
        max_length=200,
        blank=True,
        help_text='e.g. Assistant Professor, HOD',
    )
    qualification = models.CharField(
        max_length=300,
        blank=True,
        help_text='e.g. M.Tech, Ph.D.',
    )
    pan_no = models.CharField(max_length=20, blank=True)
    biometric_no = models.CharField(max_length=30, blank=True)
    employee_code = models.CharField(max_length=40, blank=True)
    qualification_degree = models.CharField(max_length=120, blank=True)
    qualification_university = models.CharField(max_length=200, blank=True)
    qualification_attained_date = models.CharField(
        max_length=80,
        blank=True,
        help_text='Date/month/year of highest qualification (as in HR sheet)',
    )
    designation_norms = models.CharField(max_length=200, blank=True)
    date_designated_professor = models.DateField(
        null=True,
        blank=True,
        help_text='Date designated Professor / Associate Professor',
    )
    profile_department_code = models.CharField(
        max_length=50,
        blank=True,
        help_text='Current department code in LJIET system (e.g. SY1)',
    )
    department_as_per_qualification = models.CharField(max_length=100, blank=True)
    ljiet_role = models.CharField(
        max_length=80,
        blank=True,
        help_text='HOD / faculty / admin as per LJIET system',
    )
    current_hod_name = models.CharField(max_length=30, blank=True)
    specialization = models.CharField(max_length=200, blank=True)
    research_paper_publication = models.CharField(
        max_length=300,
        blank=True,
        help_text='Legacy summary of research papers (auto-filled from research_papers).',
    )
    research_papers = models.JSONField(
        default=list,
        blank=True,
        help_text=(
            'List of research papers: '
            '[{title, journal, issn_isbn, publication_link, year, h_index, i_index}, ...]'
        ),
    )
    phd_guidance = models.CharField(max_length=50, blank=True)
    faculty_receiving_phd = models.CharField(max_length=50, blank=True)
    profile_photo = models.ImageField(
        upload_to='faculty_profile_photos/',
        blank=True,
        null=True,
        help_text='Passport-style faculty photo (max 200 KB on upload).',
    )
    user = models.OneToOneField(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='faculty_profile'
    )
    portal_canonical = models.ForeignKey(
        'self',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='portal_duplicate_rows',
        help_text='If set, this row is a duplicate person; timetable/attendance for this row is shown when the linked faculty (with login) uses the portal. Set on the non-login row only.',
    )

    class Meta:
        ordering = ['full_name']
        verbose_name_plural = 'Faculties'

    def __str__(self):
        return f"{self.full_name} ({self.short_name})"


class FacultyBirthdayWish(models.Model):
    """Birthday / work-anniversary message from HOD/admin/peer to a faculty member."""

    WISH_KIND_BIRTHDAY = 'birthday'
    WISH_KIND_ANNIVERSARY = 'anniversary'
    WISH_KIND_CHOICES = (
        (WISH_KIND_BIRTHDAY, 'Birthday'),
        (WISH_KIND_ANNIVERSARY, 'Work anniversary'),
    )

    recipient = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='birthday_wishes_received',
    )
    sender_user = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='birthday_wishes_sent',
    )
    sender_name = models.CharField(max_length=200, blank=True)
    wish_kind = models.CharField(
        max_length=20,
        choices=WISH_KIND_CHOICES,
        default=WISH_KIND_BIRTHDAY,
        db_index=True,
    )
    message = models.TextField(max_length=1000)
    is_read = models.BooleanField(default=False)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']
        indexes = [
            models.Index(fields=['recipient', '-created_at']),
            models.Index(fields=['recipient', 'is_read']),
        ]

    def __str__(self):
        return f'{self.wish_kind} wish to {self.recipient_id} from {self.sender_name or self.sender_user_id}'


class FacultyPortalReview(models.Model):
    """Faculty star rating + written review of the attendance portal (super admin inbox)."""

    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='portal_reviews',
    )
    department = models.ForeignKey(
        'Department',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='faculty_portal_reviews',
    )
    website_rating = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text='1–5 star rating for the portal',
    )
    website_review = models.TextField(blank=True, help_text='Written review of the website / portal')
    developer_review = models.TextField(
        blank=True,
        default='',
        help_text='Legacy field; no longer collected in the portal UI',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']
        verbose_name = 'Faculty portal review'
        verbose_name_plural = 'Faculty portal reviews'

    def __str__(self):
        return f'Review by {self.faculty} @ {self.created_at:%Y-%m-%d %H:%M}'


class FacultyPortalSuggestion(models.Model):
    """Faculty suggestion for portal improvements (super admin inbox)."""

    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='portal_suggestions',
    )
    department = models.ForeignKey(
        'Department',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='faculty_portal_suggestions',
    )
    suggestion_text = models.TextField()
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']
        verbose_name = 'Faculty portal suggestion'
        verbose_name_plural = 'Faculty portal suggestions'

    def __str__(self):
        return f'Suggestion by {self.faculty} @ {self.created_at:%Y-%m-%d %H:%M}'


class FacultyDepartmentMembership(models.Model):
    """Links one faculty account to additional departments (same person, e.g. SY_3 + SY_4). Primary row remains Faculty.department."""

    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='department_memberships',
    )
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='faculty_memberships',
    )

    class Meta:
        constraints = [
            models.UniqueConstraint(fields=['faculty', 'department'], name='uniq_faculty_department_membership'),
        ]
        verbose_name = 'Faculty department membership'
        verbose_name_plural = 'Faculty department memberships'

    def __str__(self):
        return f'{self.faculty.short_name} → {self.department.name}'


class Student(models.Model):
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    roll_no = models.CharField(max_length=30)
    branch = models.CharField(
        max_length=80,
        blank=True,
        help_text='Engineering branch code (e.g. CE, IT); can be filled from marksheet upload.',
    )
    enrollment_no = models.CharField(max_length=50, blank=True)
    merit_number = models.CharField(
        max_length=64,
        blank=True,
        db_index=True,
        help_text='ACPC / admission merit no.; used to prefill SIF from admission drafts when CSV matches.',
    )
    name = models.CharField(max_length=200)
    email = models.EmailField(blank=True)
    student_phone_number = models.CharField(max_length=20, blank=True)
    parents_contact_number = models.CharField(max_length=20, blank=True)
    mentor = models.ForeignKey(
        Faculty, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='mentorship_students'
    )
    user = models.OneToOneField(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='student_profile'
    )
    login_password = models.CharField(
        max_length=20,
        blank=True,
        default='',
        help_text='Last generated/reset student login PIN (4 digits). Shown to mentor/admin in their scope.',
    )

    class Meta:
        ordering = ['batch', 'roll_no']
        unique_together = ('department', 'batch', 'roll_no')

    def __str__(self):
        return f"{self.roll_no} - {self.name}"


class AdmissionSifDraft(models.Model):
    """
    Pre-enrollment SIF data (first workbook pages only), keyed by merit number per intake.
    When students are uploaded via CSV with a matching merit number, payloads copy to StudentSifRecord.
    Department and semester are optional (legacy rows may still set them for stricter CSV matching).
    """

    admission_year = models.ForeignKey(
        AdmissionYear,
        on_delete=models.CASCADE,
        related_name='admission_sif_drafts',
        help_text='Admission intake this draft belongs to (same as the logged-in admission user when created).',
    )
    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='admission_sif_drafts',
    )
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='admission_sif_drafts',
        help_text='Optional. If set, CSV prefill matches this department and semester; otherwise merit only.',
    )
    merit_number = models.CharField(max_length=64, db_index=True)
    student_name = models.CharField(max_length=200)
    faculty_name = models.CharField(
        max_length=200,
        blank=True,
        default='',
        help_text='Faculty/mentor name captured at draft creation for approval trace.',
    )
    payloads = models.JSONField(default=dict, blank=True)
    created_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='admission_sif_drafts_created',
    )
    linked_student = models.ForeignKey(
        'Student',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='admission_sif_draft_source',
    )
    is_approved = models.BooleanField(
        default=False,
        db_index=True,
        help_text='When on, draft moves to password-protected history for admission sub-users.',
    )
    approved_at = models.DateTimeField(null=True, blank=True)
    approved_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='admission_sif_drafts_approved',
    )
    is_active = models.BooleanField(
        default=True,
        db_index=True,
        help_text=(
            'Approved drafts: when off, excluded from Download Excel and '
            'Extra information Excel. Pending drafts are always included until approved.'
        ),
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-updated_at']
        constraints = [
            models.UniqueConstraint(
                fields=['admission_year', 'merit_number'],
                name='uniq_admission_sif_draft_year_merit',
            ),
        ]
        verbose_name = 'Admission SIF draft'
        verbose_name_plural = 'Admission SIF drafts'

    def __str__(self):
        dept = self.department.name if self.department_id else '—'
        return f'{self.student_name} · merit {self.merit_number} · {dept}'


class RiskStudentMentorLog(models.Model):
    """Faculty follow-up for at-risk mentees; shown on admin Risk students Excel export."""

    KIND_ATTENDANCE_WEEK = 'attendance_week'
    KIND_ATTENDANCE_DAILY = 'attendance_daily'
    KIND_MARKS_SUBJECT = 'marks_subject'
    KIND_INTRODUCTION_CALL = 'introduction_call'
    PHASE_INTRODUCTION_CALL = 'INTRO'
    KIND_CHOICES = (
        (KIND_ATTENDANCE_WEEK, 'Attendance week'),
        (KIND_MARKS_SUBJECT, 'Marks subject'),
        (KIND_INTRODUCTION_CALL, 'Mentorship introduction call'),
    )
    CONTACT_FATHER = 'Father'
    CONTACT_MOTHER = 'Mother'
    CONTACT_OTHER = 'Other'
    CONTACT_CHOICES = (
        (CONTACT_FATHER, 'Father'),
        (CONTACT_MOTHER, 'Mother'),
        (CONTACT_OTHER, 'Other'),
    )

    student = models.ForeignKey(Student, on_delete=models.CASCADE, related_name='risk_mentor_logs')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='risk_mentor_logs')
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='risk_mentor_logs_saved')
    kind = models.CharField(max_length=20, choices=KIND_CHOICES)
    phase = models.CharField(
        max_length=8,
        help_text='T1–T4 for attendance/marks rows; use INTRO for mentorship introduction call.',
    )
    week_index = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text='0-based week within phase; attendance rows only.',
    )
    subject_name = models.CharField(max_length=200, blank=True, help_text='Marks rows only: failed subject name.')
    contact_person = models.CharField(max_length=20, choices=CONTACT_CHOICES, default=CONTACT_FATHER)
    call_date = models.DateField(null=True, blank=True)
    call_time = models.TimeField(null=True, blank=True)
    duration_minutes = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text='Call duration minutes part (introduction call and daily risky rows).',
    )
    duration_seconds = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text='Call duration seconds part (0–59); daily risky rows.',
    )
    remarks = models.TextField(
        blank=True,
        help_text='General remarks (attendance week / marks); daily rows use faculty_remarks and parent_remarks.',
    )
    faculty_remarks = models.TextField(
        blank=True,
        help_text='Faculty notes (daily risky parent-call logs).',
    )
    parent_remarks = models.TextField(
        blank=True,
        help_text='Parent/guardian notes (daily risky parent-call logs).',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-updated_at']
        constraints = [
            models.UniqueConstraint(
                fields=['student', 'kind', 'phase', 'week_index'],
                condition=models.Q(kind='attendance_week'),
                name='uniq_risk_mentor_log_attendance',
            ),
            models.UniqueConstraint(
                fields=['student', 'kind', 'phase', 'subject_name'],
                condition=models.Q(kind='attendance_daily'),
                name='uniq_risk_mentor_log_attendance_daily',
            ),
            models.UniqueConstraint(
                fields=['student', 'kind', 'phase', 'subject_name'],
                condition=models.Q(kind='marks_subject'),
                name='uniq_risk_mentor_log_marks',
            ),
            models.UniqueConstraint(
                fields=['student', 'kind', 'phase'],
                condition=models.Q(kind='introduction_call'),
                name='uniq_risk_mentor_log_intro',
            ),
        ]
        verbose_name = 'Risk student mentor log'
        verbose_name_plural = 'Risk student mentor logs'

    def __str__(self):
        return f'{self.student.roll_no} {self.kind} {self.phase}'


class ScheduleSlot(models.Model):
    """One lecture slot: faculty teaches subject to batch on a weekday at a time.
    effective_from: when this schedule version applies. Past dates use the version valid on that date."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE)
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    day = models.CharField(max_length=20)  # Monday, Tuesday, ...
    time_slot = models.CharField(max_length=50)  # e.g. 08:45-09:45, Lec 1
    effective_from = models.DateField(
        default=date(2000, 1, 1),
        help_text='Date from which this slot applies. Original schedule uses 2000-01-01.'
    )

    class Meta:
        ordering = ['day', 'time_slot']
        unique_together = ('department', 'batch', 'day', 'time_slot', 'effective_from')

    def __str__(self):
        return f"{self.batch.name} {self.day} {self.time_slot} - {self.subject.name} ({self.faculty.short_name})"


class TermPhase(models.Model):
    """T1, T2, T3, T4 date ranges per department."""
    department = models.OneToOneField(Department, on_delete=models.CASCADE)
    t1_start = models.DateField(null=True, blank=True)
    t1_end = models.DateField(null=True, blank=True)
    t2_start = models.DateField(null=True, blank=True)
    t2_end = models.DateField(null=True, blank=True)
    t3_start = models.DateField(null=True, blank=True)
    t3_end = models.DateField(null=True, blank=True)
    t4_start = models.DateField(null=True, blank=True)
    t4_end = models.DateField(null=True, blank=True)

    def __str__(self):
        return f"Term phases for {self.department.name}"


class PhaseHoliday(models.Model):
    """Holiday dates within a term phase. Excluded from lecture days, attendance, and all reports."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    phase = models.CharField(max_length=10)  # T1, T2, T3, T4
    date = models.DateField()

    class Meta:
        ordering = ['phase', 'date']
        unique_together = ('department', 'phase', 'date')

    def __str__(self):
        return f"{self.department.name} {self.phase} {self.date}"


class FacultyAttendance(models.Model):
    """One record per faculty per date per batch per lecture slot - absent roll numbers."""
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE)
    date = models.DateField()
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    lecture_slot = models.CharField(max_length=50)  # same as ScheduleSlot.time_slot or "Lec 1"
    absent_roll_numbers = models.TextField(blank=True)  # comma-separated
    absent_reasons = models.TextField(blank=True)  # JSON: {"176":"washroom","177":"general"} default general
    merged_companion_batch = models.ForeignKey(
        Batch,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='+',
        help_text='Optional: companion batch when this row stores merged-lecture companion absences.',
    )
    merged_companion_absent_roll_numbers = models.TextField(
        blank=True,
        default='',
        help_text='Comma-separated absent rolls for merged companion batch (if used).',
    )
    merged_companion_absent_reasons = models.TextField(
        blank=True,
        default='',
        help_text='JSON absent reasons for merged companion batch (if used).',
    )
    remarks = models.CharField(max_length=200, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-date', 'batch', 'lecture_slot']
        unique_together = ('faculty', 'date', 'batch', 'lecture_slot')

    def __str__(self):
        return f"{self.faculty.short_name} {self.date} {self.batch.name} {self.lecture_slot}"


class FacultyCombineDrCache(models.Model):
    """Denormalized DR weekly-combine unit: one row when attendance is saved and matches DR faculty+subject for that slot."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='combine_dr_cache_rows')
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='combine_dr_cache_rows')
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE)
    date = models.DateField()
    lecture_slot = models.CharField(max_length=50)
    effective_load = models.FloatField(
        default=0.75,
        help_text='Cached DR effective load. Extra lectures: ≤23 present→0.5 (ELAB); 24–48→0.75 (ETL); >48→1 (ELEC); regular slots usually 0.75 or rule-based.',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        unique_together = ('faculty', 'date', 'batch', 'lecture_slot')
        indexes = [
            models.Index(fields=['department', 'faculty', 'date']),
        ]
        verbose_name = 'Faculty DR combine cache row'
        verbose_name_plural = 'Faculty DR combine cache rows'

    def __str__(self):
        return f'{self.faculty.short_name} {self.date} {self.batch.name} {self.lecture_slot}'


class AttendanceNotificationLog(models.Model):
    """Track when low-attendance emails were sent to students to avoid spam."""
    student = models.ForeignKey(Student, on_delete=models.CASCADE)
    notification_type = models.CharField(max_length=30, default='low_attendance')
    sent_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-sent_at']

    def __str__(self):
        return f"{self.student.roll_no} {self.notification_type} @ {self.sent_at}"


class AttendanceLockSetting(models.Model):
    """Per department: after this time (IST) each day, faculty of this department cannot edit attendance. Manual attendance is not time-locked."""
    department = models.OneToOneField(
        Department,
        on_delete=models.CASCADE,
        related_name='attendance_lock_setting',
    )
    lock_hour = models.PositiveSmallIntegerField(default=17)  # 0-23, default 5 PM
    lock_minute = models.PositiveSmallIntegerField(default=0)  # 0-59
    enabled = models.BooleanField(default=False)

    class Meta:
        verbose_name = 'Attendance lock time'
        verbose_name_plural = 'Attendance lock times'

    def __str__(self):
        try:
            tag = self.department.name
        except Exception:
            tag = '—'
        if not self.enabled:
            return f'{tag}: lock disabled'
        return f'{tag}: {self.lock_hour:02d}:{self.lock_minute:02d} IST'


class HODWeekLock(models.Model):
    """Per-department week lock (set by HOD or super admin for the selected dept). When locked, departmental admins cannot edit manual attendance for dates in that week; faculty time lock is unchanged."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    phase = models.CharField(max_length=10)  # T1, T2, T3, T4
    week_index = models.PositiveSmallIntegerField()  # 0-based week index within phase
    locked_at = models.DateTimeField(auto_now=True)

    class Meta:
        unique_together = ('department', 'phase', 'week_index')
        verbose_name = 'HOD week lock'
        verbose_name_plural = 'HOD week locks'
        ordering = ['department', 'phase', 'week_index']

    def __str__(self):
        return f'{self.department.name} {self.phase} Week {self.week_index + 1}'


class LectureCancellation(models.Model):
    """Lecture cancelled on this date. Excluded from lecture counts and all attendance records."""
    date = models.DateField()
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    time_slot = models.CharField(max_length=50)  # same as ScheduleSlot.time_slot

    class Meta:
        ordering = ['-date', 'batch', 'time_slot']
        unique_together = ('date', 'batch', 'time_slot')
        indexes = [
            models.Index(fields=['date', 'batch']),
        ]
        verbose_name = 'Lecture cancellation'
        verbose_name_plural = 'Lecture cancellations'

    def __str__(self):
        return f"{self.date} {self.batch.name} {self.time_slot} (cancelled)"


class LectureAdjustment(models.Model):
    """One-off override: on this date, this batch/slot was taken by new_faculty for new_subject (e.g. substitute)."""
    date = models.DateField()
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    time_slot = models.CharField(max_length=50)  # same as ScheduleSlot.time_slot
    original_faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='adjustments_original')
    original_subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='adjustments_original')
    new_faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='adjustments_new')
    new_subject = models.ForeignKey(Subject, on_delete=models.CASCADE, related_name='adjustments_new')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-date', 'batch', 'time_slot']
        unique_together = ('date', 'batch', 'time_slot')
        indexes = [
            models.Index(fields=['date', 'new_faculty']),
            models.Index(fields=['date', 'original_faculty']),
        ]

    def __str__(self):
        return f"{self.date} {self.batch.name} {self.time_slot} → {self.new_subject.name} ({self.new_faculty.short_name})"


class LectureMerge(models.Model):
    """Guest batch/slot merged into a host lecture (same period): host faculty marks both batches; guest's original slot is omitted for that faculty."""

    date = models.DateField()
    host_batch = models.ForeignKey(Batch, on_delete=models.CASCADE, related_name='lecture_merges_as_host')
    host_time_slot = models.CharField(max_length=50)
    guest_batch = models.ForeignKey(Batch, on_delete=models.CASCADE, related_name='lecture_merges_as_guest')
    guest_time_slot = models.CharField(max_length=50)
    guest_original_faculty = models.ForeignKey(
        Faculty, on_delete=models.CASCADE, related_name='lecture_merges_as_guest_faculty'
    )
    guest_original_subject = models.ForeignKey(
        Subject, on_delete=models.CASCADE, related_name='lecture_merges_as_guest_subject'
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-date', 'host_batch', 'host_time_slot']
        unique_together = [('date', 'guest_batch', 'guest_time_slot')]
        indexes = [
            models.Index(fields=['date', 'guest_batch']),
            models.Index(fields=['date', 'host_batch']),
            models.Index(fields=['date', 'guest_original_faculty']),
        ]
        verbose_name = 'Lecture merge'
        verbose_name_plural = 'Lecture merges'

    def __str__(self):
        return f"{self.date} {self.guest_batch.name} → {self.host_batch.name} {self.host_time_slot}"


class ExtraLecture(models.Model):
    """Extra lecture added on a specific date: batch, time_slot, subject, faculty, room. Reflects everywhere."""
    date = models.DateField()
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    time_slot = models.CharField(max_length=50)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE)
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE)
    room_number = models.CharField(max_length=50, blank=True)
    linked_group_id = models.UUIDField(
        null=True,
        blank=True,
        db_index=True,
        help_text='When set, this row is part of a multi-batch extra lecture; siblings share the same UUID.',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-date', 'batch', 'time_slot']
        unique_together = ('date', 'batch', 'time_slot')
        indexes = [
            models.Index(fields=['date', 'faculty']),
            models.Index(fields=['date', 'batch']),
        ]
        verbose_name = 'Extra lecture'
        verbose_name_plural = 'Extra lectures'

    def __str__(self):
        return f"{self.date} {self.batch.name} {self.time_slot} — {self.subject.name} ({self.faculty.short_name})"


class ExtraLectureRequest(models.Model):
    """Faculty proposes an extra lecture; HOD must approve before it becomes an ExtraLecture row (attendance, DR, compile)."""

    STATUS_PENDING = 'pending'
    STATUS_APPROVED = 'approved'
    STATUS_REJECTED = 'rejected'
    STATUS_CHOICES = [
        (STATUS_PENDING, 'Pending'),
        (STATUS_APPROVED, 'Approved'),
        (STATUS_REJECTED, 'Rejected'),
    ]

    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='extra_lecture_requests',
        help_text='Must match the batch’s department. Only the HOD of this department sees and approves the request.',
    )
    requested_by = models.ForeignKey(
        Faculty, on_delete=models.CASCADE, related_name='extra_lecture_requests_submitted'
    )
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='extra_lecture_requests_teaching')
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE)
    date = models.DateField()
    time_slot = models.CharField(max_length=50)
    room_number = models.CharField(max_length=50, blank=True)
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=STATUS_PENDING)
    additional_batch_ids = models.JSONField(
        blank=True,
        default=list,
        help_text='Other batch PKs in this request (primary batch is batch_id); sorted ascending by id at save.',
    )
    linked_group_id = models.UUIDField(
        null=True,
        blank=True,
        help_text='Set when approved; matches ExtraLecture.linked_group_id for all batches in this request.',
    )
    extra_lecture = models.OneToOneField(
        ExtraLecture,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='faculty_request',
    )
    created_at = models.DateTimeField(auto_now_add=True)
    reviewed_at = models.DateTimeField(null=True, blank=True)
    reviewed_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='extra_lecture_requests_reviewed'
    )
    review_notes = models.CharField(max_length=500, blank=True)

    class Meta:
        ordering = ['-created_at', '-pk']
        verbose_name = 'Extra lecture request'
        verbose_name_plural = 'Extra lecture requests'

    def __str__(self):
        return f"{self.date} {self.batch.name} {self.time_slot} ({self.status})"

    def all_batch_ids_ordered(self):
        """Primary batch first, then other batches ascending by id."""
        primary = self.batch_id
        others = sorted(x for x in set(self.additional_batch_ids or []) if x and x != primary)
        return [primary] + others

    def batches_display_label(self):
        """Human-readable batch names for tables (e.g. A5 + A6)."""
        ids = self.all_batch_ids_ordered()
        if not ids:
            return ''
        names = dict(Batch.objects.filter(pk__in=ids).values_list('id', 'name'))
        parts = [names[i] for i in ids if i in names]
        return ' + '.join(parts) if parts else ''


class FacultyDoubtSession(models.Model):
    """Legacy: direct logged session (pre–request workflow). Prefer FacultyDoubtRequest for new data."""
    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='doubt_sessions')
    date = models.DateField()
    batch = models.ForeignKey(Batch, on_delete=models.CASCADE)
    student = models.ForeignKey(Student, on_delete=models.CASCADE)
    start_time = models.TimeField()
    end_time = models.TimeField()
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-date', '-start_time', '-pk']
        verbose_name = 'Doubt solving session'
        verbose_name_plural = 'Doubt solving sessions'

    def duration_minutes(self):
        from datetime import datetime, timedelta
        d = self.date
        a = datetime.combine(d, self.start_time)
        b = datetime.combine(d, self.end_time)
        if b <= a:
            b += timedelta(days=1)
        return (b - a).total_seconds() / 60.0

    def duration_hours(self):
        return round(self.duration_minutes() / 60.0, 2)

    def __str__(self):
        return f"{self.faculty.short_name} {self.date} {self.student.roll_no}"


class FacultyDoubtRequest(models.Model):
    """Faculty submits multi-student doubt session; HOD must accept before it counts as DS hours."""
    STATUS_PENDING = 'pending'
    STATUS_ACCEPTED = 'accepted'
    STATUS_REJECTED = 'rejected'
    STATUS_CHOICES = [
        (STATUS_PENDING, 'Pending'),
        (STATUS_ACCEPTED, 'Accepted'),
        (STATUS_REJECTED, 'Rejected'),
    ]

    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='doubt_requests')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='doubt_requests')
    batch = models.ForeignKey(
        Batch, on_delete=models.CASCADE, null=True, blank=True,
        help_text='Deprecated: use batches. Kept for older rows.',
    )
    batches = models.ManyToManyField(Batch, related_name='faculty_doubt_requests', blank=True)
    date = models.DateField()
    start_time = models.TimeField()
    end_time = models.TimeField()
    location = models.CharField(
        max_length=255,
        blank=True,
        help_text='Where the doubt session takes place (room, lab, online link, etc.).',
    )
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=STATUS_PENDING)
    created_at = models.DateTimeField(auto_now_add=True)
    reviewed_at = models.DateTimeField(null=True, blank=True)
    reviewed_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='doubt_requests_reviewed'
    )
    review_notes = models.CharField(max_length=500, blank=True)

    class Meta:
        ordering = ['-date', '-start_time', '-pk']
        verbose_name = 'Doubt solving request'
        verbose_name_plural = 'Doubt solving requests'

    def duration_minutes(self):
        from datetime import datetime, timedelta
        d = self.date
        a = datetime.combine(d, self.start_time)
        b = datetime.combine(d, self.end_time)
        if b <= a:
            b += timedelta(days=1)
        return (b - a).total_seconds() / 60.0

    def nominal_ds_hours(self):
        """Effective DS hours: 1 clock hour = 0.5 effective h (e.g. 60 min clock → 0.5 h)."""
        return self.duration_minutes() / 120.0

    def duration_hours(self):
        """Rounded effective DS hours for display (use nominal_ds_hours() in sums)."""
        return round(self.nominal_ds_hours(), 2)

    def batches_label(self):
        names = sorted(self.batches.values_list('name', flat=True))
        if names:
            return ', '.join(names)
        if self.batch_id:
            return self.batch.name
        return '—'

    def __str__(self):
        return f"{self.faculty.short_name} {self.date} ({self.status})"


class FacultyDoubtRequestStudent(models.Model):
    request = models.ForeignKey(
        FacultyDoubtRequest, on_delete=models.CASCADE, related_name='student_lines'
    )
    student = models.ForeignKey(Student, on_delete=models.CASCADE)

    class Meta:
        unique_together = ('request', 'student')
        ordering = ['student__roll_no']
        verbose_name = 'Doubt request student'
        verbose_name_plural = 'Doubt request students'


class FacultyProjectRequest(models.Model):
    """Faculty submits multi-student project-solving session; HOD must accept before it counts as project hours."""
    STATUS_PENDING = 'pending'
    STATUS_ACCEPTED = 'accepted'
    STATUS_REJECTED = 'rejected'
    STATUS_CHOICES = [
        (STATUS_PENDING, 'Pending'),
        (STATUS_ACCEPTED, 'Accepted'),
        (STATUS_REJECTED, 'Rejected'),
    ]

    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='project_requests')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='project_requests')
    batch = models.ForeignKey(
        Batch, on_delete=models.CASCADE, null=True, blank=True,
        help_text='Deprecated: use batches. Kept for older rows.',
    )
    batches = models.ManyToManyField(Batch, related_name='faculty_project_requests', blank=True)
    date = models.DateField()
    start_time = models.TimeField()
    end_time = models.TimeField()
    location = models.CharField(
        max_length=255,
        blank=True,
        help_text='Where the project session takes place (room, lab, online link, etc.).',
    )
    question_asked_by_students = models.TextField(
        blank=True,
        help_text='Main question/problem asked by students for this project-solving session.',
    )
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=STATUS_PENDING)
    created_at = models.DateTimeField(auto_now_add=True)
    reviewed_at = models.DateTimeField(null=True, blank=True)
    reviewed_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='project_requests_reviewed'
    )
    review_notes = models.CharField(max_length=500, blank=True)

    class Meta:
        ordering = ['-date', '-start_time', '-pk']
        verbose_name = 'Project solving request'
        verbose_name_plural = 'Project solving requests'

    def duration_minutes(self):
        from datetime import datetime, timedelta
        d = self.date
        a = datetime.combine(d, self.start_time)
        b = datetime.combine(d, self.end_time)
        if b <= a:
            b += timedelta(days=1)
        return (b - a).total_seconds() / 60.0

    def nominal_project_hours(self):
        """Effective project hours: 1 clock hour = 1.0 effective h."""
        return self.duration_minutes() / 60.0

    def duration_hours(self):
        """Rounded effective project hours for display (use nominal_project_hours() in sums)."""
        return round(self.nominal_project_hours(), 2)

    def batches_label(self):
        names = sorted(self.batches.values_list('name', flat=True))
        if names:
            return ', '.join(names)
        if self.batch_id:
            return self.batch.name
        return '—'

    def __str__(self):
        return f"{self.faculty.short_name} {self.date} ({self.status})"


class FacultyProjectRequestStudent(models.Model):
    request = models.ForeignKey(
        FacultyProjectRequest, on_delete=models.CASCADE, related_name='student_lines'
    )
    student = models.ForeignKey(Student, on_delete=models.CASCADE)

    class Meta:
        unique_together = ('request', 'student')
        ordering = ['student__roll_no']
        verbose_name = 'Project request student'
        verbose_name_plural = 'Project request students'


class ExamPhase(models.Model):
    """Exam phase (T1, T2, T3, SEE) per department."""
    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    name = models.CharField(max_length=50)  # T1, T2, T3, SEE
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        # Logical display order (T1… then SEE) is applied in views/exports via core.exam_phase_order.
        ordering = ['department', 'name']
        unique_together = ('department', 'name')
        verbose_name = 'Exam phase'
        verbose_name_plural = 'Exam phases'

    def __str__(self):
        return f"{self.name} ({self.department.name})"


class ExamPhaseSubject(models.Model):
    """Subjects included in an exam phase."""
    exam_phase = models.ForeignKey(ExamPhase, on_delete=models.CASCADE)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE)

    class Meta:
        ordering = ['exam_phase', 'subject']
        unique_together = ('exam_phase', 'subject')
        verbose_name = 'Exam phase subject'
        verbose_name_plural = 'Exam phase subjects'

    def __str__(self):
        return f"{self.exam_phase.name} — {self.subject.name}"


class StudentMark(models.Model):
    """Marks for a student in a phase for a subject."""
    student = models.ForeignKey(Student, on_delete=models.CASCADE)
    exam_phase = models.ForeignKey(ExamPhase, on_delete=models.CASCADE)
    subject = models.ForeignKey(Subject, on_delete=models.CASCADE)
    marks_obtained = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)
    marks_status = models.CharField(
        max_length=8,
        blank=True,
        default='',
        help_text='Non-numeric marksheet codes such as AB (absent) or UFM (unfair means).',
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['exam_phase', 'subject', 'student']
        unique_together = ('student', 'exam_phase', 'subject')
        verbose_name = 'Student mark'
        verbose_name_plural = 'Student marks'

    def __str__(self):
        if (self.marks_status or '').strip():
            shown = (self.marks_status or '').strip().upper()
        else:
            shown = self.marks_obtained
        return f"{self.student.roll_no} {self.exam_phase.name} {self.subject.name}: {shown}"


class DepartmentExamProfile(models.Model):
    """Links exam coordinators to an attendance Department. Parent = SY/FY/TY lead; children = SY_1, SY_2, …"""
    user = models.ForeignKey(User, on_delete=models.CASCADE, related_name='department_exam_profiles')
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='exam_coordinator_profiles',
        null=True,
        blank=True,
        help_text='Set by the coordinator on first login (not by exam section). Required before phases or sub-units.',
    )
    parent = models.ForeignKey(
        'self',
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='children',
        help_text='Null for parent coordinator; set to the SY (parent) profile for SY_1-style accounts.',
    )
    subunit_code = models.CharField(
        max_length=40,
        blank=True,
        help_text='For child accounts only, e.g. SY_1 (must match values in uploaded supervision sheets).',
    )
    invited_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='exam_profiles_invited',
        help_text='If set, this coordinator login was created by a hub account (examsy-style).',
    )
    is_hub_coordinator = models.BooleanField(
        default=False,
        help_text='If true, no single linked department: manage delegates, sub-units, and institute-wide supervision phases.',
    )
    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='exam_profiles',
        help_text='Academic period for this login; hub accounts set explicitly, others usually match linked department.',
    )

    class Meta:
        verbose_name = 'Department exam profile'
        verbose_name_plural = 'Department exam profiles'
        constraints = [
            models.UniqueConstraint(
                fields=['user', 'institute_semester'],
                name='uniq_dept_exam_parent_user_semester',
                condition=models.Q(parent__isnull=True),
            ),
            models.UniqueConstraint(
                fields=['parent', 'subunit_code', 'institute_semester'],
                name='uniq_exam_subunit_per_parent',
                condition=models.Q(parent__isnull=False),
            ),
        ]

    def __str__(self):
        dept_label = self.department.name if self.department_id else '—'
        if self.parent_id:
            return f"{self.user.username} → {dept_label} ({self.subunit_code})"
        return f"{self.user.username} → {dept_label} (parent)"


class ExamAttendanceSheetConfig(models.Model):
    """Sub-unit exam attendance setup and optional template."""

    profile = models.OneToOneField(
        DepartmentExamProfile,
        on_delete=models.CASCADE,
        related_name='attendance_sheet_config',
    )
    total_blocks = models.PositiveSmallIntegerField(default=1)
    exam_name = models.CharField(max_length=120, blank=True, default='')
    exam_option = models.CharField(max_length=120, blank=True, default='')
    exam_date = models.DateField(null=True, blank=True)
    exam_timing = models.CharField(max_length=120, blank=True, default='')
    semester_label = models.CharField(max_length=80, blank=True, default='')
    template_file = models.FileField(
        upload_to='exam_attendance_templates/',
        blank=True,
        null=True,
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = 'Exam attendance sheet config'
        verbose_name_plural = 'Exam attendance sheet configs'

    def __str__(self):
        sub = (self.profile.subunit_code or '').strip() or 'sub-unit'
        sem = self.profile.institute_semester.label if self.profile.institute_semester_id else 'semester'
        return f'{sub} attendance setup ({sem})'


class ExamAttendanceBlock(models.Model):
    """Room and student count mapping for one generated block."""

    config = models.ForeignKey(
        ExamAttendanceSheetConfig,
        on_delete=models.CASCADE,
        related_name='blocks',
    )
    block_no = models.PositiveSmallIntegerField()
    room_no = models.CharField(max_length=60, blank=True, default='')
    student_count = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['block_no']
        constraints = [
            models.UniqueConstraint(
                fields=['config', 'block_no'],
                name='uniq_exam_attendance_block_per_config',
            ),
        ]
        verbose_name = 'Exam attendance block'
        verbose_name_plural = 'Exam attendance blocks'

    def __str__(self):
        return f'{self.config_id} block {self.block_no}'


class ExamAttendanceBranchRank(models.Model):
    """Branch sorting order for attendance block allocation."""

    config = models.ForeignKey(
        ExamAttendanceSheetConfig,
        on_delete=models.CASCADE,
        related_name='branch_ranks',
    )
    branch_name = models.CharField(max_length=80)
    sort_rank = models.PositiveSmallIntegerField(default=1)

    class Meta:
        ordering = ['sort_rank', 'branch_name']
        constraints = [
            models.UniqueConstraint(
                fields=['config', 'branch_name'],
                name='uniq_exam_attendance_branch_rank_per_config',
            ),
        ]
        verbose_name = 'Exam attendance branch rank'
        verbose_name_plural = 'Exam attendance branch ranks'

    def __str__(self):
        return f'{self.branch_name} ({self.sort_rank})'


class ExamAttendanceSubject(models.Model):
    """Subject master used by sub-unit attendance-sheet generation."""

    profile = models.ForeignKey(
        DepartmentExamProfile,
        on_delete=models.CASCADE,
        related_name='attendance_subjects',
    )
    subject_code = models.CharField(max_length=40)
    subject_name = models.CharField(max_length=200, blank=True, default='')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['subject_code', 'subject_name']
        constraints = [
            models.UniqueConstraint(
                fields=['profile', 'subject_code'],
                name='uniq_exam_attendance_subject_code_per_profile',
            ),
        ]
        verbose_name = 'Exam attendance subject'
        verbose_name_plural = 'Exam attendance subjects'

    def __str__(self):
        name = self.subject_name.strip()
        return f'{self.subject_code} - {name}' if name else self.subject_code


class SupervisionExamPhase(models.Model):
    """Supervision phase: either per-department or hub-wide (hub_coordinator set, department null)."""
    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='supervision_phases',
    )
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='supervision_phases',
        null=True,
        blank=True,
    )
    hub_coordinator = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='hub_supervision_phases',
        help_text='If set, phase is institute-wide; faculty rows match across all departments.',
    )
    name = models.CharField(max_length=50)
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='supervision_phases_created')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']
        constraints = [
            models.UniqueConstraint(
                fields=['department', 'name'],
                condition=models.Q(department__isnull=False),
                name='uniq_supervision_phase_per_dept_name',
            ),
            models.UniqueConstraint(
                fields=['hub_coordinator', 'name', 'institute_semester'],
                condition=models.Q(hub_coordinator__isnull=False, department__isnull=True),
                name='uniq_supervision_phase_per_hub_name',
            ),
        ]
        verbose_name = 'Supervision exam phase'
        verbose_name_plural = 'Supervision exam phases'

    def __str__(self):
        if self.department_id:
            return f'{self.name} ({self.department.name})'
        if self.hub_coordinator_id:
            return f'{self.name} (hub: {self.hub_coordinator.username})'
        return self.name


class SupervisionDuty(models.Model):
    """One supervision slot for a faculty member (from uploaded combined sheet)."""
    OPEN = 'open'
    COMPLETED = 'completed'
    COMPLETION_CHOICES = [
        (OPEN, 'Open'),
        (COMPLETED, 'Completed'),
    ]

    phase = models.ForeignKey(SupervisionExamPhase, on_delete=models.CASCADE, related_name='duties')
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='supervision_duties',
    )
    original_faculty = models.ForeignKey(
        Faculty,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='supervision_duties_as_original',
        help_text='Sheet assignee; unchanged when duty is marked proxy to someone else.',
    )
    is_proxy = models.BooleanField(
        default=False,
        help_text='True if a sub-unit coordinator reassigned this duty to another faculty.',
    )
    completion_status = models.CharField(
        max_length=20,
        choices=COMPLETION_CHOICES,
        default=OPEN,
    )
    block_no = models.CharField(max_length=40, blank=True)
    room_no = models.CharField(max_length=40, blank=True)
    completed_at = models.DateTimeField(null=True, blank=True)
    faculty_name_raw = models.CharField(max_length=250, blank=True)
    faculty_short_raw = models.CharField(max_length=40, blank=True)
    supervision_date = models.DateField()
    time_slot = models.CharField(max_length=120, blank=True)
    subject_name = models.CharField(max_length=200, blank=True)
    division_code = models.CharField(
        max_length=40,
        blank=True,
        help_text='Stream/classroom assignment from sheet (e.g. SY_1).',
    )

    class Meta:
        ordering = ['supervision_date', 'time_slot', 'faculty__full_name']
        verbose_name = 'Supervision duty'
        verbose_name_plural = 'Supervision duties'

    def __str__(self):
        who = self.faculty.full_name if self.faculty_id else (self.faculty_name_raw or '?')
        return f"{who} {self.supervision_date} {self.phase.name}"


class PaperCheckingPhase(models.Model):
    """Evaluation / paper checking round: institute (exam section), hub, or single department."""
    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='paper_checking_phases',
        null=True,
        blank=True,
        help_text='Empty for exam-section (institute) phases — shared across all academic semesters. '
        'Required for department / hub phases.',
    )
    institute_scope = models.BooleanField(
        default=False,
        help_text='If true, managed by exam section; faculty matched across all departments.',
    )
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='paper_checking_phases',
        null=True,
        blank=True,
    )
    hub_coordinator = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='hub_paper_checking_phases',
    )
    name = models.CharField(max_length=80)
    created_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='paper_checking_phases_created'
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']
        constraints = [
            models.UniqueConstraint(
                fields=['department', 'name'],
                condition=models.Q(department__isnull=False, institute_scope=False),
                name='uniq_paper_check_phase_dept_name',
            ),
            models.UniqueConstraint(
                fields=['hub_coordinator', 'name', 'institute_semester'],
                condition=models.Q(hub_coordinator__isnull=False, institute_scope=False),
                name='uniq_paper_check_phase_hub_name',
            ),
            models.UniqueConstraint(
                fields=['name'],
                condition=models.Q(institute_scope=True),
                name='uniq_paper_check_phase_institute_name',
            ),
            models.CheckConstraint(
                check=models.Q(institute_scope=True)
                | models.Q(institute_semester__isnull=False),
                name='paper_check_phase_semester_if_dept_or_hub',
            ),
        ]
        verbose_name = 'Paper checking phase'
        verbose_name_plural = 'Paper checking phases'

    def __str__(self):
        if self.institute_scope:
            return f'{self.name} (institute)'
        if self.department_id:
            return f'{self.name} ({self.department.name})'
        if self.hub_coordinator_id:
            return f'{self.name} (hub)'
        return self.name


class PaperCheckingDuty(models.Model):
    """One evaluator row from the evaluation-duty Excel (subject + date + blocks + paper count)."""
    PRACTICAL_ONLINE = 'online'
    PRACTICAL_OFFLINE = 'offline'
    PRACTICAL_MODE_CHOICES = [
        ('', '—'),
        (PRACTICAL_ONLINE, 'Online'),
        (PRACTICAL_OFFLINE, 'Offline'),
    ]
    phase = models.ForeignKey(PaperCheckingPhase, on_delete=models.CASCADE, related_name='duties')
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='paper_checking_duties',
    )
    original_faculty = models.ForeignKey(
        Faculty,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_checking_duties_as_original',
        help_text='Sheet evaluator; unchanged when the duty is proxied to someone else.',
    )
    is_proxy = models.BooleanField(
        default=False,
        help_text='True if a sub-unit coordinator reassigned this paper-checking duty.',
    )
    faculty_name_raw = models.CharField(max_length=250, blank=True)
    evaluator_short_raw = models.CharField(max_length=40, blank=True)
    exam_date = models.DateField()
    subject_name = models.CharField(max_length=200, blank=True)
    total_students = models.PositiveIntegerField(default=0)
    deadline_date = models.DateField(
        help_text='Marks / evaluation target date (default: day after exam date).',
    )
    practical_evaluation_mode = models.CharField(
        max_length=16,
        blank=True,
        choices=PRACTICAL_MODE_CHOICES,
        help_text='Legacy field; practical credits now use online+offline rates × papers in one submission.',
    )

    class Meta:
        ordering = ['exam_date', 'subject_name', 'evaluator_short_raw']
        verbose_name = 'Paper checking duty'
        verbose_name_plural = 'Paper checking duties'

    def __str__(self):
        who = self.faculty.short_name if self.faculty_id else (self.evaluator_short_raw or '?')
        return f'{who} {self.exam_date} {self.subject_name}'


class PaperCheckingSubjectCredit(models.Model):
    """Per-phase subject: marks theory vs practical; credits come from piecewise institute rules in code."""
    phase = models.ForeignKey(
        PaperCheckingPhase,
        on_delete=models.CASCADE,
        related_name='subject_credits',
    )
    subject_name = models.CharField(max_length=200)
    is_practical = models.BooleanField(
        default=False,
        help_text='If true, use online/offline credit rates instead of theory credit.',
    )
    credit_per_paper_theory = models.DecimalField(
        max_digits=10,
        decimal_places=4,
        default=0,
        help_text='Legacy field; computation uses institute piecewise formulas (not this value).',
    )
    credit_online_per_paper = models.DecimalField(
        max_digits=10,
        decimal_places=4,
        null=True,
        blank=True,
    )
    credit_offline_per_paper = models.DecimalField(
        max_digits=10,
        decimal_places=4,
        null=True,
        blank=True,
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['subject_name']
        constraints = [
            models.UniqueConstraint(
                fields=['phase', 'subject_name'],
                name='uniq_paper_check_subject_credit_phase_subject',
            ),
        ]
        verbose_name = 'Paper checking subject credit'
        verbose_name_plural = 'Paper checking subject credits'

    def __str__(self):
        return f'{self.phase.name}: {self.subject_name}'


class PaperCheckingAllocation(models.Model):
    """Department + block range from the SY1–SY4 columns for one duty row."""
    duty = models.ForeignKey(PaperCheckingDuty, on_delete=models.CASCADE, related_name='allocations')
    department = models.ForeignKey(
        Department,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_checking_allocations',
    )
    department_code_raw = models.CharField(max_length=40)
    block_range = models.CharField(max_length=160, blank=True)

    class Meta:
        verbose_name = 'Paper checking allocation'
        verbose_name_plural = 'Paper checking allocations'

    def __str__(self):
        return f'{self.department_code_raw} {self.block_range}'


class PaperCheckingAdjustedShare(models.Model):
    """Sub-unit coordinator splits one imported duty row among faculty (sheet row + total unchanged)."""
    duty = models.ForeignKey(
        PaperCheckingDuty,
        on_delete=models.CASCADE,
        related_name='adjusted_shares',
    )
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='paper_checking_adjusted_shares',
    )
    paper_count = models.PositiveIntegerField()
    created_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_check_adjusted_shares_created',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        constraints = [
            models.UniqueConstraint(
                fields=['duty', 'faculty'],
                name='uniq_paper_check_adjusted_share_duty_faculty',
            ),
        ]
        ordering = ['duty_id', 'faculty__full_name']
        verbose_name = 'Paper checking adjusted share'
        verbose_name_plural = 'Paper checking adjusted shares'

    def __str__(self):
        return f'{self.duty_id} → {self.faculty.short_name}: {self.paper_count}'


class PaperCheckingCompletionRequest(models.Model):
    """Faculty marks paper checking done; sub-unit coordinator approves or dismisses."""
    PENDING = 'pending'
    APPROVED = 'approved'
    REJECTED = 'rejected'
    STATUS_CHOICES = [
        (PENDING, 'Pending'),
        (APPROVED, 'Approved'),
        (REJECTED, 'Dismissed'),
    ]

    duty = models.ForeignKey(
        PaperCheckingDuty,
        on_delete=models.CASCADE,
        related_name='completion_requests',
    )
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='paper_checking_completion_requests',
    )
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=PENDING)
    submitted_at = models.DateTimeField(auto_now_add=True)
    decided_at = models.DateTimeField(null=True, blank=True)
    decided_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_checking_completion_decisions',
    )
    papers_checked = models.PositiveIntegerField(
        null=True,
        blank=True,
        help_text='Theory: papers actually evaluated (may be less than allocated if absent).',
    )
    papers_offline = models.PositiveIntegerField(
        null=True,
        blank=True,
        help_text='Practical: offline papers actually evaluated.',
    )
    papers_online = models.PositiveIntegerField(
        null=True,
        blank=True,
        help_text='Practical: online papers actually evaluated.',
    )

    class Meta:
        ordering = ['-submitted_at']
        constraints = [
            models.UniqueConstraint(
                fields=['duty', 'faculty'],
                condition=models.Q(status='pending'),
                name='uniq_pending_paper_check_completion_per_duty_faculty',
            ),
        ]
        verbose_name = 'Paper checking completion request'
        verbose_name_plural = 'Paper checking completion requests'

    def __str__(self):
        return f'{self.faculty_id} → duty {self.duty_id} ({self.status})'

    def allocated_paper_count(self) -> int:
        """Allocated papers for this faculty on the duty row."""
        duty = self.duty
        if (
            getattr(duty, '_prefetched_objects_cache', None)
            and 'adjusted_shares' in duty._prefetched_objects_cache
        ):
            for sh in duty.adjusted_shares.all():
                if sh.faculty_id == self.faculty_id:
                    return sh.paper_count
            return duty.total_students
        sh = PaperCheckingAdjustedShare.objects.filter(
            duty_id=self.duty_id, faculty_id=self.faculty_id
        ).first()
        return sh.paper_count if sh else duty.total_students

    def papers_for_faculty_display(self):
        """Submitted or allocated paper count(s) for coordinator / faculty UI."""
        from core.paper_checking_credits import subject_is_practical_for_duty

        if subject_is_practical_for_duty(self.duty):
            if self.papers_offline is not None or self.papers_online is not None:
                return f'{self.papers_offline or 0} off / {self.papers_online or 0} on'
        if self.papers_checked is not None:
            return self.papers_checked
        return self.allocated_paper_count()


class PaperSettingPhase(models.Model):
    """Paper setting duty round (separate uploads from checking)."""
    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='paper_setting_phases',
        null=True,
        blank=True,
        help_text='Empty for exam-section (institute) phases — shared across all academic semesters. '
        'Required for department / hub phases.',
    )
    institute_scope = models.BooleanField(default=False)
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='paper_setting_phases',
        null=True,
        blank=True,
    )
    hub_coordinator = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='hub_paper_setting_phases',
    )
    name = models.CharField(max_length=80)
    created_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='paper_setting_phases_created'
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']
        constraints = [
            models.UniqueConstraint(
                fields=['department', 'name'],
                condition=models.Q(department__isnull=False, institute_scope=False),
                name='uniq_paper_set_phase_dept_name',
            ),
            models.UniqueConstraint(
                fields=['hub_coordinator', 'name', 'institute_semester'],
                condition=models.Q(hub_coordinator__isnull=False, institute_scope=False),
                name='uniq_paper_set_phase_hub_name',
            ),
            models.UniqueConstraint(
                fields=['name'],
                condition=models.Q(institute_scope=True),
                name='uniq_paper_set_phase_institute_name',
            ),
            models.CheckConstraint(
                check=models.Q(institute_scope=True)
                | models.Q(institute_semester__isnull=False),
                name='paper_set_phase_semester_if_dept_or_hub',
            ),
        ]
        verbose_name = 'Paper setting phase'
        verbose_name_plural = 'Paper setting phases'

    def __str__(self):
        if self.institute_scope:
            return f'{self.name} (institute)'
        if self.department_id:
            return f'{self.name} ({self.department.name})'
        if self.hub_coordinator_id:
            return f'{self.name} (hub)'
        return self.name


class PaperSettingDuty(models.Model):
    phase = models.ForeignKey(PaperSettingPhase, on_delete=models.CASCADE, related_name='duties')
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='paper_setting_duties',
    )
    original_faculty = models.ForeignKey(
        Faculty,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_setting_duties_as_original',
        help_text='Sheet assignee; unchanged when the duty is proxied to someone else.',
    )
    is_proxy = models.BooleanField(
        default=False,
        help_text='True if a sub-unit coordinator reassigned this paper-showing / paper-setting duty.',
    )
    faculty_name_raw = models.CharField(max_length=250, blank=True)
    faculty_short_raw = models.CharField(max_length=40, blank=True)
    duty_date = models.DateField(null=True, blank=True)
    deadline_date = models.DateField(
        null=True,
        blank=True,
        help_text='Target completion date (from upload or duty date).',
    )
    subject_name = models.CharField(max_length=200, blank=True)
    notes = models.TextField(blank=True)

    class Meta:
        ordering = ['duty_date', 'subject_name', 'faculty_short_raw']
        verbose_name = 'Paper setting duty'
        verbose_name_plural = 'Paper setting duties'

    def __str__(self):
        who = self.faculty.short_name if self.faculty_id else (self.faculty_short_raw or '?')
        return f'{who} {self.subject_name}'


class PaperSettingCompletionRequest(models.Model):
    """Faculty marks paper setting done; department / sub-unit coordinator approves."""

    PENDING = 'pending'
    APPROVED = 'approved'
    REJECTED = 'rejected'
    STATUS_CHOICES = [
        (PENDING, 'Pending'),
        (APPROVED, 'Approved'),
        (REJECTED, 'Dismissed'),
    ]

    duty = models.ForeignKey(
        PaperSettingDuty,
        on_delete=models.CASCADE,
        related_name='completion_requests',
    )
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='paper_setting_completion_requests',
    )
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=PENDING)
    submitted_at = models.DateTimeField(auto_now_add=True)
    decided_at = models.DateTimeField(null=True, blank=True)
    decided_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_setting_completion_decisions',
    )

    class Meta:
        ordering = ['-submitted_at']
        constraints = [
            models.UniqueConstraint(
                fields=['duty', 'faculty'],
                condition=models.Q(status='pending'),
                name='uniq_pending_paper_set_completion_per_duty_faculty',
            ),
        ]
        verbose_name = 'Paper setting completion request'
        verbose_name_plural = 'Paper setting completion requests'

    def __str__(self):
        return f'{self.faculty_id} → paper setting duty {self.duty_id} ({self.status})'


class PaperSolutionPhase(models.Model):
    """Paper solution duty round (phase-wise faculty assignments)."""
    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='paper_solution_phases',
        null=True,
        blank=True,
        help_text='Empty for exam-section (institute) phases — shared across all academic semesters. '
        'Required for department / hub phases.',
    )
    institute_scope = models.BooleanField(default=False)
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='paper_solution_phases',
        null=True,
        blank=True,
    )
    hub_coordinator = models.ForeignKey(
        User,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='hub_paper_solution_phases',
    )
    name = models.CharField(max_length=80)
    created_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='paper_solution_phases_created'
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']
        constraints = [
            models.UniqueConstraint(
                fields=['department', 'name'],
                condition=models.Q(department__isnull=False, institute_scope=False),
                name='uniq_paper_sol_phase_dept_name',
            ),
            models.UniqueConstraint(
                fields=['hub_coordinator', 'name', 'institute_semester'],
                condition=models.Q(hub_coordinator__isnull=False, institute_scope=False),
                name='uniq_paper_sol_phase_hub_name',
            ),
            models.UniqueConstraint(
                fields=['name'],
                condition=models.Q(institute_scope=True),
                name='uniq_paper_sol_phase_institute_name',
            ),
            models.CheckConstraint(
                check=models.Q(institute_scope=True)
                | models.Q(institute_semester__isnull=False),
                name='paper_sol_phase_semester_if_dept_or_hub',
            ),
        ]
        verbose_name = 'Paper solution phase'
        verbose_name_plural = 'Paper solution phases'

    def __str__(self):
        if self.institute_scope:
            return f'{self.name} (institute)'
        if self.department_id:
            return f'{self.name} ({self.department.name})'
        if self.hub_coordinator_id:
            return f'{self.name} (hub)'
        return self.name


class PaperSolutionDuty(models.Model):
    phase = models.ForeignKey(PaperSolutionPhase, on_delete=models.CASCADE, related_name='duties')
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='paper_solution_duties',
    )
    original_faculty = models.ForeignKey(
        Faculty,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_solution_duties_as_original',
        help_text='Original assignee; unchanged when duty is proxied.',
    )
    is_proxy = models.BooleanField(
        default=False,
        help_text='True if coordinator reassigned this paper solution duty.',
    )
    faculty_name_raw = models.CharField(max_length=250, blank=True)
    faculty_short_raw = models.CharField(max_length=40, blank=True)
    duty_date = models.DateField(null=True, blank=True)
    deadline_date = models.DateField(null=True, blank=True)
    subject_name = models.CharField(max_length=200, blank=True)
    notes = models.TextField(blank=True)

    class Meta:
        ordering = ['duty_date', 'subject_name', 'faculty_short_raw']
        verbose_name = 'Paper solution duty'
        verbose_name_plural = 'Paper solution duties'

    def __str__(self):
        who = self.faculty.short_name if self.faculty_id else (self.faculty_short_raw or '?')
        return f'{who} {self.subject_name}'


class PaperSolutionCompletionRequest(models.Model):
    """Faculty marks paper solution done; coordinator approves."""

    PENDING = 'pending'
    APPROVED = 'approved'
    REJECTED = 'rejected'
    STATUS_CHOICES = [
        (PENDING, 'Pending'),
        (APPROVED, 'Approved'),
        (REJECTED, 'Dismissed'),
    ]

    duty = models.ForeignKey(
        PaperSolutionDuty,
        on_delete=models.CASCADE,
        related_name='completion_requests',
    )
    faculty = models.ForeignKey(
        Faculty,
        on_delete=models.CASCADE,
        related_name='paper_solution_completion_requests',
    )
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=PENDING)
    submitted_at = models.DateTimeField(auto_now_add=True)
    decided_at = models.DateTimeField(null=True, blank=True)
    decided_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='paper_solution_completion_decisions',
    )

    class Meta:
        ordering = ['-submitted_at']
        constraints = [
            models.UniqueConstraint(
                fields=['duty', 'faculty'],
                condition=models.Q(status='pending'),
                name='uniq_pending_paper_sol_completion_per_duty_faculty',
            ),
        ]
        verbose_name = 'Paper solution completion request'
        verbose_name_plural = 'Paper solution completion requests'

    def __str__(self):
        return f'{self.faculty_id} → paper solution duty {self.duty_id} ({self.status})'


class DepartmentExamCreditRule(models.Model):
    """Phase-wise credits. department NULL = institute default (all departments). Blank subject = bucket default."""

    TASK_PAPER_SETTING = 'paper_setting'
    TASK_PAPER_SOLUTION = 'paper_solution'
    TASK_SUPERVISION = 'supervision'
    TASK_PAPER_CHECKING = 'paper_checking'
    TASK_CHOICES = [
        (TASK_PAPER_SETTING, 'Paper setting (per approved duty)'),
        (TASK_PAPER_SOLUTION, 'Paper solution (per approved duty)'),
        (TASK_SUPERVISION, 'Supervision (per completed duty)'),
        (TASK_PAPER_CHECKING, 'Paper checking (theory fallback: credit per paper if no subject rule)'),
    ]

    BUCKET_T1_T3 = 't1_t3'
    BUCKET_SEE = 'see'
    BUCKET_REMEDIAL = 'remedial'
    BUCKET_FAST_TRACK = 'fast_track'
    BUCKET_CHOICES = [
        (BUCKET_T1_T3, 'T1–T3 / internal'),
        (BUCKET_SEE, 'T4 / SEE'),
        (BUCKET_REMEDIAL, 'Remedial'),
        (BUCKET_FAST_TRACK, 'Fast track'),
    ]

    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='exam_credit_rules',
        help_text='Empty = institute default applied to all departments (unless a department has its own rule).',
    )
    task = models.CharField(max_length=24, choices=TASK_CHOICES)
    phase_bucket = models.CharField(max_length=20, choices=BUCKET_CHOICES)
    subject_name = models.CharField(
        max_length=200,
        blank=True,
        help_text='Leave empty for department default; otherwise overrides for that subject only.',
    )
    credit = models.DecimalField(max_digits=8, decimal_places=2, default=0)
    remuneration = models.DecimalField(
        max_digits=12,
        decimal_places=2,
        default=0,
        help_text='₹ per same unit as credit (per duty for setting/supervision; per paper for checking fallback).',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['department_id', 'task', 'phase_bucket', 'subject_name']
        constraints = [
            models.UniqueConstraint(
                fields=['department', 'task', 'phase_bucket', 'subject_name'],
                condition=models.Q(department__isnull=False),
                name='uniq_dept_exam_credit_rule',
            ),
            models.UniqueConstraint(
                fields=['task', 'phase_bucket', 'subject_name'],
                condition=models.Q(department__isnull=True),
                name='uniq_institute_exam_credit_rule',
            ),
        ]
        verbose_name = 'Department exam credit rule'
        verbose_name_plural = 'Department exam credit rules'

    def __str__(self):
        subj = (self.subject_name or '').strip() or '(default)'
        who = self.department.name if self.department_id else 'All departments'
        return f'{who} {self.task} {self.phase_bucket} {subj} → {self.credit}'


class StudentSifRecord(models.Model):
    """
    Mentor-entered SIF data for a student.
    One row per student + normalized SIF section key.
    """

    student = models.ForeignKey(
        Student,
        on_delete=models.CASCADE,
        related_name='sif_records',
    )
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        related_name='student_sif_records',
    )
    section_key = models.CharField(max_length=120)
    section_label = models.CharField(max_length=255)
    payload = models.JSONField(default=dict, blank=True)
    updated_by = models.ForeignKey(
        Faculty,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='updated_sif_records',
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['student_id', 'section_label']
        unique_together = [('student', 'section_key')]
        verbose_name = 'Student SIF record'
        verbose_name_plural = 'Student SIF records'

    def __str__(self):
        return f'{self.student} · {self.section_label}'


class SifPageLock(models.Model):
    """Page-wise SIF lock. Semester-wide when department is null; department-specific otherwise."""

    institute_semester = models.ForeignKey(
        InstituteSemester,
        on_delete=models.CASCADE,
        related_name='sif_page_locks',
    )
    department = models.ForeignKey(
        Department,
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='sif_page_locks',
    )
    section_key = models.CharField(max_length=120, db_index=True)
    section_label = models.CharField(max_length=220, blank=True, default='')
    is_locked = models.BooleanField(default=False, db_index=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['section_key']
        constraints = [
            models.UniqueConstraint(
                fields=['institute_semester', 'department', 'section_key'],
                name='uniq_sif_page_lock_scope_section',
            ),
        ]

    def __str__(self):
        scope = self.department.name if self.department_id else f'{self.institute_semester.label} (all departments)'
        status = 'LOCKED' if self.is_locked else 'UNLOCKED'
        return f'{scope}: {self.section_key} -> {status}'


class NonTeachingDrPeriod(models.Model):
    """HOD-managed date window + daily lock time for Non-Teaching Daily Report."""

    department = models.OneToOneField(
        Department,
        on_delete=models.CASCADE,
        related_name='nt_dr_period',
    )
    start_date = models.DateField(null=True, blank=True)
    end_date = models.DateField(null=True, blank=True)
    lock_hour = models.PositiveSmallIntegerField(default=14)
    lock_minute = models.PositiveSmallIntegerField(default=45)
    lock_enabled = models.BooleanField(default=True)
    assigned_hod = models.ForeignKey(
        'Faculty',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='nt_dr_hod_periods',
        help_text='Department HOD — minus credits from faculty HOD sections are attributed to this name.',
    )
    updated_at = models.DateTimeField(auto_now=True)
    updated_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='+',
    )

    class Meta:
        verbose_name = 'Non-teaching DR period'
        verbose_name_plural = 'Non-teaching DR periods'

    def __str__(self):
        return f'{self.department.name}: {self.start_date} → {self.end_date}'


class NonTeachingDrEntry(models.Model):
    """One faculty Non-Teaching DR row per department per date."""

    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='nt_dr_entries')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='nt_dr_entries')
    report_date = models.DateField()

    load_adj_hours = models.DecimalField(
        max_digits=8,
        decimal_places=2,
        default=0,
        help_text='No. of lecture adjustment (load adjustment); credit = count × 0.1.',
    )
    load_adj_portal_hours = models.DecimalField(
        max_digits=8,
        decimal_places=2,
        default=0,
        help_text='No. of lecture adjustment (on portal); credit = count × 0.01.',
    )

    pi_roll_nos = models.TextField(blank=True, default='')
    pi_student_names = models.TextField(blank=True, default='')
    pi_contacts = models.TextField(blank=True, default='')
    home_visit_details = models.TextField(blank=True, default='')
    home_visit_mother_count = models.DecimalField(
        max_digits=8,
        decimal_places=3,
        default=0,
        help_text='Home visit · met Mother — enter credit directly.',
    )
    home_visit_father_count = models.DecimalField(
        max_digits=8,
        decimal_places=3,
        default=0,
        help_text='Home visit · met Father — enter credit directly.',
    )
    home_visit_mother_father_expired_count = models.DecimalField(
        max_digits=8,
        decimal_places=3,
        default=0,
        help_text='Mother + Father expired — enter credit directly.',
    )
    ptm_count = models.DecimalField(
        max_digits=8,
        decimal_places=3,
        default=0,
        help_text='Personal discussion in institute — enter credit directly.',
    )

    fu_la_description = models.TextField(
        blank=True,
        default='',
        help_text='Phone call description for less-attendance / any other reason follow-up.',
    )
    fu_la_received = models.PositiveIntegerField(default=0)
    fu_la_not_received = models.PositiveIntegerField(default=0)
    fu_other_received = models.PositiveIntegerField(default=0)
    fu_other_not_received = models.PositiveIntegerField(default=0)
    fu_sms_count = models.PositiveIntegerField(default=0)

    # Follow up — Poor result (same credit rules as less-attendance calls)
    fu_pr_description = models.TextField(blank=True, default='')
    fu_pr_received = models.PositiveIntegerField(
        default=0,
        help_text='No. of phone calls (Poor Result) — received; credit = count ÷ 20.',
    )
    fu_pr_not_received = models.PositiveIntegerField(
        default=0,
        help_text='No. of phone calls (Poor Result) — not received; credit = count ÷ 100.',
    )
    fu_pr_sms_count = models.PositiveIntegerField(
        default=0,
        help_text='No. of SMS done (Poor Result); credit = count ÷ 60.',
    )

    sif_counseling_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    sif_hardcopy_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    sif_softcopy_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)

    ewh_description = models.TextField(blank=True, default='')
    ewh_hours = models.DecimalField(max_digits=8, decimal_places=2, default=0)

    aoa_defined_desc = models.TextField(blank=True, default='')
    aoa_defined_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    aoa_undefined_desc = models.TextField(blank=True, default='')
    aoa_undefined_hours = models.DecimalField(max_digits=8, decimal_places=2, default=0)

    # Beginning of semester (first week) — manual credits
    bos_practice_book_credit = models.DecimalField(
        max_digits=8,
        decimal_places=3,
        default=0,
        help_text='Submission of practice book credit (enter credit).',
    )
    bos_timetable_prep_credit = models.DecimalField(
        max_digits=8,
        decimal_places=3,
        default=0,
        help_text='Timetable preparation credit as per LJU rule (enter at beginning of semester).',
    )

    # End of semester (last week)
    eos_indiv_projects_count = models.PositiveIntegerField(
        default=0,
        help_text='No. of individual projects handled (0.025 credit per student).',
    )
    eos_group_projects_count = models.PositiveIntegerField(
        default=0,
        help_text='No. of group projects handled (0.025 credit per group).',
    )
    eos_softcopy_attendance_load = models.DecimalField(
        max_digits=8,
        decimal_places=2,
        default=0,
        help_text='Softcopy attendance effective teaching load (credit = load × 0.02).',
    )
    eos_daily_absent_entry = models.DecimalField(
        max_digits=8,
        decimal_places=2,
        default=0,
        help_text='Daily absent number entry(manual) value (credit = value ÷ 75).',
    )
    eos_phd_btech_credit = models.DecimalField(
        max_digits=8,
        decimal_places=3,
        default=0,
        help_text='PhD completed/pursuing, BE/BTech credit (manual; latest semester fees paid).',
    )
    eos_gtu_marks_count = models.PositiveIntegerField(
        default=0,
        help_text='No. of marks entries in GTU portal.',
    )
    eos_weekly_attendance_weeks = models.PositiveIntegerField(
        default=0,
        help_text='Weekly attendance compilation: no. of weeks (15 min/week; credit = total hours ÷ 3).',
    )
    eos_daily_absent_report_days = models.PositiveIntegerField(
        default=0,
        help_text='Daily absent report: no. of teaching days (10 min/day; credit = total hours ÷ 3).',
    )

    # Extra Activity NT DR — list of {main_head, sub_head, role, hours/count/direct, credit}
    extra_activity_lines = models.JSONField(
        default=list,
        blank=True,
        help_text='Extra Activity NT DR lines (cascading main/sub/role with fixed Excel credit rules).',
    )

    hod_on_leave = models.BooleanField(default=False)
    hod_leave_count = models.DecimalField(
        max_digits=8,
        decimal_places=2,
        default=0,
        help_text='No. of leave days (supports fractions e.g. 0.25 / 0.5 / 0.75).',
    )
    hod_leave_taken = models.TextField(blank=True, default='', help_text='Description of leave.')
    hod_leave_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_error_desc = models.TextField(blank=True, default='')
    hod_error_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_delay_desc = models.TextField(blank=True, default='')
    hod_delay_days = models.PositiveIntegerField(default=0)
    hod_delay_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_comment_desc = models.TextField(blank=True, default='')
    hod_comment_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_extra_desc = models.TextField(blank=True, default='')
    hod_extra_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_other_hod_initials = models.CharField(max_length=40, blank=True, default='')
    hod_other_minus = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_other_plus = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    attributed_hod = models.ForeignKey(
        'Faculty',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='nt_dr_attributed_entries',
        help_text='HOD name credited with minus adjustments for this faculty row.',
    )
    hod_updated_at = models.DateTimeField(null=True, blank=True)
    hod_updated_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='+',
    )

    faculty_credit = models.DecimalField(max_digits=10, decimal_places=4, default=0)
    hod_credit = models.DecimalField(max_digits=10, decimal_places=4, default=0)
    total_nt_credit = models.DecimalField(max_digits=10, decimal_places=4, default=0)

    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        unique_together = ('faculty', 'department', 'report_date')
        ordering = ['report_date', 'faculty__full_name']
        indexes = [
            models.Index(fields=['department', 'report_date']),
        ]
        verbose_name = 'Non-teaching DR entry'
        verbose_name_plural = 'Non-teaching DR entries'

    def __str__(self):
        return f'{self.faculty.short_name} {self.report_date} NT {self.total_nt_credit}'


class ExamCreditDrPeriod(models.Model):
    """HOD-managed date window + daily lock time for Exam Credit Daily Report."""

    department = models.OneToOneField(
        Department,
        on_delete=models.CASCADE,
        related_name='exam_credit_dr_period',
    )
    start_date = models.DateField(null=True, blank=True)
    end_date = models.DateField(null=True, blank=True)
    lock_hour = models.PositiveSmallIntegerField(default=14)
    lock_minute = models.PositiveSmallIntegerField(default=45)
    lock_enabled = models.BooleanField(default=True)
    assigned_hod = models.ForeignKey(
        'Faculty',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='exam_credit_dr_hod_periods',
        help_text='Department HOD — minus credits from faculty HOD sections are attributed to this name.',
    )
    updated_at = models.DateTimeField(auto_now=True)
    updated_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='+',
    )

    class Meta:
        verbose_name = 'Exam Credit DR period'
        verbose_name_plural = 'Exam Credit DR periods'

    def __str__(self):
        return f'{self.department.name}: {self.start_date} → {self.end_date}'


class ExamCreditDrEntry(models.Model):
    """One faculty Exam Credit DR row per department per date."""

    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='exam_credit_dr_entries')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='exam_credit_dr_entries')
    report_date = models.DateField()

    # Theory — Supervision (multiple blocks in supervision_lines; scalars are aggregates)
    supervision_lines = models.JSONField(
        default=list,
        blank=True,
        help_text='List of supervision blocks: session/duty/room/counts per duty.',
    )
    supervision_description = models.TextField(
        blank=True, default='', help_text='Free-text remarks for supervision (write anything).'
    )
    assigned_supervision_count = models.PositiveIntegerField(default=0)
    session = models.CharField(max_length=80, blank=True, default='')
    block_no = models.CharField(max_length=40, blank=True, default='')
    room_no = models.CharField(max_length=40, blank=True, default='')
    duty_type = models.CharField(max_length=80, blank=True, default='')
    proxy_swap_faculty = models.CharField(max_length=120, blank=True, default='')
    supervision_t1_t3_count = models.PositiveIntegerField(default=0)
    supervision_t4_count = models.PositiveIntegerField(default=0)
    supervision_rem_count = models.PositiveIntegerField(default=0)

    # Theory — Coordination
    coordination_description = models.TextField(
        blank=True, default='', help_text='Free-text remarks for coordination (write anything).'
    )
    coord_blocks_t1_t3_rem = models.DecimalField(max_digits=8, decimal_places=2, default=0)
    coord_blocks_t4 = models.DecimalField(max_digits=8, decimal_places=2, default=0)
    paper_showing_coord_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    paper_verification_coord_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)

    # Theory — QP Setting / Solution / Eval / Showing / Verified
    qp_setting_description = models.TextField(blank=True, default='')
    qp_setting_t1_t3_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    qp_setting_t4_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    qp_setting_rem_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    qp_solution_description = models.TextField(blank=True, default='')
    qp_solution_t1_t3_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    qp_solution_t4_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    qp_solution_rem_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    evaluation_description = models.TextField(blank=True, default='')
    eval_t1_t3_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    eval_t4_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    eval_rem_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    answerbook_showing_description = models.TextField(blank=True, default='')
    answerbook_showing_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    verified_description = models.TextField(blank=True, default='')
    verified_t1_t3_count = models.PositiveIntegerField(default=0)
    verified_t4_count = models.PositiveIntegerField(default=0)

    # Practical
    practical_description = models.TextField(
        blank=True, default='', help_text='Free-text remarks for practical exam (write anything).'
    )
    ipe_eval_description = models.TextField(blank=True, default='')
    ipe_eval_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    ipe_coord_description = models.TextField(blank=True, default='')
    ipe_coord_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)

    # Parents Interaction
    phone_call_description = models.TextField(blank=True, default='')
    calls_received_count = models.PositiveIntegerField(default=0)
    calls_not_received_count = models.PositiveIntegerField(default=0)
    sms_count = models.PositiveIntegerField(default=0)
    scanned_answerbooks_count = models.PositiveIntegerField(default=0)

    # Extra Working Hours / Stay back (1 credit = 5 hours)
    ewh_description = models.TextField(blank=True, default='')
    ewh_hours = models.DecimalField(max_digits=8, decimal_places=2, default=0)

    # Defined Stay back (1 credit = 3 hours)
    defined_stayback_description = models.TextField(blank=True, default='')
    defined_stayback_hours = models.DecimalField(max_digits=8, decimal_places=2, default=0)

    # Any Other Activity
    aoa_defined_desc = models.TextField(blank=True, default='')
    aoa_defined_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    aoa_undefined_desc = models.TextField(blank=True, default='')
    aoa_undefined_hours = models.DecimalField(max_digits=8, decimal_places=2, default=0)

    # HOD section
    hod_on_leave = models.BooleanField(default=False)
    hod_leave_count = models.DecimalField(
        max_digits=8,
        decimal_places=2,
        default=0,
        help_text='No. of leave days (supports fractions e.g. 0.25 / 0.5 / 0.75).',
    )
    hod_leave_taken = models.TextField(blank=True, default='', help_text='Description of leave.')
    hod_leave_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_error_desc = models.TextField(blank=True, default='')
    hod_error_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_delay_desc = models.TextField(blank=True, default='')
    hod_delay_days = models.PositiveIntegerField(default=0)
    hod_delay_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_comment_desc = models.TextField(blank=True, default='')
    hod_comment_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_extra_desc = models.TextField(blank=True, default='')
    hod_extra_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_refusal_desc = models.TextField(blank=True, default='')
    hod_refusal_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_argument_credit = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_other_hod_initials = models.CharField(max_length=40, blank=True, default='')
    hod_other_minus = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    hod_other_plus = models.DecimalField(max_digits=8, decimal_places=3, default=0)
    attributed_hod = models.ForeignKey(
        'Faculty',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='exam_credit_dr_attributed_entries',
        help_text='Primary attributed HOD (first of multi-select). Kept for compatibility.',
    )
    attributed_hod_ids = models.JSONField(
        default=list,
        blank=True,
        help_text=(
            'Faculty PKs of HODs who share the faculty HOD-section minus equally as plus. '
            'Empty → fall back to attributed_hod / department default HOD.'
        ),
    )
    hod_updated_at = models.DateTimeField(null=True, blank=True)
    hod_updated_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='+',
    )

    faculty_credit = models.DecimalField(max_digits=10, decimal_places=4, default=0)
    hod_credit = models.DecimalField(max_digits=10, decimal_places=4, default=0)
    total_exam_credit = models.DecimalField(max_digits=10, decimal_places=4, default=0)

    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        unique_together = ('faculty', 'department', 'report_date')
        ordering = ['report_date', 'faculty__full_name']
        indexes = [
            models.Index(fields=['department', 'report_date']),
        ]
        verbose_name = 'Exam Credit DR entry'
        verbose_name_plural = 'Exam Credit DR entries'

    def __str__(self):
        return f'{self.faculty.short_name} {self.report_date} Exam {self.total_exam_credit}'


class FacultyLeaveBalance(models.Model):
    """Per-faculty leave balances + position for Leave Apply (saved once, editable by HOD)."""

    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='leave_balances')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='leave_balances')
    position = models.CharField(
        max_length=200,
        blank=True,
        default='',
        help_text='Designation shown on leave form (e.g. Assistant professor).',
    )
    # Keys: CL, SD, Ex.L, EL, SL, RH, LWP, VL, DL — decimal strings
    balances = models.JSONField(default=dict, blank=True)
    updated_at = models.DateTimeField(auto_now=True)
    updated_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='+'
    )

    class Meta:
        unique_together = ('faculty', 'department')
        verbose_name = 'Faculty leave balance'
        verbose_name_plural = 'Faculty leave balances'

    def __str__(self):
        return f'{self.faculty.short_name} leave ({self.department.name})'


class FacultyLeaveApplication(models.Model):
    """One leave application; PDF matches LJIET Leave Application Form."""

    STATUS_PENDING = 'pending'
    STATUS_APPROVED = 'approved'
    STATUS_REJECTED = 'rejected'
    STATUS_CANCELLED = 'cancelled'
    STATUS_CHOICES = (
        (STATUS_PENDING, 'Pending'),
        (STATUS_APPROVED, 'Approved'),
        (STATUS_REJECTED, 'Rejected'),
        (STATUS_CANCELLED, 'Cancelled'),
    )

    LOAD_NO_LOAD = 'NO_LOAD'
    LOAD_LOAD = 'LOAD'
    LOAD_CHOICES = (
        (LOAD_NO_LOAD, 'No Load'),
        (LOAD_LOAD, 'Load'),
    )

    HALF_NONE = ''
    HALF_FIRST = 'FIRST HALF'
    HALF_SECOND = 'SECOND HALF'
    HALF_CHOICES = (
        (HALF_NONE, 'Full day / N/A'),
        (HALF_FIRST, 'First half'),
        (HALF_SECOND, 'Second half'),
    )

    faculty = models.ForeignKey(Faculty, on_delete=models.CASCADE, related_name='leave_applications')
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='leave_applications')
    leave_type = models.CharField(max_length=16)
    from_date = models.DateField()
    to_date = models.DateField()
    apply_date = models.DateField(
        null=True,
        blank=True,
        help_text='Date the leave form was applied / signed (shown on PDF footer Date).',
    )
    days = models.DecimalField(max_digits=6, decimal_places=2, default=1)
    half_label = models.CharField(max_length=32, blank=True, default='', choices=HALF_CHOICES)
    load_category = models.CharField(max_length=16, choices=LOAD_CHOICES, default=LOAD_NO_LOAD)
    load_lines = models.JSONField(
        default=list,
        blank=True,
        help_text='Alternate load rows: [{date, subject, semester, time, staff}, ...]',
    )
    reason = models.TextField(blank=True, default='')
    status = models.CharField(max_length=16, choices=STATUS_CHOICES, default=STATUS_PENDING)
    balances_before = models.JSONField(default=dict, blank=True)
    balances_after = models.JSONField(default=dict, blank=True)
    position_snapshot = models.CharField(max_length=200, blank=True, default='')
    department_label = models.CharField(max_length=120, blank=True, default='')
    review_note = models.TextField(blank=True, default='')
    reviewed_at = models.DateTimeField(null=True, blank=True)
    reviewed_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='+'
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-from_date', '-pk']
        indexes = [
            models.Index(fields=['department', 'status']),
            models.Index(fields=['faculty', 'from_date']),
        ]
        verbose_name = 'Faculty leave application'
        verbose_name_plural = 'Faculty leave applications'

    def __str__(self):
        return f'{self.faculty.short_name} {self.leave_type} {self.from_date} ({self.status})'
