"""Push existing mentorship introduction-call logs into SIF page 5 Sem rows."""
from __future__ import annotations

from django.core.management.base import BaseCommand

from core.models import Department, RiskStudentMentorLog, Student
from core.sif_risk_sync import sync_sif_from_risk_save


class Command(BaseCommand):
    help = (
        'Backfill SIF page 5 (mentor details) from saved introduction-call logs. '
        'Use after faculty saved rows but never clicked Save to SIF.'
    )

    def add_arguments(self, parser):
        parser.add_argument(
            '--department-id',
            type=int,
            default=None,
            help='Limit to one department PK (e.g. SY_4 ODD 2026).',
        )
        parser.add_argument(
            '--dry-run',
            action='store_true',
            help='Count only; do not write SIF records.',
        )

    def handle(self, *args, **options):
        dept_id = options.get('department_id')
        dry = bool(options.get('dry_run'))
        logs = RiskStudentMentorLog.objects.filter(
            kind=RiskStudentMentorLog.KIND_INTRODUCTION_CALL,
            phase=RiskStudentMentorLog.PHASE_INTRODUCTION_CALL,
        ).select_related('student', 'student__batch', 'department', 'faculty')
        if dept_id:
            logs = logs.filter(department_id=dept_id)

        student_ids = list(logs.values_list('student_id', flat=True).distinct())
        students = {
            s.pk: s
            for s in Student.objects.filter(pk__in=student_ids).select_related(
                'mentor', 'batch', 'department', 'department__institute_semester'
            )
        }
        ok = 0
        fail = 0
        for sid in student_ids:
            stu = students.get(sid)
            if not stu or not stu.department_id:
                fail += 1
                continue
            dept = stu.department
            if dry:
                ok += 1
                continue
            written = sync_sif_from_risk_save(
                stu,
                dept,
                stu.mentor,
                kind=RiskStudentMentorLog.KIND_INTRODUCTION_CALL,
                phase=RiskStudentMentorLog.PHASE_INTRODUCTION_CALL,
            )
            if written:
                ok += 1
            else:
                fail += 1
                self.stdout.write(
                    self.style.WARNING(
                        f'skip student={sid} roll={stu.roll_no} dept={dept}'
                    )
                )

        prefix = 'DRY-RUN would sync' if dry else 'Synced'
        self.stdout.write(
            self.style.SUCCESS(
                f'{prefix} {ok} student(s); failed/skipped {fail}. '
                f'Departments scanned: '
                f'{Department.objects.filter(pk=dept_id).count() if dept_id else "all"}.'
            )
        )
