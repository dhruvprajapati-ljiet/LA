from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0120_faculty_research_papers'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='bos_practice_book_credit',
            field=models.DecimalField(
                decimal_places=3,
                default=0,
                help_text='Submission of practice book credit (enter credit).',
                max_digits=8,
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='bos_timetable_prep_credit',
            field=models.DecimalField(
                decimal_places=3,
                default=0,
                help_text='Timetable preparation credit as per LJU rule (enter at beginning of semester).',
                max_digits=8,
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_indiv_projects_count',
            field=models.PositiveIntegerField(
                default=0,
                help_text='No. of individual projects handled (0.025 credit per student).',
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_group_projects_count',
            field=models.PositiveIntegerField(
                default=0,
                help_text='No. of group projects handled (0.025 credit per group).',
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_softcopy_attendance_load',
            field=models.DecimalField(
                decimal_places=2,
                default=0,
                help_text='Effective teaching load for softcopy attendance (without doubt solving & project load).',
                max_digits=8,
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_phd_btech_credit',
            field=models.DecimalField(
                decimal_places=3,
                default=0,
                help_text='PhD completed/pursuing, BE/BTech credit (manual; latest semester fees paid).',
                max_digits=8,
            ),
        ),
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_gtu_marks_count',
            field=models.PositiveIntegerField(
                default=0,
                help_text='No. of marks entries in GTU portal.',
            ),
        ),
    ]
