from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0121_nt_dr_bos_eos_sections'),
    ]

    operations = [
        migrations.AddField(
            model_name='nonteachingdrentry',
            name='eos_daily_absent_entry',
            field=models.DecimalField(
                decimal_places=2,
                default=0,
                help_text='Daily absent number entry value (credit = value ÷ 75).',
                max_digits=8,
            ),
        ),
        migrations.AlterField(
            model_name='nonteachingdrentry',
            name='eos_softcopy_attendance_load',
            field=models.DecimalField(
                decimal_places=2,
                default=0,
                help_text='Softcopy attendance effective teaching load (credit = load × 0.02).',
                max_digits=8,
            ),
        ),
    ]
