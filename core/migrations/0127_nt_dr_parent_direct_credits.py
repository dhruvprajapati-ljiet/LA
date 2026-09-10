# Generated manually for NT DR parent-interaction direct credits.

from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0126_nt_dr_load_adj_portal_hours'),
    ]

    operations = [
        migrations.AlterField(
            model_name='nonteachingdrentry',
            name='home_visit_mother_count',
            field=models.DecimalField(
                decimal_places=3,
                default=0,
                help_text='Home visit · met Mother — enter credit directly.',
                max_digits=8,
            ),
        ),
        migrations.AlterField(
            model_name='nonteachingdrentry',
            name='home_visit_father_count',
            field=models.DecimalField(
                decimal_places=3,
                default=0,
                help_text='Home visit · met Father — enter credit directly.',
                max_digits=8,
            ),
        ),
        migrations.AlterField(
            model_name='nonteachingdrentry',
            name='home_visit_mother_father_expired_count',
            field=models.DecimalField(
                decimal_places=3,
                default=0,
                help_text='Mother + Father expired — enter credit directly.',
                max_digits=8,
            ),
        ),
        migrations.AlterField(
            model_name='nonteachingdrentry',
            name='ptm_count',
            field=models.DecimalField(
                decimal_places=3,
                default=0,
                help_text='Personal discussion in institute — enter credit directly.',
                max_digits=8,
            ),
        ),
    ]
