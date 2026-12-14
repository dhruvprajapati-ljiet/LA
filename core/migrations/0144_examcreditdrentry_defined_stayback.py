from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0143_examcreditdrentry_attributed_hod_ids'),
    ]

    operations = [
        migrations.AddField(
            model_name='examcreditdrentry',
            name='defined_stayback_description',
            field=models.TextField(blank=True, default=''),
        ),
        migrations.AddField(
            model_name='examcreditdrentry',
            name='defined_stayback_hours',
            field=models.DecimalField(decimal_places=2, default=0, max_digits=8),
        ),
    ]
