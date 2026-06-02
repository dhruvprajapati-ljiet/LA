import django.db.models.deletion
from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0098_faculty_extended_profile_fields'),
    ]

    operations = [
        migrations.CreateModel(
            name='FacultyPortalReview',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('website_review', models.TextField(help_text='Review of the website / portal')),
                ('developer_review', models.TextField(help_text='Review of the developer / support')),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                (
                    'department',
                    models.ForeignKey(
                        blank=True,
                        null=True,
                        on_delete=django.db.models.deletion.SET_NULL,
                        related_name='faculty_portal_reviews',
                        to='core.department',
                    ),
                ),
                (
                    'faculty',
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name='portal_reviews',
                        to='core.faculty',
                    ),
                ),
            ],
            options={
                'verbose_name': 'Faculty portal review',
                'verbose_name_plural': 'Faculty portal reviews',
                'ordering': ['-created_at'],
            },
        ),
        migrations.CreateModel(
            name='FacultyPortalSuggestion',
            fields=[
                ('id', models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('suggestion_text', models.TextField()),
                ('created_at', models.DateTimeField(auto_now_add=True)),
                (
                    'department',
                    models.ForeignKey(
                        blank=True,
                        null=True,
                        on_delete=django.db.models.deletion.SET_NULL,
                        related_name='faculty_portal_suggestions',
                        to='core.department',
                    ),
                ),
                (
                    'faculty',
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name='portal_suggestions',
                        to='core.faculty',
                    ),
                ),
            ],
            options={
                'verbose_name': 'Faculty portal suggestion',
                'verbose_name_plural': 'Faculty portal suggestions',
                'ordering': ['-created_at'],
            },
        ),
    ]
