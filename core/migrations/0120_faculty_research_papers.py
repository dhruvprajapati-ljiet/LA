from django.db import migrations, models


def migrate_legacy_research_text(apps, schema_editor):
    Faculty = apps.get_model('core', 'Faculty')
    for fac in Faculty.objects.all().iterator():
        papers = fac.research_papers if isinstance(fac.research_papers, list) else []
        if papers:
            continue
        legacy = (fac.research_paper_publication or '').strip()
        if not legacy or legacy.upper() in ('NA', 'N/A', '-', 'NIL', 'NONE'):
            continue
        fac.research_papers = [
            {
                'title': legacy[:300],
                'journal': '',
                'issn_isbn': '',
                'publication_link': '',
                'year': '',
            }
        ]
        fac.save(update_fields=['research_papers'])


def noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0119_paper_checking_completion_paper_counts'),
    ]

    operations = [
        migrations.AddField(
            model_name='faculty',
            name='research_papers',
            field=models.JSONField(
                blank=True,
                default=list,
                help_text=(
                    'List of research papers: '
                    '[{title, journal, issn_isbn, publication_link, year}, ...]'
                ),
            ),
        ),
        migrations.AlterField(
            model_name='faculty',
            name='research_paper_publication',
            field=models.CharField(
                blank=True,
                help_text='Legacy summary of research papers (auto-filled from research_papers).',
                max_length=300,
            ),
        ),
        migrations.RunPython(migrate_legacy_research_text, noop_reverse),
    ]
