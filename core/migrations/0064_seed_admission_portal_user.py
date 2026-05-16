from django.contrib.auth.hashers import make_password
from django.db import migrations


def seed_admission_user(apps, schema_editor):
    User = apps.get_model('auth', 'User')
    UserRole = apps.get_model('accounts', 'UserRole')
    if User.objects.filter(username='admission2026').exists():
        return
    u = User(
        username='admission2026',
        email='',
        is_staff=False,
        is_superuser=False,
        is_active=True,
    )
    u.password = make_password('ljiet@123')
    u.save()
    UserRole.objects.get_or_create(user=u, defaults={'role': 'admission', 'department_id': None})


def noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0063_admission_sif_and_role'),
        ('accounts', '0009_admission_sif_and_role'),
    ]

    operations = [migrations.RunPython(seed_admission_user, noop_reverse)]
