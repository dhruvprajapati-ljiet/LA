from django.contrib.auth import get_user_model
from django.core.cache import cache
from django.test import Client, TestCase, override_settings
from django.urls import reverse

User = get_user_model()


@override_settings(
    CACHES={'default': {'BACKEND': 'django.core.cache.backends.locmem.LocMemCache', 'LOCATION': 'accounts-tests'}}
)
class AuthHardeningTests(TestCase):
    def setUp(self):
        cache.clear()
        self.client = Client()
        self.user = User.objects.create_user(username='fac_review', password='OldPassw0rd!')

    def test_login_ok(self):
        r = self.client.post(reverse('accounts:login'), {'username': 'fac_review', 'password': 'OldPassw0rd!'})
        self.assertEqual(r.status_code, 302)

    def test_login_rate_limit(self):
        url = reverse('accounts:login')
        for _ in range(8):
            self.client.post(url, {'username': 'fac_review', 'password': 'wrong'})
        r = self.client.post(url, {'username': 'fac_review', 'password': 'OldPassw0rd!'})
        self.assertEqual(r.status_code, 200)
        self.assertContains(r, 'Too many attempts')

    def test_change_password_rejects_short(self):
        self.client.login(username='fac_review', password='OldPassw0rd!')
        r = self.client.post(
            reverse('accounts:change_password'),
            {
                'old_password': 'OldPassw0rd!',
                'new_password': 'short',
                'confirm_password': 'short',
            },
        )
        self.assertEqual(r.status_code, 200)
        self.user.refresh_from_db()
        self.assertTrue(self.user.check_password('OldPassw0rd!'))

    def test_change_password_anonymous_no_enumeration(self):
        r = self.client.post(
            reverse('accounts:change_password'),
            {
                'username': 'does_not_exist_xyz',
                'old_password': 'whatever',
                'new_password': 'NewPassw0rd!!',
                'confirm_password': 'NewPassw0rd!!',
            },
        )
        self.assertEqual(r.status_code, 200)
        self.assertNotContains(r, 'No account found')
