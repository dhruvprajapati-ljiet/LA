"""
Django settings for LJIET_Attendance.
"""
import os
from pathlib import Path

from django.core.exceptions import ImproperlyConfigured
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent.parent
_env_path = BASE_DIR / '.env'
# Project .env should win over pre-set OS env (e.g. stale ALLOWED_HOSTS=localhost breaks LAN IP access).
load_dotenv(dotenv_path=str(_env_path), override=True)

_DEFAULT_INSECURE_SECRET_KEY = 'django-insecure-change-in-production-attendance-portal'
SECRET_KEY = os.environ.get('SECRET_KEY', _DEFAULT_INSECURE_SECRET_KEY)
DEBUG = os.environ.get('DEBUG', 'True').lower() in ('true', '1', 'yes')

# Host header validation. For phone on same Wi‑Fi: run `runserver 0.0.0.0:8000` and either list your
# PC's LAN IP in ALLOWED_HOSTS or set DEV_ALLOW_ALL_HOSTS=1 (DEBUG=True only; never in production).
# Default includes localhost; LAN IP below is merged in DEBUG so phone access works even if .env lists only localhost.
_DEFAULT_ALLOWED_HOSTS = 'localhost,127.0.0.1'
_EXTRA_DEBUG_ALLOWED_HOSTS = ('10.13.196.17', '10.155.52.17','10.66.152.17')
_allowed_raw = (os.environ.get('ALLOWED_HOSTS', _DEFAULT_ALLOWED_HOSTS) or _DEFAULT_ALLOWED_HOSTS).strip()
# Default on when DEBUG=True so phone/hotspot works without editing .env each time.
_dev_allow_default = '1' if DEBUG else '0'
_dev_allow_all_hosts = os.environ.get('DEV_ALLOW_ALL_HOSTS', _dev_allow_default).lower() in (
    'true',
    '1',
    'yes',
)
if DEBUG and (_dev_allow_all_hosts or _allowed_raw == '*'):
    ALLOWED_HOSTS = ['*']
else:
    ALLOWED_HOSTS = [h.strip() for h in _allowed_raw.split(',') if h.strip()]
    if DEBUG and '*' not in ALLOWED_HOSTS:
        for h in _EXTRA_DEBUG_ALLOWED_HOSTS:
            if h and h not in ALLOWED_HOSTS:
                ALLOWED_HOSTS.append(h)
if not DEBUG and '*' in ALLOWED_HOSTS:
    raise ImproperlyConfigured('ALLOWED_HOSTS must not contain "*" when DEBUG=False.')

# Django 4+ / HTTPS: full origin URLs, e.g. https://youruser.pythonanywhere.com
_csrf_trusted = os.environ.get('CSRF_TRUSTED_ORIGINS', '').strip()
CSRF_TRUSTED_ORIGINS = [o.strip() for o in _csrf_trusted.split(',') if o.strip()]
_dev_server_port = (os.environ.get('DEV_SERVER_PORT', '8000') or '8000').strip()
if DEBUG:
    for _host in ALLOWED_HOSTS:
        if not _host or _host == '*':
            continue
        _origin = f'http://{_host}:{_dev_server_port}'
        if _origin not in CSRF_TRUSTED_ORIGINS:
            CSRF_TRUSTED_ORIGINS.append(_origin)

if not DEBUG:
    if SECRET_KEY == _DEFAULT_INSECURE_SECRET_KEY or len(SECRET_KEY) < 40:
        raise ImproperlyConfigured(
            'Production requires SECRET_KEY in the environment: at least 40 random '
            'characters, never the repository default.'
        )

INSTALLED_APPS = [
    'django.contrib.admin',
    'django.contrib.auth',
    'django.contrib.contenttypes',
    'django.contrib.sessions',
    'django.contrib.messages',
    'django.contrib.staticfiles',
    'accounts',
    'core.apps.CoreConfig',
]

MIDDLEWARE = [
    'django.middleware.security.SecurityMiddleware',
    'whitenoise.middleware.WhiteNoiseMiddleware',
    'django.contrib.sessions.middleware.SessionMiddleware',
    'django.middleware.common.CommonMiddleware',
    'django.middleware.csrf.CsrfViewMiddleware',
    'django.contrib.auth.middleware.AuthenticationMiddleware',
    'core.middleware.PortalAuthRequiredMiddleware',
    'core.middleware.CoordinatorExamContextMiddleware',
    'core.middleware.FacultyWorkingDepartmentMiddleware',
    'core.middleware.InstituteSemesterMiddleware',
    'django.contrib.messages.middleware.MessageMiddleware',
    'django.middleware.clickjacking.XFrameOptionsMiddleware',
    'core.security_headers.EnterpriseSecurityHeadersMiddleware',
]

ROOT_URLCONF = 'config.urls'
LOGIN_URL = 'accounts:login'
LOGIN_REDIRECT_URL = 'accounts:role_redirect'
LOGOUT_REDIRECT_URL = 'accounts:login'

TEMPLATES = [
    {
        'BACKEND': 'django.template.backends.django.DjangoTemplates',
        'DIRS': [BASE_DIR / 'templates'],
        'APP_DIRS': True,
        'OPTIONS': {
            'context_processors': [
                'django.template.context_processors.debug',
                'django.template.context_processors.request',
                'django.contrib.auth.context_processors.auth',
                'django.contrib.messages.context_processors.messages',
                'core.context_processors.sidebar_links',
                'core.context_processors.faculty_profile_nav',
            ],
        },
    },
]

WSGI_APPLICATION = 'config.wsgi.application'

from config.database import build_databases  # noqa: E402

DATABASES = build_databases(BASE_DIR)

# FileBasedCache is shared across uWSGI workers (LocMem is not). Cuts repeat work on
# Mark Attendance date lists and dual risk rows under SQLite until Postgres migration.
_CACHE_DIR = BASE_DIR / 'var' / 'django_cache'
CACHES = {
    'default': {
        'BACKEND': 'django.core.cache.backends.filebased.FileBasedCache',
        'LOCATION': str(_CACHE_DIR),
        'TIMEOUT': 300,
        'OPTIONS': {'MAX_ENTRIES': 5000},
    }
}

AUTH_PASSWORD_VALIDATORS = [
    {'NAME': 'django.contrib.auth.password_validation.UserAttributeSimilarityValidator'},
    {
        'NAME': 'django.contrib.auth.password_validation.MinimumLengthValidator',
        'OPTIONS': {'min_length': int(os.environ.get('PASSWORD_MIN_LENGTH', '10'))},
    },
    {'NAME': 'django.contrib.auth.password_validation.CommonPasswordValidator'},
    {'NAME': 'django.contrib.auth.password_validation.NumericPasswordValidator'},
]

# Uploads / request body limits (Excel marksheets, timetable, student CSV).
DATA_UPLOAD_MAX_MEMORY_SIZE = int(os.environ.get('DATA_UPLOAD_MAX_MEMORY_SIZE', str(10 * 1024 * 1024)))
FILE_UPLOAD_MAX_MEMORY_SIZE = int(os.environ.get('FILE_UPLOAD_MAX_MEMORY_SIZE', str(10 * 1024 * 1024)))
DATA_UPLOAD_MAX_NUMBER_FIELDS = int(os.environ.get('DATA_UPLOAD_MAX_NUMBER_FIELDS', '5000'))

LANGUAGE_CODE = 'en-us'
TIME_ZONE = 'Asia/Kolkata'
USE_I18N = True
USE_TZ = True

STATIC_URL = '/static/'
STATICFILES_DIRS = [BASE_DIR / 'static'] if (BASE_DIR / 'static').exists() else []
STATIC_ROOT = BASE_DIR / 'staticfiles'
STATICFILES_STORAGE = 'whitenoise.storage.CompressedStaticFilesStorage'
# Browser-cache CSS/JS/fonts so repeat page opens do not re-hit the server for assets.
WHITENOISE_MAX_AGE = int(os.environ.get('WHITENOISE_MAX_AGE', str(60 * 60 * 24 * 7)))  # 7 days

MEDIA_URL = '/media/'
MEDIA_ROOT = BASE_DIR / 'media'

DEFAULT_AUTO_FIELD = 'django.db.models.BigAutoField'

# Security (production)
SESSION_COOKIE_HTTPONLY = True
SESSION_COOKIE_SAMESITE = 'Lax'
SESSION_COOKIE_AGE = int(os.environ.get('SESSION_COOKIE_AGE', str(8 * 60 * 60)))  # 8 hours
# Default off: writing the session on every GET doubles DB load when many faculty
# open pages at once (SQLite lock contention on PythonAnywhere). Session still
# saves when modified (dept switch, login, messages, etc.).
SESSION_SAVE_EVERY_REQUEST = os.environ.get('SESSION_SAVE_EVERY_REQUEST', 'false').lower() in (
    'true',
    '1',
    'yes',
    'on',
)
SESSION_EXPIRE_AT_BROWSER_CLOSE = os.environ.get('SESSION_EXPIRE_AT_BROWSER_CLOSE', 'false').lower() in (
    'true',
    '1',
    'yes',
    'on',
)
# CSRF cookie stays HttpOnly=False (Django default) so JS can read it for AJAX if needed.
CSRF_COOKIE_SAMESITE = 'Lax'
CSRF_COOKIE_HTTPONLY = False
CSRF_FAILURE_VIEW = 'django.views.csrf.csrf_failure'

if not DEBUG:
    # PythonAnywhere (and similar) terminate TLS upstream; trust X-Forwarded-Proto.
    SECURE_PROXY_SSL_HEADER = ('HTTP_X_FORWARDED_PROTO', 'https')
    _ssl_redir = os.environ.get('SECURE_SSL_REDIRECT', 'true').strip().lower()
    SECURE_SSL_REDIRECT = _ssl_redir in ('true', '1', 'yes', 'on')
    SESSION_COOKIE_SECURE = True
    CSRF_COOKIE_SECURE = True
    SECURE_BROWSER_XSS_FILTER = True
    SECURE_CONTENT_TYPE_NOSNIFF = True
    X_FRAME_OPTIONS = 'DENY'
    SECURE_REFERRER_POLICY = 'same-origin'

    _hsts_raw = os.environ.get('SECURE_HSTS_SECONDS', '31536000').strip().lower()
    if _hsts_raw in ('0', 'false', 'off', ''):
        SECURE_HSTS_SECONDS = 0
    else:
        try:
            SECURE_HSTS_SECONDS = max(0, int(_hsts_raw))
        except ValueError:
            SECURE_HSTS_SECONDS = 31536000
    if SECURE_HSTS_SECONDS:
        _inc = os.environ.get('SECURE_HSTS_INCLUDE_SUBDOMAINS', 'false').strip().lower()
        SECURE_HSTS_INCLUDE_SUBDOMAINS = _inc in ('true', '1', 'yes', 'on')
        _preload = os.environ.get('SECURE_HSTS_PRELOAD', 'false').strip().lower()
        SECURE_HSTS_PRELOAD = _preload in ('true', '1', 'yes', 'on')

# Logging
LOGGING = {
    'version': 1,
    'disable_existing_loggers': False,
    'formatters': {
        'verbose': {'format': '{levelname} {asctime} {module} {message}', 'style': '{'},
        'simple': {'format': '{levelname} {message}', 'style': '{'},
    },
    'handlers': {
        'console': {'class': 'logging.StreamHandler', 'formatter': 'simple'},
    },
    'root': {'handlers': ['console'], 'level': 'INFO'},
}

# Site URL for email links (Sign In button, etc.). Used when sending credentials emails.
SITE_URL = (os.environ.get('SITE_URL', 'https://ljiet.pythonanywhere.com') or '').rstrip('/')

# Daily exam DR (exam.xlsx): Question Paper Setting block — column index per phase bucket.
# Adjust if your template places this block elsewhere (open row 8 header in Excel to confirm).
EXAM_DR_PAPER_SETTING_COLUMNS = {
    't1_t3': 17,
    'see': 18,
    'remedial': 19,
    'fast_track': 20,
}

# Sub-unit "Complete & approve all exam duties" bulk action (supervision + paper check + paper setting).
# On by default on live; set EXAM_PORTAL_BULK_COMPLETE=0 (or false/no/off) to hide the button.
_EXAM_BULK_RAW = os.environ.get('EXAM_PORTAL_BULK_COMPLETE', '1').strip().lower()
EXAM_PORTAL_BULK_COMPLETE = _EXAM_BULK_RAW not in ('0', 'false', 'no', 'off')

# SIF full-PDF disk cache (BASE_DIR/.cache/sif_pdf/). Each PDF can be multi‑MB; on
# PythonAnywhere free tier this fills the 512 MB quota quickly. Default: enabled
# only when DEBUG=True (local dev). Set SIF_PDF_DISK_CACHE=1 to force on, or =0
# to force off (recommended on free PA even if DEBUG were True).
_sif_disk_raw = os.environ.get('SIF_PDF_DISK_CACHE', '').strip().lower()
if _sif_disk_raw in ('1', 'true', 'yes', 'on'):
    SIF_PDF_DISK_CACHE = True
elif _sif_disk_raw in ('0', 'false', 'no', 'off'):
    SIF_PDF_DISK_CACHE = False
else:
    SIF_PDF_DISK_CACHE = DEBUG

# Optional: where ``backup_sqlite`` / auto-restore look for copies (default BASE_DIR/backups).
SQLITE_BACKUP_DIR = Path(os.environ.get('SQLITE_BACKUP_DIR', str(BASE_DIR / 'backups')))
# Auto-restore corrupt live SQLite from SQLITE_BACKUP_DIR (set 0 to disable).
SQLITE_AUTO_RESTORE = os.environ.get('SQLITE_AUTO_RESTORE', '1').lower() in ('true', '1', 'yes', 'on')
# Safer default on PythonAnywhere: DELETE (not WAL). WAL has caused zeroed-header corruption.
# Set SQLITE_JOURNAL_MODE=WAL only if you intentionally need it.
SQLITE_JOURNAL_MODE = (os.environ.get('SQLITE_JOURNAL_MODE', 'DELETE') or 'DELETE').strip().upper()
SQLITE_SYNCHRONOUS = (os.environ.get('SQLITE_SYNCHRONOUS', 'FULL') or 'FULL').strip().upper()

# Email (for attendance notifications and mentor reports)
# Development: emails printed to console. Production: set EMAIL_BACKEND to smtp.
EMAIL_BACKEND = os.environ.get('EMAIL_BACKEND', 'django.core.mail.backends.console.EmailBackend')
DEFAULT_FROM_EMAIL = os.environ.get('DEFAULT_FROM_EMAIL', 'LJIET Attendance <noreply@ljiet.ac.in>')
EMAIL_HOST = os.environ.get('EMAIL_HOST', '')
EMAIL_PORT = int(os.environ.get('EMAIL_PORT', '587'))
EMAIL_USE_TLS = os.environ.get('EMAIL_USE_TLS', 'True').lower() in ('true', '1', 'yes')
EMAIL_HOST_USER = os.environ.get('EMAIL_HOST_USER', '')
EMAIL_HOST_PASSWORD = os.environ.get('EMAIL_HOST_PASSWORD', '')

# WhatsApp Cloud API — admission SIF Page 8 OTP verification
WHATSAPP_ACCESS_TOKEN = os.environ.get('WHATSAPP_ACCESS_TOKEN', '')
WHATSAPP_PHONE_NUMBER_ID = os.environ.get('WHATSAPP_PHONE_NUMBER_ID', '')
WHATSAPP_OTP_TEMPLATE_NAME = os.environ.get('WHATSAPP_OTP_TEMPLATE_NAME', 'ljiet_admission_otp')
WHATSAPP_OTP_TEMPLATE_LANGUAGE = os.environ.get('WHATSAPP_OTP_TEMPLATE_LANGUAGE', 'en')
_whatsapp_btn = os.environ.get('WHATSAPP_OTP_TEMPLATE_HAS_BUTTON', 'true').strip().lower()
WHATSAPP_OTP_TEMPLATE_HAS_BUTTON = _whatsapp_btn in ('true', '1', 'yes', 'on')
WHATSAPP_DEFAULT_COUNTRY_CODE = os.environ.get('WHATSAPP_DEFAULT_COUNTRY_CODE', '91')
# console | whatsapp | auto (auto = whatsapp when token+phone_id set, else console)
WHATSAPP_OTP_BACKEND = os.environ.get('WHATSAPP_OTP_BACKEND', 'auto')
