from django.apps import AppConfig


class CoreConfig(AppConfig):
    default_auto_field = 'django.db.models.BigAutoField'
    name = 'core'

    def ready(self):
        from . import signals  # noqa: F401
        # Auto-restore corrupt SQLite from backups/ on web worker / manage.py start.
        try:
            from .sqlite_health import ensure_default_sqlite_healthy

            ensure_default_sqlite_healthy()
        except Exception:
            # Never block app boot if health module fails unexpectedly.
            pass
