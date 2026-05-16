"""Print all URL patterns (requires Django). Run from project root: python scripts/list_django_urls.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("DJANGO_SETTINGS_MODULE", "config.settings")

import django  # noqa: E402

django.setup()

from django.urls import URLPattern, URLResolver, get_resolver  # noqa: E402


def walk(urlpatterns, prefix=""):
    rows = []
    for p in urlpatterns:
        pat = prefix + str(p.pattern)
        if isinstance(p, URLResolver):
            rows.extend(walk(p.url_patterns, pat))
        elif isinstance(p, URLPattern):
            cb = p.callback
            name = p.name or ""
            mod = getattr(cb, "__module__", "")
            fn = getattr(cb, "__name__", repr(cb))
            rows.append((pat, name, f"{mod}.{fn}"))
    return rows


rows = walk(get_resolver().url_patterns)
prefix = None
if len(sys.argv) > 1 and sys.argv[1] == "--portal-only":
    prefix = "portal/"
    rows = [r for r in rows if r[0].startswith(prefix)]

for pat, name, target in sorted(rows, key=lambda x: x[0]):
    print(f"{pat}\t{name}\t{target}")

print(f"\n# total: {len(rows)}", file=sys.stderr)
