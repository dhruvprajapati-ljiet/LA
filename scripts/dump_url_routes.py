"""Parse core/urls.py path() calls for documentation (best-effort regex)."""
import re
from pathlib import Path

text = Path(__file__).resolve().parent.parent.joinpath("core", "urls.py").read_text(encoding="utf-8")
# Strip comments roughly
lines = []
for line in text.splitlines():
    if line.strip().startswith("#"):
        continue
    lines.append(line)
blob = "\n".join(lines)
# path('...', view, name='...')
for m in re.finditer(
    r"path\s*\(\s*['\"]([^'\"]+)['\"]\s*,\s*([^,)]+)\s*(?:,\s*name\s*=\s*['\"]([^'\"]+)['\"]\s*)?\)",
    blob,
    re.DOTALL,
):
    route, viewref, name = m.group(1), m.group(2).strip(), m.group(3) or ""
    viewref = re.sub(r"\s+", " ", viewref)
    print(f"{route}\t{name}\t{viewref}")
