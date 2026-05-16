"""One-off scan for PROJECT_ARCHITECTURE_REPORT.md — templates from render() calls."""
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CORE = ROOT / "core"
PAT = re.compile(r"render\s*\(\s*request\s*,\s*['\"]([^'\"]+)['\"]", re.MULTILINE)
PAT2 = re.compile(r"render_to_string\s*\(\s*['\"]([^'\"]+)['\"]", re.MULTILINE)

for p in sorted(CORE.glob("*.py")):
    text = p.read_text(encoding="utf-8", errors="replace")
    found = sorted(set(PAT.findall(text)) | set(PAT2.findall(text)))
    if not found:
        continue
    print(f"### {p.name} ({len(found)} templates)")
    for t in found:
        print(t)
    print()
