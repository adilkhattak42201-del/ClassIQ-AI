import re
from pathlib import Path

ui = Path("app") / "ui"
files = {
    "student_profile": ui / "student_profile.py",
    "dashboard": ui / "dashboard.py",
    "reports": ui / "reports.py",
}
for name, path in files.items():
    if not path.is_file():
        raise SystemExit(f"STOP: {path} nahi mili. Script ko SMARTCLASS_AI\\SMARTCLASS_AI folder mein chalayen.")

def read(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        return f.read()

texts = {name: read(path) for name, path in files.items()}

if "STUDENT360_FIX_APPLIED" in texts["student_profile"]:
    raise SystemExit("STOP: Ye patch pehle lag chuka hai. Kuch nahi badla.")

HELPER = '''# STUDENT360_FIX_APPLIED
def _selected_academic_year():
    """Year chosen on the Dashboard (falls back to the current year)."""
    try:
        text = (PROJECT_ROOT / "data" / "classiq_selected_academic_year.txt").read_text(encoding="utf-8").strip()
        if text.isdigit():
            return int(text)
    except OSError:
        pass
    return datetime.now().year


class StudentProfileWindow:'''

edits = [
    ("student_profile", r"^import shutil[ \t\r]*$",
     "import shutil\nimport tempfile\nfrom datetime import datetime", 1, re.M),
    ("student_profile", r"class StudentProfileWindow:", HELPER, 1, 0),
    ("student_profile", r"get_annual_attendance\(\s*str\(student_id\),\s*2026\s*\)",
     "get_annual_attendance(str(student_id), _selected_academic_year())", 1, 0),
    ("student_profile", r"from ui\.classiq_connect import open_classiq_connect",
     "from app.ui.classiq_connect import open_classiq_connect", 1, 0),
    ("dashboard", r"(\{next_date\.strftime\('%d %b %Y'\)\}) \? (\{next_name\})",
     r"\1 - \2", 1, 0),
    ("reports", r"ClassIQ AI  \?  Intelligent Student",
     "ClassIQ AI  -  Intelligent Student", 1, 0),
]

for name, pattern, _, expected, flags in edits:
    found = len(re.findall(pattern, texts[name], flags))
    if found != expected:
        raise SystemExit(
            f"STOP: {name}: pattern {pattern!r} {found} baar mila (expected {expected}). Koi file nahi badli."
        )

new_texts = dict(texts)
for name, pattern, replacement, _, flags in edits:
    new_texts[name] = re.sub(
        pattern, lambda m, r=replacement: m.expand(r), new_texts[name],
        count=1, flags=flags
    )

for name, text in new_texts.items():
    try:
        compile(text.replace("\r\n", "\n"), f"{name}.py", "exec")
    except SyntaxError as error:
        raise SystemExit(f"STOP: {name} patch ke baad syntax theek nahi: {error}. Koi file nahi badli.")

for name, path in files.items():
    if new_texts[name] != texts[name]:
        backup = path.with_name(f"{path.stem}_BEFORE_S360FIX.py.txt")
        backup.write_bytes(path.read_bytes())
        with open(path, "w", encoding="utf-8", newline="") as f:
            f.write(new_texts[name])
        print(f"PASS: {path.name} theek ho gayi (backup: {backup.name})")