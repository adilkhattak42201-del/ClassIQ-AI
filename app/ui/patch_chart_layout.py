from pathlib import Path

path = Path("app") / "ui" / "assessments_center.py"
if not path.is_file():
    raise SystemExit("STOP: app\\ui\\assessments_center.py nahi mili. Project ke main folder mein chalayen.")

text = path.read_text(encoding="utf-8")
if "chart_box.pack_propagate(False)" in text:
    raise SystemExit("STOP: Ye patch pehle lag chuka hai. Kuch nahi badla.")

edits = [
    ("frame, self.hist_tree = self._make_table(tab, columns, widths, 7)",
     "frame, self.hist_tree = self._make_table(tab, columns, widths, 5)"),
    ("chart_box = tk.Frame(tab, bg=self.CARD)",
     "chart_box = tk.Frame(tab, bg=self.CARD, height=230)\n        chart_box.pack_propagate(False)"),
    ("figure = Figure(figsize=(8.5, 2.8), dpi=100, facecolor=self.CARD)",
     "figure = Figure(figsize=(8.5, 2.2), dpi=100, facecolor=self.CARD)"),
]
for old, _ in edits:
    if text.count(old) != 1:
        raise SystemExit(f"STOP: anchor {text.count(old)} baar mila: {old[:50]}... Kuch nahi badla.")
for old, new in edits:
    text = text.replace(old, new)
compile(text, "assessments_center.py", "exec")
path.with_name("assessments_center_BEFORE_CHART.py.txt").write_text(path.read_text(encoding="utf-8"), encoding="utf-8")
path.write_text(text, encoding="utf-8")
print("PASS: Student History ka chart ab poora dikhega.")