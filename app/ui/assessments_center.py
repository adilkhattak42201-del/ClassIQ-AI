"""ClassIQ AI - Assessments Center.

One place where a teacher records tests, quizzes, assignments, presentations
and other assessments (for a whole class at once), and where every student's
complete history, chart and records can be viewed - for months and years.

This module only uses the existing marks_manager / student_manager functions,
so it reads and writes the same 08_Marks data as the rest of ClassIQ AI.
"""

import math
import re
import sys
from datetime import date, datetime
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import marks_manager
import student_manager

try:
    from tkcalendar import DateEntry
except Exception:  # tkcalendar missing: a plain date box is used instead
    DateEntry = None


APP_TITLE = "ClassIQ AI - Assessments"

ASSESSMENT_TYPES = [
    "Test", "Quiz", "Assignment", "Presentation", "Assessment",
    "Practical", "Project", "Midterm", "Final",
]

TYPE_CODES = {
    "Test": "TEST", "Quiz": "QUIZ", "Assignment": "ASGN",
    "Presentation": "PRES", "Assessment": "ASMT", "Practical": "PRAC",
    "Project": "PROJ", "Midterm": "MID", "Final": "FIN",
}

MONTHS = [
    "All Months", "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]

MARK_COLUMNS = [
    "Assessment_ID", "Student_ID", "Name", "Type", "Topic", "Total_Marks",
    "Obtained_Marks", "Percentage", "Grade", "Assessment_Date", "Remarks",
]

ACTIVE_VALUES = {"YES", "ACTIVE", "TRUE", "1"}


# =============================================================
# PURE HELPERS (no screen needed - easy to test)
# =============================================================

def clean_text(value):
    """Return a safe stripped string; NaN/None become an empty string."""
    try:
        if value is None or pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    return "" if text.lower() in ("nan", "nat", "none") else text


def parse_number(text):
    """Return a finite float or None."""
    try:
        number = float(str(text).strip())
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def type_code(assessment_type):
    code = TYPE_CODES.get(assessment_type)
    if code:
        return code
    letters = re.sub(r"[^A-Z0-9]", "", clean_text(assessment_type).upper())
    return letters[:5] or "ASMT"


def generate_assessment_id(existing_ids, assessment_type, when):
    """Build an unused ID such as TEST-20261121-01."""
    base = f"{type_code(assessment_type)}-{when:%Y%m%d}"
    used = {clean_text(item).upper() for item in existing_ids}
    number = 1
    while f"{base}-{number:02d}" in used:
        number += 1
    return f"{base}-{number:02d}"


def grade_for(percentage):
    try:
        return marks_manager.calculate_grade(percentage)
    except Exception:
        if percentage >= 90:
            return "A+"
        if percentage >= 80:
            return "A"
        if percentage >= 70:
            return "B"
        if percentage >= 60:
            return "C"
        if percentage >= 50:
            return "D"
        return "F"


def _to_datetime(series):
    try:
        major = int(str(pd.__version__).split(".")[0])
    except (ValueError, IndexError):
        major = 0
    if major >= 2:
        try:
            return pd.to_datetime(series, errors="coerce", format="mixed")
        except (TypeError, ValueError):
            pass
    return pd.to_datetime(series, errors="coerce")


def normalize_marks(frame):
    """Copy marks and add helper columns: _date, _pct, _sid."""
    data = pd.DataFrame() if frame is None else frame.copy()
    for column in MARK_COLUMNS:
        if column not in data.columns:
            data[column] = ""
    total = pd.to_numeric(data["Total_Marks"], errors="coerce")
    obtained = pd.to_numeric(data["Obtained_Marks"], errors="coerce")
    stored = pd.to_numeric(data["Percentage"], errors="coerce")
    calculated = (obtained / total * 100).where(total > 0)
    data["_date"] = _to_datetime(data["Assessment_Date"])
    data["_pct"] = stored.fillna(calculated)
    data["_sid"] = data["Student_ID"].map(lambda v: clean_text(v).upper())
    return data.reset_index(drop=True)


def filter_records(data, student_id=None, assessment_type=None,
                   year=None, month=None, text=None):
    """Filter normalized marks and return newest first."""
    result = data
    if student_id:
        result = result[result["_sid"] == clean_text(student_id).upper()]
    if assessment_type and assessment_type != "All Types":
        wanted = assessment_type.strip().casefold()
        result = result[
            result["Type"].map(lambda v: clean_text(v).casefold()) == wanted
        ]
    if year and year != "All Years":
        result = result[result["_date"].dt.year == int(year)]
    if month and month in MONTHS and month != "All Months":
        result = result[result["_date"].dt.month == MONTHS.index(month)]
    if text and clean_text(text) and not result.empty:
        needle = clean_text(text).casefold()
        columns = ["Assessment_ID", "Student_ID", "Name",
                   "Type", "Topic", "Remarks"]
        joined = result[columns].apply(
            lambda col: col.map(lambda v: clean_text(v).casefold())
        ).agg(" ".join, axis=1)
        result = result[joined.str.contains(needle, regex=False)]
    return result.sort_values("_date", ascending=False, na_position="last")


def summarize(data):
    """Return count, average, highest and latest percentage (or None)."""
    count = len(data)
    valid = data["_pct"].dropna() if count else pd.Series(dtype=float)
    latest = None
    dated = data.dropna(subset=["_date", "_pct"]) if count else data
    if len(dated):
        latest = float(dated.sort_values("_date").iloc[-1]["_pct"])
    return {
        "count": count,
        "average": float(valid.mean()) if len(valid) else None,
        "highest": float(valid.max()) if len(valid) else None,
        "latest": latest,
    }


def format_number(value):
    number = parse_number(value)
    return "" if number is None else f"{number:g}"


def format_percent(value):
    number = parse_number(value)
    return "" if number is None else f"{number:.1f}%"


def active_students(students):
    """Return list of student dicts; hide inactive ones when possible."""
    if students is None or not hasattr(students, "columns") or students.empty:
        return []
    frame = students.copy()
    for column in ("Student_ID", "Name", "Course", "Batch", "Section"):
        if column not in frame.columns:
            frame[column] = ""
    if "Active" in frame.columns:
        flags = frame["Active"].map(lambda v: clean_text(v).upper())
        selected = frame[flags.isin(ACTIVE_VALUES)]
        if not selected.empty:
            frame = selected
    records = []
    seen = set()
    for _, row in frame.iterrows():
        sid = clean_text(row["Student_ID"])
        if not sid or sid.upper() in seen:
            continue
        seen.add(sid.upper())
        records.append({
            "id": sid,
            "name": clean_text(row["Name"]),
            "course": clean_text(row["Course"]),
            "batch": clean_text(row["Batch"]),
            "section": clean_text(row["Section"]),
        })
    records.sort(key=lambda item: item["id"].upper())
    return records


# =============================================================
# WINDOW
# =============================================================

class AssessmentsCenter:

    BG = "#0f172a"
    CARD = "#1e293b"
    INPUT = "#334155"
    TEXT = "#e2e8f0"
    MUTED = "#94a3b8"
    ACCENT = "#38bdf8"
    GOOD = "#22c55e"
    WARN = "#f59e0b"
    BAD = "#ef4444"

    def __init__(self, parent=None, current_user=None):
        self.parent = parent
        self.current_user = current_user
        self.window = tk.Toplevel(parent) if parent is not None else tk.Tk()
        self.window.title(APP_TITLE)
        self.window.geometry("1250x760")
        self.window.minsize(1050, 650)
        self.window.configure(bg=self.BG)

        self.students = pd.DataFrame()
        self.marks = normalize_marks(None)
        self.rows = []
        self._typed = {}
        self._chart_canvas = None

        self._setup_style()
        self._build_header()
        self._build_tabs()
        self.reload_data()

        self.window.protocol("WM_DELETE_WINDOW", self.close_window)
        self.window.after(150, self._maximize)

        if parent is None:
            self.window.mainloop()

    # ---------------------------------------------------------
    # style and small widget helpers
    # ---------------------------------------------------------

    def _maximize(self):
        try:
            self.window.state("zoomed")
        except tk.TclError:
            pass

    def _setup_style(self):
        style = ttk.Style(self.window)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Assess.Treeview", background=self.CARD, foreground=self.TEXT,
            fieldbackground=self.CARD, rowheight=30, borderwidth=0,
            font=("Segoe UI", 9)
        )
        style.configure(
            "Assess.Treeview.Heading", background=self.INPUT,
            foreground="#ffffff", font=("Segoe UI", 9, "bold"), padding=7
        )
        style.map(
            "Assess.Treeview",
            background=[("selected", "#2563eb")],
            foreground=[("selected", "#ffffff")]
        )
        style.configure(
            "Assess.TCombobox", fieldbackground=self.INPUT,
            background=self.INPUT, foreground="#ffffff",
            arrowcolor="#ffffff", padding=5
        )
        style.map(
            "Assess.TCombobox",
            fieldbackground=[("readonly", self.INPUT)],
            foreground=[("readonly", "#ffffff")]
        )
        style.configure("Assess.TNotebook", background=self.BG, borderwidth=0)
        style.configure(
            "Assess.TNotebook.Tab", background=self.CARD,
            foreground="#cbd5e1", padding=(20, 10),
            font=("Segoe UI", 10, "bold")
        )
        style.map(
            "Assess.TNotebook.Tab",
            background=[("selected", "#2563eb")],
            foreground=[("selected", "#ffffff")]
        )

    def _label(self, parent, text, muted=False, size=9, bold=True):
        return tk.Label(
            parent, text=text, bg=parent["bg"],
            fg=self.MUTED if muted else self.TEXT,
            font=("Segoe UI", size, "bold" if bold else "normal")
        )

    def _entry(self, parent, width=20):
        return tk.Entry(
            parent, width=width, bg=self.INPUT, fg="#ffffff",
            insertbackground="#ffffff", relief="flat", bd=0,
            font=("Segoe UI", 10)
        )

    def _combo(self, parent, values, width=18, readonly=True):
        return ttk.Combobox(
            parent, values=list(values), width=width,
            state="readonly" if readonly else "normal",
            style="Assess.TCombobox"
        )

    def _button(self, parent, text, command, color="#334155"):
        return tk.Button(
            parent, text=text, command=command, bg=color, fg="#ffffff",
            activebackground=color, activeforeground="#ffffff",
            relief="flat", bd=0, padx=14, pady=8, cursor="hand2",
            font=("Segoe UI", 9, "bold")
        )

    def _make_date_widget(self, parent):
        if DateEntry is not None:
            try:
                return DateEntry(parent, width=14, date_pattern="yyyy-mm-dd")
            except Exception:
                pass
        widget = self._entry(parent, 14)
        widget.insert(0, date.today().strftime("%Y-%m-%d"))
        return widget

    @staticmethod
    def _read_date(widget):
        """Return a date from a DateEntry or a plain text box, else None."""
        try:
            value = widget.get_date()
            if isinstance(value, datetime):
                value = value.date()
            if isinstance(value, date):
                return value
        except Exception:
            pass
        parsed = pd.to_datetime(str(widget.get()).strip(), errors="coerce")
        return None if pd.isna(parsed) else parsed.date()

    # ---------------------------------------------------------
    # header and tabs
    # ---------------------------------------------------------

    def _build_header(self):
        header = tk.Frame(self.window, bg=self.BG)
        header.pack(fill="x", padx=24, pady=(18, 6))

        left = tk.Frame(header, bg=self.BG)
        left.pack(side="left")
        tk.Label(
            left, text="Assessments", bg=self.BG, fg="#ffffff",
            font=("Segoe UI", 22, "bold")
        ).pack(anchor="w")
        tk.Label(
            left,
            text="Tests, quizzes, assignments and presentations in one place "
                 "- progress is kept for months and years.",
            bg=self.BG, fg=self.MUTED, font=("Segoe UI", 10)
        ).pack(anchor="w", pady=(3, 0))

        self._button(
            header, "\u2190  Back to Dashboard", self.back_to_dashboard,
            "#334155"
        ).pack(side="right")

    def _build_tabs(self):
        self.notebook = ttk.Notebook(self.window, style="Assess.TNotebook")
        self.notebook.pack(fill="both", expand=True, padx=24, pady=(8, 18))

        self.entry_tab = tk.Frame(self.notebook, bg=self.BG)
        self.history_tab = tk.Frame(self.notebook, bg=self.BG)
        self.records_tab = tk.Frame(self.notebook, bg=self.BG)
        self.notebook.add(self.entry_tab, text="  Class Entry  ")
        self.notebook.add(self.history_tab, text="  Student History  ")
        self.notebook.add(self.records_tab, text="  All Records  ")

        self._build_entry_tab()
        self._build_history_tab()
        self._build_records_tab()

    # ---------------------------------------------------------
    # data loading
    # ---------------------------------------------------------

    def reload_data(self):
        try:
            students = student_manager.load_students()
            if isinstance(students, list):
                students = pd.DataFrame(students)
        except Exception as exc:
            messagebox.showerror(
                "Student Data Error",
                f"Unable to load students.\n\n{exc}", parent=self.window
            )
            students = pd.DataFrame()
        self.students = (
            students.copy() if hasattr(students, "columns") else pd.DataFrame()
        )

        try:
            marks = marks_manager.load_marks()
        except Exception as exc:
            messagebox.showerror(
                "Marks Data Error",
                f"Unable to load marks.\n\n{exc}", parent=self.window
            )
            marks = None
        self.marks = normalize_marks(marks)

        self._refresh_class_filters()
        self._render_student_rows()
        self._refresh_assessment_id()
        self._refresh_history_choices()
        self.refresh_history()
        self._refresh_record_choices()
        self.refresh_records()

    def _year_choices(self):
        years = set()
        if not self.marks.empty:
            years.update(
                int(y) for y in self.marks["_date"].dt.year.dropna().unique()
            )
        years.add(date.today().year)
        return ["All Years"] + [str(y) for y in sorted(years, reverse=True)]

    def _type_choices(self):
        found = []
        if not self.marks.empty:
            for value in self.marks["Type"].map(clean_text):
                if value and value not in found:
                    found.append(value)
        for item in ASSESSMENT_TYPES:
            if item not in found:
                found.append(item)
        return ["All Types"] + found

    # =========================================================
    # TAB 1 - CLASS ENTRY
    # =========================================================

    def _build_entry_tab(self):
        tab = self.entry_tab

        form = tk.Frame(tab, bg=self.CARD)
        form.pack(fill="x", padx=14, pady=(14, 8))

        names = ["Type", "Topic / Title", "Date", "Total Marks",
                 "Assessment ID (auto)"]
        for column, text in enumerate(names):
            self._label(form, text, muted=True).grid(
                row=0, column=column, sticky="w",
                padx=(16, 8), pady=(12, 3)
            )

        self.entry_type = self._combo(form, ASSESSMENT_TYPES, 18)
        self.entry_type.set("Test")
        self.entry_type.grid(row=1, column=0, sticky="w",
                             padx=(16, 8), pady=(0, 14))
        self.entry_type.bind(
            "<<ComboboxSelected>>", lambda e: self._refresh_assessment_id()
        )

        self.entry_topic = self._entry(form, 32)
        self.entry_topic.grid(row=1, column=1, sticky="w",
                              padx=(16, 8), pady=(0, 14), ipady=6)

        self.entry_date = self._make_date_widget(form)
        self.entry_date.grid(row=1, column=2, sticky="w",
                             padx=(16, 8), pady=(0, 14))
        self.entry_date.bind(
            "<<DateEntrySelected>>", lambda e: self._refresh_assessment_id()
        )
        self.entry_date.bind(
            "<FocusOut>", lambda e: self._refresh_assessment_id()
        )

        self.entry_total = self._entry(form, 10)
        self.entry_total.insert(0, "100")
        self.entry_total.grid(row=1, column=3, sticky="w",
                              padx=(16, 8), pady=(0, 14), ipady=6)
        self.entry_total.bind(
            "<KeyRelease>", lambda e: self._update_all_percentages()
        )

        self.assessment_id_var = tk.StringVar(master=self.window)
        self.entry_id = tk.Entry(
            form, textvariable=self.assessment_id_var, width=22,
            state="readonly", readonlybackground=self.INPUT,
            fg=self.ACCENT, relief="flat", bd=0, font=("Segoe UI", 10, "bold")
        )
        self.entry_id.grid(row=1, column=4, sticky="w",
                           padx=(16, 16), pady=(0, 14), ipady=6)

        filters = tk.Frame(tab, bg=self.CARD)
        filters.pack(fill="x", padx=14, pady=(0, 8))

        self.filter_course = self._combo(filters, ["All"], 22)
        self.filter_batch = self._combo(filters, ["All"], 14)
        self.filter_section = self._combo(filters, ["All"], 10)
        for column, (text, widget) in enumerate((
            ("Course", self.filter_course),
            ("Batch", self.filter_batch),
            ("Section", self.filter_section),
        )):
            self._label(filters, text, muted=True).grid(
                row=0, column=column, sticky="w", padx=(16, 8), pady=(10, 3)
            )
            widget.set("All")
            widget.grid(row=1, column=column, sticky="w",
                        padx=(16, 8), pady=(0, 12))
            widget.bind(
                "<<ComboboxSelected>>", lambda e: self._render_student_rows()
            )

        self._label(filters, "Find student", muted=True).grid(
            row=0, column=3, sticky="w", padx=(16, 8), pady=(10, 3)
        )
        self.filter_text = self._entry(filters, 26)
        self.filter_text.grid(row=1, column=3, sticky="w",
                              padx=(16, 8), pady=(0, 12), ipady=5)
        self.filter_text.bind(
            "<KeyRelease>", lambda e: self._render_student_rows()
        )

        # scrollable student list
        holder = tk.Frame(tab, bg=self.CARD)
        holder.pack(fill="both", expand=True, padx=14, pady=(0, 8))

        self.list_canvas = tk.Canvas(
            holder, bg=self.CARD, highlightthickness=0
        )
        scrollbar = ttk.Scrollbar(
            holder, orient="vertical", command=self.list_canvas.yview
        )
        self.list_canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.list_canvas.pack(side="left", fill="both", expand=True)

        self.list_inner = tk.Frame(self.list_canvas, bg=self.CARD)
        self._list_window = self.list_canvas.create_window(
            (0, 0), window=self.list_inner, anchor="nw"
        )
        self.list_inner.bind(
            "<Configure>",
            lambda e: self.list_canvas.configure(
                scrollregion=self.list_canvas.bbox("all")
            )
        )
        self.list_canvas.bind(
            "<Configure>",
            lambda e: self.list_canvas.itemconfigure(
                self._list_window, width=e.width
            )
        )
        self._bind_wheel(self.list_canvas)
        self._bind_wheel(self.list_inner)

        bar = tk.Frame(tab, bg=self.BG)
        bar.pack(fill="x", padx=14, pady=(0, 10))

        self.entry_summary_var = tk.StringVar(master=self.window, value="")
        tk.Label(
            bar, textvariable=self.entry_summary_var, bg=self.BG,
            fg=self.MUTED, font=("Segoe UI", 10, "bold")
        ).pack(side="left")

        self._button(
            bar, "Save All Marks", self.save_class_entry, "#16a34a"
        ).pack(side="right")
        self._button(
            bar, "Clear Marks", self.clear_class_entry, "#475569"
        ).pack(side="right", padx=(0, 8))

    def _bind_wheel(self, widget):
        """Scroll the student list with the mouse wheel (this widget only)."""
        def on_wheel(event):
            delta = getattr(event, "delta", 0)
            if delta:
                steps = int(-delta / 120) or (-1 if delta > 0 else 1)
                self.list_canvas.yview_scroll(steps, "units")
            return "break"
        widget.bind("<MouseWheel>", on_wheel)

    def _refresh_class_filters(self):
        records = active_students(self.students)
        for widget, key in (
            (self.filter_course, "course"),
            (self.filter_batch, "batch"),
            (self.filter_section, "section"),
        ):
            current = widget.get() or "All"
            values = sorted({item[key] for item in records if item[key]})
            widget.configure(values=["All"] + values)
            widget.set(current if current in ["All"] + values else "All")

    def _entry_students(self):
        course = self.filter_course.get() or "All"
        batch = self.filter_batch.get() or "All"
        section = self.filter_section.get() or "All"
        needle = clean_text(self.filter_text.get()).casefold()
        result = []
        for item in active_students(self.students):
            if course != "All" and item["course"] != course:
                continue
            if batch != "All" and item["batch"] != batch:
                continue
            if section != "All" and item["section"] != section:
                continue
            if needle and needle not in (
                item["id"] + " " + item["name"]
            ).casefold():
                continue
            result.append(item)
        return result

    def _capture_typed(self):
        for row in self.rows:
            obtained = row["obtained"].get().strip()
            remarks = row["remarks"].get().strip()
            if obtained or remarks:
                self._typed[row["sid"].upper()] = (obtained, remarks)
            else:
                self._typed.pop(row["sid"].upper(), None)

    def _render_student_rows(self):
        try:
            self._capture_typed()
        except Exception:
            pass

        for child in self.list_inner.winfo_children():
            child.destroy()
        self.rows = []

        headers = ["Student ID", "Student Name", "Obtained Marks", "%",
                   "Remarks (optional)"]
        for column, text in enumerate(headers):
            tk.Label(
                self.list_inner, text=text, bg=self.INPUT, fg="#ffffff",
                font=("Segoe UI", 9, "bold"), padx=10, pady=8, anchor="w"
            ).grid(row=0, column=column, sticky="ew", padx=1, pady=(0, 2))
        self.list_inner.grid_columnconfigure(1, weight=1)
        self.list_inner.grid_columnconfigure(4, weight=2)

        students = self._entry_students()
        if not students:
            tk.Label(
                self.list_inner,
                text="No students found for this selection.",
                bg=self.CARD, fg=self.MUTED, font=("Segoe UI", 10),
                pady=20
            ).grid(row=1, column=0, columnspan=5)

        for index, item in enumerate(students, start=1):
            id_label = tk.Label(
                self.list_inner, text=item["id"], bg=self.CARD,
                fg=self.ACCENT, font=("Segoe UI", 10, "bold"), anchor="w"
            )
            id_label.grid(row=index, column=0, sticky="w",
                          padx=(12, 8), pady=3)
            name_label = tk.Label(
                self.list_inner, text=item["name"], bg=self.CARD,
                fg=self.TEXT, font=("Segoe UI", 10), anchor="w"
            )
            name_label.grid(row=index, column=1, sticky="w", padx=8, pady=3)

            obtained = self._entry(self.list_inner, 12)
            obtained.grid(row=index, column=2, sticky="w",
                          padx=8, pady=3, ipady=4)
            pct_label = tk.Label(
                self.list_inner, text="", width=9, bg=self.CARD,
                fg=self.MUTED, font=("Segoe UI", 10, "bold")
            )
            pct_label.grid(row=index, column=3, sticky="w", padx=8, pady=3)
            remarks = self._entry(self.list_inner, 34)
            remarks.grid(row=index, column=4, sticky="ew",
                         padx=(8, 12), pady=3, ipady=4)

            row = {
                "sid": item["id"], "name": item["name"],
                "obtained": obtained, "remarks": remarks, "pct": pct_label,
            }
            self.rows.append(row)

            typed = self._typed.get(item["id"].upper())
            if typed:
                obtained.insert(0, typed[0])
                remarks.insert(0, typed[1])

            obtained.bind(
                "<KeyRelease>", lambda e, r=row: self._update_percentage(r)
            )
            for widget in (id_label, name_label, pct_label, obtained, remarks):
                self._bind_wheel(widget)

        self._update_all_percentages()

    def _percentage_of(self, row):
        """Return (text, color) for a row's percentage label."""
        text = row["obtained"].get().strip()
        if not text:
            return "", self.MUTED, None
        total = parse_number(self.entry_total.get())
        value = parse_number(text)
        if value is None or total is None or total <= 0 or value < 0 \
                or value > total:
            return "Invalid", self.BAD, None
        pct = value / total * 100
        color = self.GOOD if pct >= 80 else self.WARN if pct >= 50 else self.BAD
        return f"{pct:.1f}%", color, pct

    def _update_percentage(self, row):
        text, color, _ = self._percentage_of(row)
        row["pct"].config(text=text, fg=color)
        self._update_entry_summary()

    def _update_all_percentages(self):
        for row in self.rows:
            text, color, _ = self._percentage_of(row)
            row["pct"].config(text=text, fg=color)
        self._update_entry_summary()

    def _update_entry_summary(self):
        entered = 0
        values = []
        for row in self.rows:
            if row["obtained"].get().strip():
                entered += 1
                _, _, pct = self._percentage_of(row)
                if pct is not None:
                    values.append(pct)
        text = f"{entered} of {len(self.rows)} students entered"
        if values:
            text += f"   |   Class average: {sum(values) / len(values):.1f}%"
        self.entry_summary_var.set(text)

    def _entry_date(self):
        return self._read_date(self.entry_date)

    def _refresh_assessment_id(self):
        when = self._entry_date() or date.today()
        assessment_type = self.entry_type.get().strip() or "Assessment"
        self.assessment_id_var.set(
            generate_assessment_id(
                self.marks["Assessment_ID"], assessment_type, when
            )
        )

    def _existing_students(self, assessment_type, topic, when):
        """Students who already have this type + topic recorded that day."""
        if self.marks.empty:
            return set()
        same = self.marks[
            (self.marks["Type"].map(lambda v: clean_text(v).casefold())
             == assessment_type.casefold())
            & (self.marks["Topic"].map(lambda v: clean_text(v).casefold())
               == topic.casefold())
            & (self.marks["_date"].dt.date == when)
        ]
        return set(same["_sid"])

    def clear_class_entry(self):
        for row in self.rows:
            row["obtained"].delete(0, tk.END)
            row["remarks"].delete(0, tk.END)
        self._typed = {}
        self._update_all_percentages()

    def save_class_entry(self):
        assessment_type = self.entry_type.get().strip()
        topic = self.entry_topic.get().strip()
        total = parse_number(self.entry_total.get())
        when = self._entry_date()

        if not assessment_type:
            messagebox.showwarning(
                "Type Required", "Please choose the assessment type.",
                parent=self.window)
            return
        if not topic:
            messagebox.showwarning(
                "Topic Required", "Please enter the topic or title.",
                parent=self.window)
            return
        if total is None or total <= 0:
            messagebox.showwarning(
                "Total Marks", "Total Marks must be a number above zero.",
                parent=self.window)
            return
        if when is None:
            messagebox.showwarning(
                "Date", "Please choose a valid date.", parent=self.window)
            return

        assessment_id = self.assessment_id_var.get().strip() or \
            generate_assessment_id(
                self.marks["Assessment_ID"], assessment_type, when)

        entries, problems = [], []
        for row in self.rows:
            text = row["obtained"].get().strip()
            if not text:
                continue
            value = parse_number(text)
            if value is None or value < 0 or value > total:
                problems.append(f"{row['sid']} - {row['name']}: '{text}'")
            else:
                entries.append((row, value))

        if problems:
            shown = "\n".join(problems[:8])
            more = f"\n...and {len(problems) - 8} more" if len(problems) > 8 else ""
            messagebox.showwarning(
                "Check These Marks",
                f"Marks must be numbers from 0 to {total:g}:\n\n{shown}{more}",
                parent=self.window)
            return

        if not entries:
            messagebox.showinfo(
                "Nothing to Save",
                "Enter obtained marks for at least one student.",
                parent=self.window)
            return

        already = self._existing_students(assessment_type, topic, when)
        to_save = [(r, v) for r, v in entries if r["sid"].upper() not in already]
        skipped = len(entries) - len(to_save)

        if not to_save:
            messagebox.showinfo(
                "Already Recorded",
                "All of these students already have this topic recorded "
                "on this date. Nothing was saved.",
                parent=self.window)
            return

        average = sum(v for _, v in to_save) / len(to_save) / total * 100
        message = (
            f"Save marks for {len(to_save)} student(s)?\n\n"
            f"Type: {assessment_type}\nTopic: {topic}\n"
            f"Date: {when:%Y-%m-%d}\nTotal marks: {total:g}\n"
            f"Class average: {average:.1f}%"
        )
        if skipped:
            message += f"\n\n{skipped} student(s) already recorded will be skipped."
        if not messagebox.askyesno("Confirm Save", message, parent=self.window):
            return

        date_text = when.strftime("%Y-%m-%d")
        saved, failed = 0, []
        for row, value in to_save:
            try:
                result = marks_manager.add_marks(
                    assessment_id, row["sid"], assessment_type, topic,
                    total, value, date_text, row["remarks"].get().strip()
                )
                ok = result[0] if isinstance(result, tuple) else bool(result)
                note = result[1] if isinstance(result, tuple) \
                    and len(result) > 1 else ""
            except Exception as exc:
                ok, note = False, str(exc)

            if ok:
                saved += 1
                row["obtained"].delete(0, tk.END)
                row["remarks"].delete(0, tk.END)
                self._typed.pop(row["sid"].upper(), None)
            else:
                failed.append(f"{row['sid']}: {note or 'could not be saved'}")

        summary = f"{saved} student(s) saved."
        if skipped:
            summary += f"\n{skipped} skipped (already recorded)."
        if failed:
            summary += "\n\nNot saved:\n" + "\n".join(failed[:8])
            if len(failed) > 8:
                summary += f"\n...and {len(failed) - 8} more"

        (messagebox.showwarning if failed else messagebox.showinfo)(
            "Save Result", summary, parent=self.window)

        self.reload_data()

    # =========================================================
    # shared table helpers
    # =========================================================

    def _make_table(self, parent, columns, widths, height=8):
        frame = tk.Frame(parent, bg=self.CARD)
        tree = ttk.Treeview(
            frame, columns=columns, show="headings", height=height,
            style="Assess.Treeview"
        )
        for column in columns:
            tree.heading(column, text=column)
            tree.column(
                column, width=widths.get(column, 100), minwidth=60,
                anchor="w" if column in ("Student", "Topic", "Remarks")
                else "center"
            )
        y_scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(
            yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set
        )
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        tree.record_keys = {}
        return frame, tree

    def _fill_table(self, tree, data, include_student):
        for item in tree.get_children():
            tree.delete(item)
        tree.record_keys = {}
        for index, row in data.iterrows():
            date_value = row["_date"]
            date_text = "" if pd.isna(date_value) \
                else date_value.strftime("%Y-%m-%d")
            values = [
                date_text, clean_text(row["Type"]), clean_text(row["Topic"]),
                clean_text(row["Assessment_ID"]),
                format_number(row["Total_Marks"]),
                format_number(row["Obtained_Marks"]),
                format_percent(row["_pct"]), clean_text(row["Grade"]),
                clean_text(row["Remarks"]),
            ]
            if include_student:
                values.insert(
                    0, f"{clean_text(row['Student_ID'])} - "
                       f"{clean_text(row['Name'])}"
                )
            iid = str(index)
            tree.insert("", "end", iid=iid, values=values)
            tree.record_keys[iid] = (
                clean_text(row["Assessment_ID"]), clean_text(row["Student_ID"])
            )

    def _selected_record(self, tree):
        selection = tree.selection()
        if not selection:
            messagebox.showinfo(
                "Select a Record",
                "Please select a record in the table first.",
                parent=self.window)
            return None
        iid = selection[0]
        try:
            return int(iid), tree.record_keys[iid]
        except (KeyError, ValueError):
            messagebox.showerror(
                "Record Not Found",
                "Could not identify the selected record. Press Refresh.",
                parent=self.window)
            return None

    def _export_table(self, tree, default_name):
        rows = [tree.item(i, "values") for i in tree.get_children()]
        if not rows:
            messagebox.showinfo(
                "Export", "There are no records to export.",
                parent=self.window)
            return
        path = filedialog.asksaveasfilename(
            parent=self.window, title="Export Records",
            defaultextension=".csv", filetypes=[("CSV (Excel)", "*.csv")],
            initialfile=default_name
        )
        if not path:
            return
        try:
            headings = [tree.heading(c, "text") for c in tree["columns"]]
            pd.DataFrame(rows, columns=headings).to_csv(
                path, index=False, encoding="utf-8-sig")
            messagebox.showinfo(
                "Export Complete", f"Saved:\n{path}", parent=self.window)
        except Exception as exc:
            messagebox.showerror(
                "Export Failed", f"Could not save the file.\n\n{exc}",
                parent=self.window)

    # ---------------------------------------------------------
    # edit / delete (shared by both tables)
    # ---------------------------------------------------------

    def _edit_record(self, tree):
        picked = self._selected_record(tree)
        if picked is None:
            return
        index, (old_id, old_sid) = picked
        if index not in self.marks.index:
            messagebox.showerror(
                "Record Not Found", "Press Refresh and try again.",
                parent=self.window)
            return
        record = self.marks.loc[index]

        dialog = tk.Toplevel(self.window)
        dialog.title("Edit Assessment")
        dialog.geometry("460x520")
        dialog.resizable(False, False)
        dialog.configure(bg=self.CARD)
        try:
            dialog.transient(self.window)
            dialog.grab_set()
        except tk.TclError:
            pass

        tk.Label(
            dialog,
            text=f"{old_id}   |   {clean_text(record['Name'])} ({old_sid})",
            bg=self.CARD, fg=self.ACCENT, font=("Segoe UI", 10, "bold")
        ).pack(anchor="w", padx=20, pady=(18, 10))

        form = tk.Frame(dialog, bg=self.CARD)
        form.pack(fill="x", padx=20)

        def field(text):
            self._label(form, text, muted=True).pack(anchor="w", pady=(6, 2))

        field("Type")
        type_values = list(ASSESSMENT_TYPES)
        current_type = clean_text(record["Type"])
        if current_type and current_type not in type_values:
            type_values.append(current_type)
        type_box = self._combo(form, type_values, 30)
        type_box.set(current_type)
        type_box.pack(fill="x")

        field("Topic / Title")
        topic_box = self._entry(form, 30)
        topic_box.insert(0, clean_text(record["Topic"]))
        topic_box.pack(fill="x", ipady=5)

        field("Total Marks")
        total_box = self._entry(form, 30)
        total_box.insert(0, format_number(record["Total_Marks"]))
        total_box.pack(fill="x", ipady=5)

        field("Obtained Marks")
        obtained_box = self._entry(form, 30)
        obtained_box.insert(0, format_number(record["Obtained_Marks"]))
        obtained_box.pack(fill="x", ipady=5)

        field("Date")
        date_box = self._make_date_widget(form)
        if not pd.isna(record["_date"]):
            try:
                date_box.set_date(record["_date"].date())
            except Exception:
                date_box.delete(0, tk.END)
                date_box.insert(0, record["_date"].strftime("%Y-%m-%d"))
        date_box.pack(fill="x")

        field("Remarks")
        remarks_box = self._entry(form, 30)
        remarks_box.insert(0, clean_text(record["Remarks"]))
        remarks_box.pack(fill="x", ipady=5)

        def save():
            total = parse_number(total_box.get())
            obtained = parse_number(obtained_box.get())
            when = self._read_date(date_box)
            if not type_box.get().strip() or not topic_box.get().strip():
                messagebox.showwarning(
                    "Missing Information", "Type and Topic are required.",
                    parent=dialog)
                return
            if total is None or total <= 0 or obtained is None \
                    or obtained < 0 or obtained > total:
                messagebox.showwarning(
                    "Invalid Marks",
                    "Total must be above zero and obtained marks must be "
                    "between 0 and the total.", parent=dialog)
                return
            if when is None:
                messagebox.showwarning(
                    "Date", "Please enter a valid date.", parent=dialog)
                return
            try:
                result = marks_manager.edit_marks(
                    old_id.strip().upper(), old_sid.strip().upper(),
                    type_box.get().strip(), topic_box.get().strip(),
                    total, obtained, when.strftime("%Y-%m-%d"),
                    remarks_box.get().strip()
                )
                ok = result[0] if isinstance(result, tuple) else bool(result)
                note = result[1] if isinstance(result, tuple) \
                    and len(result) > 1 else ""
            except Exception as exc:
                ok, note = False, str(exc)
            if not ok:
                messagebox.showwarning(
                    "Not Saved", note or "The record could not be updated.",
                    parent=dialog)
                return
            dialog.destroy()
            self.reload_data()
            messagebox.showinfo(
                "Saved", "The record was updated.", parent=self.window)

        buttons = tk.Frame(dialog, bg=self.CARD)
        buttons.pack(fill="x", padx=20, pady=18)
        self._button(buttons, "Save Changes", save, "#16a34a").pack(side="left")
        self._button(
            buttons, "Cancel", dialog.destroy, "#475569"
        ).pack(side="left", padx=8)

    def _delete_record(self, tree):
        picked = self._selected_record(tree)
        if picked is None:
            return
        index, (assessment_id, student_id) = picked
        name = ""
        if index in self.marks.index:
            name = clean_text(self.marks.loc[index]["Name"])
        if not messagebox.askyesno(
            "Delete Record",
            f"Delete {assessment_id} for {name or student_id}?\n\n"
            "Only this one record is removed. The student is not deleted.",
            icon="warning", parent=self.window
        ):
            return
        try:
            result = marks_manager.delete_marks(assessment_id, student_id)
            ok = result[0] if isinstance(result, tuple) else bool(result)
            note = result[1] if isinstance(result, tuple) \
                and len(result) > 1 else ""
        except Exception as exc:
            ok, note = False, str(exc)
        if not ok:
            messagebox.showerror(
                "Delete Failed", note or "The record could not be deleted.",
                parent=self.window)
            return
        self.reload_data()
        messagebox.showinfo(
            "Deleted", note or "The record was deleted.", parent=self.window)

    # =========================================================
    # TAB 2 - STUDENT HISTORY
    # =========================================================

    def _build_history_tab(self):
        tab = self.history_tab

        top = tk.Frame(tab, bg=self.CARD)
        top.pack(fill="x", padx=14, pady=(14, 8))

        self.hist_student = self._combo(top, [], 34)
        self.hist_type = self._combo(top, ["All Types"], 16)
        self.hist_year = self._combo(top, ["All Years"], 12)
        self.hist_month = self._combo(top, MONTHS, 14)
        for column, (text, widget) in enumerate((
            ("Student", self.hist_student), ("Type", self.hist_type),
            ("Year", self.hist_year), ("Month", self.hist_month),
        )):
            self._label(top, text, muted=True).grid(
                row=0, column=column, sticky="w", padx=(16, 8), pady=(10, 3))
            widget.grid(row=1, column=column, sticky="w",
                        padx=(16, 8), pady=(0, 12))
            widget.bind(
                "<<ComboboxSelected>>", lambda e: self.refresh_history())
        self.hist_type.set("All Types")
        self.hist_year.set("All Years")
        self.hist_month.set("All Months")

        buttons = tk.Frame(top, bg=self.CARD)
        buttons.grid(row=1, column=4, sticky="e", padx=16, pady=(0, 12))
        self._button(buttons, "Edit Selected",
                     lambda: self._edit_record(self.hist_tree),
                     "#2563eb").pack(side="left", padx=3)
        self._button(buttons, "Delete Selected",
                     lambda: self._delete_record(self.hist_tree),
                     "#dc2626").pack(side="left", padx=3)
        self._button(buttons, "Export CSV",
                     lambda: self._export_table(
                         self.hist_tree, "Student_History.csv"),
                     "#7c3aed").pack(side="left", padx=3)
        top.grid_columnconfigure(4, weight=1)

        cards = tk.Frame(tab, bg=self.BG)
        cards.pack(fill="x", padx=14, pady=(0, 8))
        self.hist_cards = {}
        for title in ("ASSESSMENTS", "AVERAGE", "HIGHEST", "LATEST"):
            card = tk.Frame(cards, bg=self.CARD)
            card.pack(side="left", fill="x", expand=True, padx=(0, 8))
            tk.Label(card, text=title, bg=self.CARD, fg=self.MUTED,
                     font=("Segoe UI", 8, "bold")).pack(
                anchor="w", padx=14, pady=(10, 0))
            value = tk.Label(card, text="-", bg=self.CARD, fg=self.ACCENT,
                             font=("Segoe UI", 18, "bold"))
            value.pack(anchor="w", padx=14, pady=(0, 10))
            self.hist_cards[title] = value

        columns = ("Date", "Type", "Topic", "Assessment ID", "Total",
                   "Obtained", "Percentage", "Grade", "Remarks")
        widths = {"Date": 95, "Type": 100, "Topic": 200,
                  "Assessment ID": 150, "Total": 70, "Obtained": 80,
                  "Percentage": 90, "Grade": 60, "Remarks": 220}
        frame, self.hist_tree = self._make_table(tab, columns, widths, 5)
        frame.pack(fill="x", padx=14, pady=(0, 8))

        chart_box = tk.Frame(tab, bg=self.CARD, height=230)
        chart_box.pack_propagate(False)
        chart_box.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        tk.Label(chart_box, text="PROGRESS OVER TIME", bg=self.CARD,
                 fg=self.MUTED, font=("Segoe UI", 8, "bold")).pack(
            anchor="w", padx=14, pady=(10, 0))
        self.chart_frame = tk.Frame(chart_box, bg=self.CARD)
        self.chart_frame.pack(fill="both", expand=True, padx=8, pady=6)

    def _history_student_values(self):
        names = {}
        for item in active_students(self.students):
            names[item["id"].upper()] = (item["id"], item["name"])
        if not self.marks.empty:
            for _, row in self.marks.iterrows():
                key = row["_sid"]
                if key and key not in names:
                    names[key] = (clean_text(row["Student_ID"]),
                                  clean_text(row["Name"]))
        values = [f"{sid} - {name}" for sid, name in names.values()]
        return sorted(values, key=lambda v: v.upper())

    def _refresh_history_choices(self):
        values = self._history_student_values()
        current = self.hist_student.get()
        self.hist_student.configure(values=values)
        if current in values:
            self.hist_student.set(current)
        elif values:
            self.hist_student.set(values[0])
        else:
            self.hist_student.set("")
        self.hist_type.configure(values=self._type_choices())
        self.hist_year.configure(values=self._year_choices())

    def refresh_history(self):
        selected = self.hist_student.get().strip()
        student_id = selected.split(" - ", 1)[0].strip() if selected else ""
        if student_id:
            data = filter_records(
                self.marks, student_id=student_id,
                assessment_type=self.hist_type.get(),
                year=self.hist_year.get(), month=self.hist_month.get()
            )
        else:
            data = self.marks.iloc[0:0]

        self._fill_table(self.hist_tree, data, include_student=False)

        stats = summarize(data)
        self.hist_cards["ASSESSMENTS"].config(text=str(stats["count"]))
        for title, key in (("AVERAGE", "average"), ("HIGHEST", "highest"),
                           ("LATEST", "latest")):
            self.hist_cards[title].config(
                text=format_percent(stats[key]) or "-")
        self._draw_history_chart(data)

    def _draw_history_chart(self, data):
        for child in self.chart_frame.winfo_children():
            child.destroy()
        self._chart_canvas = None

        points = data.dropna(subset=["_date", "_pct"]).sort_values("_date")
        if points.empty:
            tk.Label(
                self.chart_frame,
                text="No dated marks to draw yet. Add assessments in "
                     "'Class Entry'.",
                bg=self.CARD, fg=self.MUTED, font=("Segoe UI", 10)
            ).pack(pady=30)
            return

        try:
            from matplotlib.figure import Figure
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        except Exception:
            tk.Label(
                self.chart_frame, text="The chart needs matplotlib.",
                bg=self.CARD, fg=self.MUTED, font=("Segoe UI", 10)
            ).pack(pady=30)
            return

        figure = Figure(figsize=(8.5, 2.2), dpi=100, facecolor=self.CARD)
        axis = figure.add_subplot(111)
        axis.set_facecolor(self.CARD)
        axis.plot(
            points["_date"], points["_pct"], color=self.ACCENT,
            linewidth=2, marker="o", markersize=5, markerfacecolor="#ffffff"
        )
        axis.axhline(50, color=self.MUTED, linestyle="--", linewidth=0.8)
        axis.set_ylim(0, 105)
        axis.set_ylabel("Percentage", color=self.MUTED, fontsize=8)
        axis.tick_params(colors=self.MUTED, labelsize=8)
        axis.grid(axis="y", color=self.INPUT, linestyle="--", linewidth=0.5)
        for side in ("top", "right"):
            axis.spines[side].set_visible(False)
        for side in ("left", "bottom"):
            axis.spines[side].set_color(self.INPUT)
        figure.autofmt_xdate()
        figure.tight_layout(pad=1.0)

        canvas = FigureCanvasTkAgg(figure, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        self._chart_canvas = canvas

    # =========================================================
    # TAB 3 - ALL RECORDS
    # =========================================================

    def _build_records_tab(self):
        tab = self.records_tab

        top = tk.Frame(tab, bg=self.CARD)
        top.pack(fill="x", padx=14, pady=(14, 8))

        self.rec_type = self._combo(top, ["All Types"], 16)
        self.rec_year = self._combo(top, ["All Years"], 12)
        self.rec_month = self._combo(top, MONTHS, 14)
        for column, (text, widget) in enumerate((
            ("Type", self.rec_type), ("Year", self.rec_year),
            ("Month", self.rec_month),
        )):
            self._label(top, text, muted=True).grid(
                row=0, column=column, sticky="w", padx=(16, 8), pady=(10, 3))
            widget.grid(row=1, column=column, sticky="w",
                        padx=(16, 8), pady=(0, 12))
            widget.bind(
                "<<ComboboxSelected>>", lambda e: self.refresh_records())
        self.rec_type.set("All Types")
        self.rec_year.set("All Years")
        self.rec_month.set("All Months")

        self._label(top, "Search", muted=True).grid(
            row=0, column=3, sticky="w", padx=(16, 8), pady=(10, 3))
        self.rec_text = self._entry(top, 28)
        self.rec_text.grid(row=1, column=3, sticky="w",
                           padx=(16, 8), pady=(0, 12), ipady=5)
        self.rec_text.bind("<KeyRelease>", lambda e: self.refresh_records())

        buttons = tk.Frame(top, bg=self.CARD)
        buttons.grid(row=1, column=4, sticky="e", padx=16, pady=(0, 12))
        self._button(buttons, "Edit Selected",
                     lambda: self._edit_record(self.rec_tree),
                     "#2563eb").pack(side="left", padx=3)
        self._button(buttons, "Delete Selected",
                     lambda: self._delete_record(self.rec_tree),
                     "#dc2626").pack(side="left", padx=3)
        self._button(buttons, "Export CSV",
                     lambda: self._export_table(
                         self.rec_tree, "All_Assessments.csv"),
                     "#7c3aed").pack(side="left", padx=3)
        self._button(buttons, "Refresh", self.reload_data,
                     "#475569").pack(side="left", padx=3)
        top.grid_columnconfigure(4, weight=1)

        self.rec_count_var = tk.StringVar(master=self.window, value="")
        tk.Label(tab, textvariable=self.rec_count_var, bg=self.BG,
                 fg=self.MUTED, font=("Segoe UI", 9, "bold")).pack(
            anchor="w", padx=16, pady=(0, 4))

        columns = ("Student", "Date", "Type", "Topic", "Assessment ID",
                   "Total", "Obtained", "Percentage", "Grade", "Remarks")
        widths = {"Student": 200, "Date": 95, "Type": 100, "Topic": 190,
                  "Assessment ID": 150, "Total": 70, "Obtained": 80,
                  "Percentage": 90, "Grade": 60, "Remarks": 200}
        frame, self.rec_tree = self._make_table(tab, columns, widths, 16)
        frame.pack(fill="both", expand=True, padx=14, pady=(0, 12))

    def _refresh_record_choices(self):
        self.rec_type.configure(values=self._type_choices())
        self.rec_year.configure(values=self._year_choices())

    def refresh_records(self):
        data = filter_records(
            self.marks, assessment_type=self.rec_type.get(),
            year=self.rec_year.get(), month=self.rec_month.get(),
            text=self.rec_text.get()
        )
        self._fill_table(self.rec_tree, data, include_student=True)
        self.rec_count_var.set(
            f"Showing {len(data)} of {len(self.marks)} records")

    # =========================================================
    # closing
    # =========================================================

    def back_to_dashboard(self):
        self.window.destroy()
        if self.parent is not None:
            try:
                self.parent.deiconify()
                self.parent.lift()
                self.parent.focus_force()
            except tk.TclError:
                pass

    def close_window(self):
        self.back_to_dashboard()


def open_assessments_center(parent=None, current_user=None):
    return AssessmentsCenter(parent, current_user=current_user)


if __name__ == "__main__":
    AssessmentsCenter()
