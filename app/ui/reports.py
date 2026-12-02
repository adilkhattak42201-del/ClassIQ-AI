import sys
import json
import os
from pathlib import Path
import sys

import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    Image as RLImage
)


PROJECT_ROOT = Path(__file__).resolve().parents[2]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


EXCEL_FILE = Path(os.environ.get("CLASSIQ_EXCEL_FILE", str(PROJECT_ROOT / "data" / "SMARTCLASS_AI.xlsx"))).resolve()
REPORT_STATE_FILE = PROJECT_ROOT / "data" / "reports_state.json"
ACADEMIC_YEAR_FILE = PROJECT_ROOT / "data" / "classiq_selected_academic_year.txt"


def get_selected_academic_year():
    try:
        year = ACADEMIC_YEAR_FILE.read_text(encoding="utf-8").strip()
        if year.isdigit() and 2026 <= int(year) <= 2090:
            return year
    except OSError:
        pass
    return str(pd.Timestamp.now().year)


def _filter_report_year(df, date_column):
    df = df.copy()
    selected_year = get_selected_academic_year()

    if "Academic_Year" not in df.columns:
        df["Academic_Year"] = ""

    years = df["Academic_Year"].fillna("").astype(str).str.strip()
    missing = years.eq("")

    if date_column in df.columns:
        dates = pd.to_datetime(df[date_column], errors="coerce")
        valid = missing & dates.notna()
        years.loc[valid] = dates.loc[valid].dt.year.astype(int).astype(str)

    return df.loc[years.eq(selected_year)].copy()


def load_data():
    """Load report records for the Dashboard's selected Academic Year."""

    students = pd.read_excel(EXCEL_FILE, sheet_name="01_Students")
    attendance = pd.read_excel(EXCEL_FILE, sheet_name="02_Attendance")
    marks = pd.read_excel(EXCEL_FILE, sheet_name="08_Marks")

    students = _filter_report_year(students, "Joining_Date")
    attendance = _filter_report_year(attendance, "Date")
    marks = _filter_report_year(marks, "Assessment_Date")

    return students, attendance, marks


class ReportsWindow:

    def __init__(self, root, parent=None):

        self.root = root
        self.parent = parent

        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.back_to_dashboard
        )

        self.root.title(
            "ClassIQ AI - Student Performance Reports"
        )

        self.root.geometry("1200x700")
        self.root.minsize(1000, 500)
        self.root.resizable(True, True)
        self.root.configure(bg="#f4f6f8")
        self.root.after(150, lambda: self.root.state("zoomed"))
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(
            "WhiteSearch.TEntry",
            fieldbackground="white",
            foreground="#111827",
            insertcolor="#111827"
        )
        style.configure(
            "Treeview",
            font=("Segoe UI", 10),
            rowheight=32,
            background="white",
            fieldbackground="white",
            foreground="#111827",
            borderwidth=0
        )

        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            padding=10
        )

        style.map(
            "Treeview",
            background=[("selected", "white")],
            foreground=[("selected", "#111827")]
        )

        style.configure(
            "TCombobox",
            font=("Segoe UI", 10),
            padding=6
        )

        self.saved_student_id = ""
        self.saved_search_text = ""
        self.auto_save_enabled = True
        self._auto_save_job = None
        self._load_report_state()

        self.create_ui()
        self.load_students_list()
        self._update_auto_save_status("✓ All changes saved")

    def _load_report_state(self):
        """Load the locally saved Reports session state."""
        try:
            if REPORT_STATE_FILE.exists():
                data = json.loads(
                    REPORT_STATE_FILE.read_text(encoding="utf-8")
                )
                self.saved_student_id = str(
                    data.get("student_id", "")
                )
                self.saved_search_text = str(
                    data.get("search_text", "")
                )
                self.auto_save_enabled = bool(
                    data.get("auto_save_enabled", True)
                )
        except Exception:
            self.saved_student_id = ""
            self.saved_search_text = ""
            self.auto_save_enabled = True

    def _save_report_state(self, show_message=False):
        """Save the current Reports session state locally."""
        try:
            data = {
                "student_id": self.selected_student_id,
                "search_text": self.student_search_var.get()
                    if hasattr(self, "student_search_var")
                    else "",
                "auto_save_enabled": self.auto_save_enabled
            }

            REPORT_STATE_FILE.parent.mkdir(
                parents=True,
                exist_ok=True
            )

            REPORT_STATE_FILE.write_text(
                json.dumps(data, indent=2),
                encoding="utf-8"
            )

            self.saved_student_id = data["student_id"]
            self.saved_search_text = data["search_text"]

            self._update_auto_save_status(
                "✓ All changes saved"
            )

            if show_message:
                messagebox.showinfo(
                    "Save Complete",
                    "Reports settings saved successfully."
                )

            return True

        except Exception as error:
            self._update_auto_save_status(
                "⚠ Save failed"
            )

            if show_message:
                messagebox.showerror(
                    "Save Error",
                    f"Could not save Reports settings.\n\n{error}"
                )

            return False

    def _auto_save(self):
        """Automatically save the Reports session state."""
        if self.auto_save_enabled:
            self._save_report_state(show_message=False)

    def _schedule_auto_save(self):
        """Schedule a short delayed auto-save."""
        if not self.auto_save_enabled:
            return

        if self._auto_save_job is not None:
            try:
                self.root.after_cancel(self._auto_save_job)
            except Exception:
                pass

        self._update_auto_save_status("● Auto-saving...")
        self._auto_save_job = self.root.after(
            700,
            self._auto_save
        )

    def _update_auto_save_status(self, text):
        """Update the header auto-save indicator."""
        if hasattr(self, "auto_save_status_var"):
            self.auto_save_status_var.set(text)

    def save_changes(self):
        """Save the current Reports session state."""
        self._save_report_state(show_message=True)

    def cancel_changes(self):
        """Restore the last saved Reports session state."""
        self._load_report_state()

        if hasattr(self, "student_search_var"):
            self.student_search_var.set(
                self.saved_search_text
            )

        self.selected_student_id = self.saved_student_id

        self.load_students_list()

        if self.saved_student_id:
            try:
                for item in self.student_tree.get_children():
                    values = self.student_tree.item(item, "values")
                    if str(values[0]).upper() == self.saved_student_id.upper():
                        self.student_tree.selection_set(item)
                        self.student_tree.focus(item)
                        self.student_tree.see(item)
                        break
            except Exception:
                pass

        self._update_auto_save_status(
            "↩ Changes cancelled"
        )

        messagebox.showinfo(
            "Changes Cancelled",
            "Unsaved Reports changes were cancelled."
        )

    def toggle_auto_save(self):
        """Enable or disable local automatic saving."""
        self.auto_save_enabled = bool(
            self.auto_save_var.get()
        )

        if self.auto_save_enabled:
            self._update_auto_save_status(
                "● Auto-saving enabled"
            )
            self._schedule_auto_save()
        else:
            self._update_auto_save_status(
                "○ Auto-save disabled"
            )

        self._save_report_state(show_message=False)

    def back_to_dashboard(self):

        self.root.destroy()

        if self.parent is not None:
            self.parent.deiconify()
            self.parent.lift()
            self.parent.focus_force()

    # ========================================================
    # UI
    # ========================================================

    def create_ui(self):

        header = tk.Frame(
            self.root,
            bg="#172554",
            height=92
        )

        header.pack(fill="x")
        header.pack_propagate(False)

        header_content = tk.Frame(
            header,
            bg="#172554"
        )
        header_content.pack(
            fill="both",
            expand=True,
            padx=28,
            pady=12
        )

        title_frame = tk.Frame(
            header_content,
            bg="#172554"
        )
        title_frame.pack(
            side="left",
            fill="y"
        )

        tk.Button(
            header_content,
            text="←  Back",
            font=("Segoe UI", 10, "bold"),
            bg="#334155",
            fg="white",
            activebackground="#475569",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=14,
            pady=7,
            cursor="hand2",
            command=self.back_to_dashboard
        ).pack(
            side="left",
            padx=(0, 18),
            pady=8
        )

        tk.Label(
            title_frame,
            text="ClassIQ AI",
            font=("Segoe UI", 22, "bold"),
            bg="#172554",
            fg="white"
        ).pack(anchor="w")

        tk.Label(
            title_frame,
            text="Intelligent Student Performance Reports",
            font=("Segoe UI", 10),
            bg="#172554",
            fg="#cbd5e1"
        ).pack(anchor="w")

        self.auto_save_status_var = tk.StringVar(
            value="✓ All changes saved"
        )

        tk.Label(
            header_content,
            textvariable=self.auto_save_status_var,
            font=("Segoe UI", 9, "bold"),
            bg="#172554",
            fg="#86efac"
        ).pack(
            side="right",
            padx=(18, 0),
            pady=8
        )

        status_frame = tk.Frame(
            header_content,
            bg="#172554"
        )
        status_frame.pack(
            side="right",
            pady=8
        )

        tk.Label(
            status_frame,
            text="[OK]",
            font=("Segoe UI", 9, "bold"),
            bg="#172554",
            fg="#22c55e"
        ).pack(side="left")

        tk.Label(
            status_frame,
            text="REPORT SYSTEM  ●  ONLINE",
            font=("Segoe UI", 9, "bold"),
            bg="#172554",
            fg="#e2e8f0"
        ).pack(side="left")

        # ----------------------------------------------------
        # Scrollable Reports Content
        # ----------------------------------------------------

        content_area = tk.Frame(
            self.root,
            bg="#f4f6f8"
        )

        content_area.pack(
            fill="both",
            expand=True
        )

        content_canvas = tk.Canvas(
            content_area,
            bg="#f4f6f8",
            highlightthickness=0
        )

        content_scrollbar = ttk.Scrollbar(
            content_area,
            orient="vertical",
            command=content_canvas.yview
        )

        self.scrollable_frame = tk.Frame(
            content_canvas,
            bg="#f4f6f8"
        )

        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: content_canvas.configure(
                scrollregion=content_canvas.bbox("all")
            )
        )

        content_window = content_canvas.create_window(
            (0, 0),
            window=self.scrollable_frame,
            anchor="nw"
        )

        content_canvas.configure(
            yscrollcommand=content_scrollbar.set
        )

        content_canvas.bind(
            "<Configure>",
            lambda e: content_canvas.itemconfigure(
                content_window,
                width=e.width
            )
        )

        content_canvas.pack(
            side="left",
            fill="both",
            expand=True
        )

        content_scrollbar.pack(
            side="right",
            fill="y"
        )

        def _scroll_reports(event):
            try:
                if event.widget.winfo_toplevel() != content_canvas.winfo_toplevel():
                    return

                # Scroll a table under the pointer; otherwise scroll the page.
                widget = event.widget
                while widget is not None:
                    if isinstance(widget, ttk.Treeview):
                        if getattr(event, "num", None) == 4:
                            units = -1
                        elif getattr(event, "num", None) == 5:
                            units = 1
                        else:
                            delta = getattr(event, "delta", 0)
                            if not delta:
                                return "break"
                            units = int(-delta / 120)
                            if units == 0:
                                units = -1 if delta > 0 else 1
                        widget.yview_scroll(units, "units")
                        return "break"

                    if widget == content_canvas:
                        break
                    widget = getattr(widget, "master", None)

                if getattr(event, "num", None) == 4:
                    units = -1
                elif getattr(event, "num", None) == 5:
                    units = 1
                else:
                    delta = getattr(event, "delta", 0)
                    if not delta:
                        return
                    units = int(-delta / 120)
                    if units == 0:
                        units = -1 if delta > 0 else 1

                content_canvas.yview_scroll(units, "units")
                return "break"
            except (tk.TclError, AttributeError):
                return

        content_canvas.bind_all("<MouseWheel>", _scroll_reports, add="+")
        content_canvas.bind_all("<Button-4>", _scroll_reports, add="+")
        content_canvas.bind_all("<Button-5>", _scroll_reports, add="+")

        # ----------------------------------------------------
        # Selection area
        # ----------------------------------------------------

        # ----------------------------------------------------
        # Scalable Student Search & Selection
        # ----------------------------------------------------

        selection = tk.Frame(
            self.scrollable_frame,
            bg="#f4f6f8"
        )

        selection.pack(
            fill="x",
            padx=20,
            pady=(15, 8)
        )

        tk.Label(
            selection,
            text="Search Student / Roll No.:",
            font=("Segoe UI", 10, "bold"),
            bg="#f4f6f8",
            fg="#111827"
        ).pack(side="left")

        self.student_search_var = tk.StringVar()

        self.student_search = ttk.Entry(
            selection,
            textvariable=self.student_search_var,
            width=30,
            style="WhiteSearch.TEntry"
        )

        self.student_search.pack(
            side="left",
            padx=(10, 6)
        )

        self.student_search.bind(
            "<KeyRelease>",
            self.filter_students
        )

        tk.Button(
            selection,
            text="Clear Search",
            font=("Segoe UI", 9, "bold"),
            bg="#64748b",
            fg="white",
            activebackground="#475569",
            activeforeground="white",
            command=self.clear_student_search
        ).pack(
            side="left",
            padx=(0, 10)
        )

        self.student_count_var = tk.StringVar(
            value="0 students"
        )

        tk.Label(
            selection,
            textvariable=self.student_count_var,
            font=("Segoe UI", 9),
            bg="#f4f6f8",
            fg="#64748b"
        ).pack(side="right")

        list_frame = tk.Frame(
            self.scrollable_frame,
            bg="white",
            bd=1,
            relief="solid"
        )

        list_frame.pack(
            fill="x",
            padx=20,
            pady=(0, 8)
        )

        columns = (
            "Student_ID",
            "Name",
            "Course",
            "Batch",
            "Section"
        )

        self.student_tree = ttk.Treeview(
            list_frame,
            columns=columns,
            show="headings",
            height=5,
            selectmode="browse"
        )

        headings = {
            "Student_ID": "Student ID",
            "Name": "Name",
            "Course": "Course",
            "Batch": "Batch",
            "Section": "Section"
        }

        widths = {
            "Student_ID": 100,
            "Name": 180,
            "Course": 300,
            "Batch": 120,
            "Section": 80
        }

        for column in columns:
            self.student_tree.heading(
                column,
                text=headings[column]
            )

            self.student_tree.column(
                column,
                width=widths[column],
                anchor="w"
            )

        student_scrollbar = ttk.Scrollbar(
            list_frame,
            orient="vertical",
            command=self.student_tree.yview
        )
        student_horizontal_scrollbar = ttk.Scrollbar(
            list_frame,
            orient="horizontal",
            command=self.student_tree.xview
        )

        self.student_tree.configure(
            yscrollcommand=student_scrollbar.set,
            xscrollcommand=student_horizontal_scrollbar.set
        )

        self.student_tree.pack(
            side="left",
            fill="both",
            expand=True
        )

        student_scrollbar.pack(
            side="right",
            fill="y"
        )
        student_horizontal_scrollbar.pack(
            side="bottom",
            fill="x"
        )

        self.student_tree.bind(
            "<<TreeviewSelect>>",
            self.on_student_select
        )

        self.student_var = tk.StringVar()
        self.selected_student_id = ""

        button_frame = tk.Frame(
            self.scrollable_frame,
            bg="#f4f6f8"
        )

        button_frame.pack(
            fill="x",
            padx=20,
            pady=(0, 10)
        )

        tk.Button(
            button_frame,
            text="Generate Report",
            font=("Segoe UI", 10, "bold"),
            width=18,
            command=self.generate_report
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            button_frame,
            text="Print Report",
            font=("Segoe UI", 10, "bold"),
            width=14,
            bg="#7c3aed",
            fg="white",
            activebackground="#6d28d9",
            activeforeground="white",
            command=self.print_report
        ).pack(side="left", padx=(0, 8))


        tk.Button(
            button_frame,
            text="Export PDF",
            font=("Segoe UI", 10, "bold"),
            width=14,
            bg="#16a34a",
            fg="white",
            activebackground="#15803d",
            activeforeground="white",
            command=self.export_pdf
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            button_frame,
            text="Performance Chart",
            font=("Segoe UI", 10, "bold"),
            width=18,
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            activeforeground="white",
            command=self.show_performance_chart
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            button_frame,
            text="Refresh",
            font=("Segoe UI", 10, "bold"),
            width=12,
            bg="#475569",
            fg="white",
            activebackground="#334155",
            activeforeground="white",
            command=self.load_students_list
        ).pack(side="left")




        # ----------------------------------------------------
        # KPI Summary Cards
        # ----------------------------------------------------

        self.kpi_frame = tk.Frame(
            self.scrollable_frame,
            bg="#f4f6f8"
        )

        self.kpi_frame.pack(
            fill="x",
            padx=20,
            pady=(0, 8)
        )

        self.kpi_cards = {}

        kpi_items = [
            ("ATTENDANCE", "N/A"),
            ("ASSESSMENTS", "0"),
            ("AVG PERFORMANCE", "N/A"),
            ("OVERALL GRADE", "N/A")
        ]

        for index, (title, value) in enumerate(kpi_items):

            card = tk.Frame(
                self.kpi_frame,
                bg="white",
                highlightbackground="#d6deea",
                highlightthickness=1
            )

            card.pack(
                side="left",
                fill="x",
                expand=True,
                padx=(0 if index == 0 else 5, 5 if index < 3 else 0)
            )

            tk.Label(
                card,
                text=title,
                font=("Segoe UI", 8, "bold"),
                bg="white",
                fg="#64748b"
            ).pack(
                anchor="w",
                padx=12,
                pady=(9, 2)
            )

            value_label = tk.Label(
                card,
                text=value,
                font=("Segoe UI", 16, "bold"),
                bg="white",
                fg="#172554"
            )

            value_label.pack(
                anchor="w",
                padx=12,
                pady=(0, 9)
            )

            self.kpi_cards[title] = value_label

        # ----------------------------------------------------
        # ----------------------------------------------------
        # AI Smart Insights
        # ----------------------------------------------------

        
        insights_frame = tk.LabelFrame(
            self.scrollable_frame,
            text="AI Smart Insights",
            font=("Segoe UI", 11, "bold"),
            bg="white",
            fg="#111827",
            padx=12,
            pady=8
        )

        insights_frame.pack(
            fill="x",
            padx=20,
            pady=(4, 8)
        )

        self.ai_insight_var = tk.StringVar(
            value="Select a student and generate a report to view AI-powered performance insights."
        )

        tk.Label(
            insights_frame,
            text="AI",
            font=("Segoe UI", 12, "bold"),
            bg="white",
            fg="#2563eb"
        ).pack(
            side="left",
            padx=(4, 10)
        )

        tk.Label(
            insights_frame,
            textvariable=self.ai_insight_var,
            font=("Segoe UI", 10),
            bg="white",
            fg="#374151",
            justify="left",
            anchor="w",
            wraplength=900
        ).pack(
            side="left",
            fill="x",
            expand=True,
            pady=4
        )


        # Summary
        # ----------------------------------------------------

        summary_frame = tk.LabelFrame(
            self.scrollable_frame,
            text="Student Summary",
            font=("Segoe UI", 11, "bold"),
            bg="#f4f6f8",
            fg="#111827",
            padx=12,
            pady=12
        )

        summary_frame.pack(
            fill="x",
            padx=20,
            pady=6
        )

        summary_grid = tk.Frame(
            summary_frame,
            bg="#f4f6f8"
        )

        summary_grid.pack(fill="x")

        for column in range(4):
            summary_grid.columnconfigure(
                column,
                weight=1
            )

        self.summary_vars = {}

        def create_summary_card(row, column, key, title):
            card = tk.Frame(
                summary_grid,
                bg="white",
                height=72,
                highlightbackground="#d1d5db",
                highlightthickness=1
            )

            card.grid(
                row=row,
                column=column,
                padx=6,
                pady=6,
                sticky="nsew"
            )

            card.grid_propagate(False)

            tk.Label(
                card,
                text=title,
                font=("Segoe UI", 9, "bold"),
                bg="white",
                fg="#6b7280"
            ).pack(
                anchor="w",
                padx=12,
                pady=(9, 0)
            )

            self.summary_vars[key] = tk.StringVar(
                value="-"
            )

            tk.Label(
                card,
                textvariable=self.summary_vars[key],
                font=("Segoe UI", 11, "bold"),
                bg="white",
                fg="#111827",
                anchor="w"
            ).pack(
                anchor="w",
                padx=12,
                pady=(2, 0)
            )

        create_summary_card(0, 0, "student_id", "STUDENT ID")
        create_summary_card(0, 1, "name", "NAME")
        create_summary_card(0, 2, "course", "COURSE")
        create_summary_card(0, 3, "batch", "BATCH")

        create_summary_card(1, 0, "section", "SECTION")
        create_summary_card(1, 1, "attendance", "ATTENDANCE")
        create_summary_card(1, 2, "assessments", "ASSESSMENTS")
        create_summary_card(1, 3, "average", "AVERAGE MARKS")

        # ----------------------------------------------------
        # Marks table
        # ----------------------------------------------------

        marks_frame = tk.LabelFrame(
            self.scrollable_frame,
            text="Marks Details",
            font=("Segoe UI", 11, "bold"),
            bg="white",
            padx=10,
            pady=10
        )

        marks_frame.pack(
            fill="both",
            expand=True,
            padx=20,
            pady=10
        )

        columns = (
            "Assessment_ID",
            "Type",
            "Topic",
            "Assessment_Date",
            "Total",
            "Obtained",
            "Percentage",
            "Grade"
        )

        self.marks_tree = ttk.Treeview(
            marks_frame,
            columns=columns,
            show="headings",
            height=8
        )

        headings = {
            "Assessment_ID": "Assessment ID",
            "Type": "Type",
            "Topic": "Topic",
            "Assessment_Date": "Assessment Date",
            "Total": "Total Marks",
            "Obtained": "Obtained",
            "Percentage": "Percentage",
            "Grade": "Grade"
        }

        widths = {
            "Assessment_ID": 145,
            "Type": 85,
            "Topic": 130,
            "Assessment_Date": 115,
            "Total": 90,
            "Obtained": 90,
            "Percentage": 100,
            "Grade": 70
        }

        for column in columns:

            self.marks_tree.heading(
                column,
                text=headings[column]
            )

            self.marks_tree.column(
                column,
                width=widths[column],
                anchor="center"
            )

        scrollbar = ttk.Scrollbar(
            marks_frame,
            orient="vertical",
            command=self.marks_tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            marks_frame,
            orient="horizontal",
            command=self.marks_tree.xview
        )

        self.marks_tree.configure(
            yscrollcommand=scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        self.marks_search_var = tk.StringVar()
        marks_search_frame = tk.Frame(marks_frame, bg="white")
        marks_search_frame.pack(side="top", fill="x", pady=(0, 8))

        tk.Label(
            marks_search_frame,
            text="SEARCH ASSESSMENTS:",
            font=("Segoe UI", 9, "bold"),
            bg="white",
            fg="#334155"
        ).pack(side="left")

        self.marks_search_entry = ttk.Entry(
            marks_search_frame,
            textvariable=self.marks_search_var,
            style="WhiteSearch.TEntry"
        )
        self.marks_search_entry.pack(
            side="left", fill="x", expand=True, padx=(10, 0)
        )
        self.marks_search_var.trace_add(
            "write", lambda *_: self.filter_marks_table()
        )

        self.marks_tree.pack(
            side="left",
            fill="both",
            expand=True
        )

        scrollbar.pack(
            side="right",
            fill="y"
        )
        horizontal_scrollbar.pack(
            side="bottom",
            fill="x"
        )

        # ----------------------------------------------------
        # Footer
        # ----------------------------------------------------

        tk.Label(
            self.scrollable_frame,
            text="ClassIQ AI  -  Intelligent Student & Classroom Management System",
            font=("Segoe UI", 9),
            bg="#e9ecef",
            fg="#555555"
        ).pack(
            fill="x",
            ipady=8
        )

    # ========================================================
    # Performance Chart
    # ========================================================

        # ----------------------------------------------------
        # Bottom Report Action Footer
        # ----------------------------------------------------

        footer_frame = tk.Frame(
            self.scrollable_frame,
            bg="white",
            highlightbackground="#d6deea",
            highlightthickness=1
        )

        footer_frame.pack(
            fill="x",
            padx=20,
            pady=(12, 20)
        )

        footer_left = tk.Frame(
            footer_frame,
            bg="white"
        )

        footer_left.pack(
            side="left",
            fill="x",
            expand=True,
            padx=14,
            pady=12
        )

        tk.Label(
            footer_left,
            text="Report Session",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            fg="#111827"
        ).pack(
            side="left",
            padx=(0, 12)
        )

        self.auto_save_var = tk.BooleanVar(
            value=self.auto_save_enabled
        )

        tk.Checkbutton(
            footer_left,
            text="Auto-Save",
            variable=self.auto_save_var,
            command=self.toggle_auto_save,
            font=("Segoe UI", 9, "bold"),
            bg="white",
            fg="#374151",
            activebackground="white",
            activeforeground="#111827",
            selectcolor="white"
        ).pack(
            side="left"
        )

        tk.Label(
            footer_left,
            text="Changes are saved locally on this computer.",
            font=("Segoe UI", 8),
            bg="white",
            fg="#64748b"
        ).pack(
            side="left",
            padx=(12, 0)
        )

        tk.Button(
            footer_frame,
            text="Cancel",
            font=("Segoe UI", 10, "bold"),
            width=12,
            bg="#dc2626",
            fg="white",
            activebackground="#b91c1c",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=10,
            pady=7,
            cursor="hand2",
            command=self.cancel_changes
        ).pack(
            side="right",
            padx=(6, 14),
            pady=10
        )

        tk.Button(
            footer_frame,
            text="Save Changes",
            font=("Segoe UI", 10, "bold"),
            width=14,
            bg="#16a34a",
            fg="white",
            activebackground="#15803d",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=10,
            pady=7,
            cursor="hand2",
            command=self.save_changes
        ).pack(
            side="right",
            padx=(6, 0),
            pady=10
        )

    def show_performance_chart(self):

        selected = self.student_var.get().strip()

        if not selected:
            messagebox.showwarning(
                "Select Student",
                "Please select a student first."
            )
            return

        student_id = selected.split(" - ")[0].strip()

        try:
            _, _, marks = load_data()

            student_marks = marks[
                marks["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ].copy()

            if student_marks.empty:
                messagebox.showinfo(
                    "No Marks",
                    "No assessment marks found for this student."
                )
                return

            student_marks["Percentage"] = pd.to_numeric(
                student_marks["Percentage"],
                errors="coerce"
            ).fillna(0)

            labels = student_marks[
                "Assessment_ID"
            ].astype(str).tolist()

            percentages = student_marks[
                "Percentage"
            ].tolist()

            highest_index = student_marks[
                "Percentage"
            ].idxmax()

            lowest_index = student_marks[
                "Percentage"
            ].idxmin()

            highest_score = float(
                student_marks.loc[
                    highest_index,
                    "Percentage"
                ]
            )

            lowest_score = float(
                student_marks.loc[
                    lowest_index,
                    "Percentage"
                ]
            )

            average_score = float(
                student_marks["Percentage"].mean()
            )

            highest_assessment = str(
                student_marks.loc[
                    highest_index,
                    "Assessment_ID"
                ]
            )

            chart_window = tk.Toplevel(self.root)

            chart_window.title(
                "ClassIQ AI - Performance Chart"
            )

            chart_window.geometry("1000x720")
            chart_window.minsize(900, 650)
            chart_window.configure(
                bg="#f4f6f8"
            )

            chart_window.protocol(
                "WM_DELETE_WINDOW",
                chart_window.destroy
            )

            header = tk.Frame(
                chart_window,
                bg="#172554",
                height=72
            )
            header.pack(
                fill="x"
            )
            header.pack_propagate(False)

            tk.Button(
                header,
                text="←  Back",
                font=("Segoe UI", 10, "bold"),
                bg="#16a34a",
                fg="white",
                activebackground="#15803d",
                activeforeground="white",
                relief="flat",
                bd=0,
                padx=16,
                pady=7,
                cursor="hand2",
                command=chart_window.destroy
            ).pack(
                side="left",
                padx=(20, 14),
                pady=16
            )

            tk.Label(
                header,
                text=f"{student_id} - Performance Progress",
                font=("Segoe UI", 16, "bold"),
                bg="#172554",
                fg="white"
            ).pack(
                side="left",
                pady=18
            )

            stats_frame = tk.Frame(
                chart_window,
                bg="white",
                bd=0,
                highlightthickness=1,
                highlightbackground="#d1d5db"
            )

            stats_frame.pack(
                fill="x",
                padx=20,
                pady=(14, 10)
            )

            stats = [
                ("Average", f"{average_score:.2f}%"),
                ("Highest", f"{highest_score:.2f}%"),
                ("Lowest", f"{lowest_score:.2f}%"),
                ("Top Assessment", highest_assessment)
            ]

            for index, (label, value) in enumerate(stats):

                card = tk.Frame(
                    stats_frame,
                    bg="white"
                )

                card.grid(
                    row=0,
                    column=index,
                    sticky="nsew",
                    padx=8,
                    pady=10
                )

                tk.Label(
                    card,
                    text=label,
                    font=("Segoe UI", 9, "bold"),
                    bg="white",
                    fg="#64748b"
                ).pack()

                tk.Label(
                    card,
                    text=value,
                    font=("Segoe UI", 13, "bold"),
                    bg="white",
                    fg="#111827"
                ).pack(
                    pady=(4, 0)
                )

                stats_frame.grid_columnconfigure(
                    index,
                    weight=1
                )

            chart_area = tk.Frame(
                chart_window,
                bg="#f4f6f8"
            )

            chart_area.pack(
                fill="both",
                expand=True,
                padx=20,
                pady=(4, 8)
            )

            from matplotlib.figure import Figure

            from matplotlib.backends.backend_tkagg import (
                FigureCanvasTkAgg
            )

            figure = Figure(
                figsize=(9.2, 5.0),
                dpi=100
            )

            axis = figure.add_subplot(111)

            axis.plot(
                labels,
                percentages,
                marker="o",
                linewidth=2
            )

            axis.scatter(
                [highest_assessment],
                [highest_score],
                s=110,
                zorder=5
            )

            axis.annotate(
                f"Highest: {highest_score:.2f}%",
                (
                    highest_assessment,
                    highest_score
                ),
                xytext=(0, 14),
                textcoords="offset points",
                ha="center",
                fontweight="bold"
            )

            axis.set_title(
                "Assessment Performance",
                fontsize=14,
                fontweight="bold",
                pad=12
            )

            axis.set_xlabel(
                "Assessment",
                labelpad=10
            )

            axis.set_ylabel(
                "Percentage (%)",
                labelpad=10
            )

            axis.set_ylim(
                0,
                100
            )

            axis.tick_params(
                axis="x",
                labelrotation=25,
                labelsize=9
            )

            axis.tick_params(
                axis="y",
                labelsize=9
            )

            all_percentages = pd.to_numeric(
                marks["Percentage"],
                errors="coerce"
            ).dropna()

            class_average = (
                float(all_percentages.mean())
                if not all_percentages.empty
                else None
            )

            if class_average is not None:

                axis.axhline(
                    class_average,
                    linestyle=":",
                    linewidth=2,
                    label=f"Class Average: {class_average:.2f}%"
                )

                axis.legend(
                    loc="upper right"
                )

            axis.grid(
                True,
                alpha=0.25
            )

            figure.tight_layout(
                pad=2.5
            )

            canvas = FigureCanvasTkAgg(
                figure,
                master=chart_area
            )

            canvas.draw()

            canvas.get_tk_widget().pack(
                fill="both",
                expand=True
            )

            footer = tk.Frame(
                chart_window,
                bg="#f4f6f8"
            )

            footer.pack(
                fill="x",
                pady=(0, 12)
            )

            tk.Button(
                footer,
                text="Close Chart",
                font=("Segoe UI", 10, "bold"),
                bg="#475569",
                fg="white",
                activebackground="#334155",
                activeforeground="white",
                relief="flat",
                bd=0,
                padx=18,
                pady=7,
                cursor="hand2",
                command=chart_window.destroy
            ).pack()

        except Exception as error:

            messagebox.showerror(
                "Chart Error",
                str(error)
            )

    # ========================================================
    # Load students
    # ========================================================

    def load_students_list(self):

        try:

            students, _, _ = load_data()

            self.students_df = students.copy()

            self.filter_students()

        except Exception as error:

            messagebox.showerror(
                "Report Error",
                f"Could not load students.\n\n{error}"
            )

    def filter_students(self, event=None):

        if not hasattr(self, "student_tree"):
            return

        query = self.student_search_var.get().strip().lower()

        for item in self.student_tree.get_children():
            self.student_tree.delete(item)

        total_students = 0
        visible_students = 0

        for _, student in self.students_df.iterrows():

            student_id = str(
                student.get("Student_ID", "")
            ).strip()

            name = str(
                student.get("Name", "")
            ).strip()

            course = str(
                student.get("Course", "")
            ).strip()

            batch = str(
                student.get("Batch", "")
            ).strip()

            section = str(
                student.get("Section", "")
            ).strip()

            if not student_id:
                continue

            total_students += 1

            search_text = (
                f"{student_id} {name}"
            ).lower()

            if query and query not in search_text:
                continue

            self.student_tree.insert(
                "",
                "end",
                values=(
                    student_id,
                    name,
                    course,
                    batch,
                    section
                )
            )

            visible_students += 1

        self.student_count_var.set(
            f"{visible_students} of {total_students} students"
        )

        children = self.student_tree.get_children()

        if children:

            self.student_tree.selection_set(
                children[0]
            )

            self.student_tree.focus(
                children[0]
            )

            self.on_student_select()

        else:

            self.selected_student_id = ""
            self.student_var.set("")

    def clear_student_search(self):

        self.student_search_var.set("")

        self.filter_students()

        self.student_search.focus_set()

    def on_student_select(self, event=None):

        selected = self.student_tree.selection()

        if not selected:
            return

        values = self.student_tree.item(
            selected[0],
            "values"
        )

        if not values:
            return

        student_id = str(values[0]).strip()
        name = str(values[1]).strip()

        self.selected_student_id = student_id
        self._schedule_auto_save()

        self.student_var.set(
            f"{student_id} - {name}"
        )

    # ========================================================
    # Generate report
    # ========================================================

    def generate_report(self):

        selected = self.student_var.get().strip()

        if not selected:

            messagebox.showwarning(
                "Select Student",
                "Please select a student first."
            )

            return

        student_id = selected.split(" - ")[0].strip()

        try:

            students, attendance, marks = (
                load_data()
            )

            # ------------------------------------------------
            # Student information
            # ------------------------------------------------

            student_rows = students[
                students["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ]

            if student_rows.empty:

                messagebox.showerror(
                    "Student Not Found",
                    f"Student {student_id} was not found."
                )

                return

            student = student_rows.iloc[0]

            name = str(
                student.get("Name", "")
            )

            course = str(
                student.get("Course", "")
            )

            batch = str(
                student.get("Batch", "")
            )

            section = str(
                student.get("Section", "")
            )

            # ------------------------------------------------
            # Attendance
            # ------------------------------------------------

            student_attendance = attendance[
                attendance["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ]

            total_attendance = len(
                student_attendance
            )

            present_count = len(
                student_attendance[
                    student_attendance["Status"]
                    .astype(str)
                    .str.upper()
                    == "PRESENT"
                ]
            )

            if total_attendance > 0:

                attendance_percentage = (
                    present_count /
                    total_attendance
                ) * 100

            else:

                attendance_percentage = 0

            # ------------------------------------------------
            # Marks
            # ------------------------------------------------

            student_marks = marks[
                marks["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ].copy()

            assessment_count = len(
                student_marks
            )

            if assessment_count > 0:

                average_percentage = (
                    pd.to_numeric(
                        student_marks["Percentage"],
                        errors="coerce"
                    )
                    .fillna(0)
                    .mean()
                )

            else:

                average_percentage = 0

            # ------------------------------------------------
            # Update KPI cards
            # ------------------------------------------------

            self.kpi_cards["ATTENDANCE"].config(
                text=f"{attendance_percentage:.1f}%"
            )

            self.kpi_cards["ASSESSMENTS"].config(
                text=str(assessment_count)
            )

            self.kpi_cards["AVG PERFORMANCE"].config(
                text=f"{average_percentage:.1f}%"
            )

            overall_grade = "N/A"

            if (
                not student_marks.empty
                and "Grade" in student_marks.columns
            ):
                grades = student_marks["Grade"].dropna()

                if not grades.empty:
                    overall_grade = str(
                        grades.mode().iloc[0]
                    )

            self.kpi_cards["OVERALL GRADE"].config(
                text=overall_grade
            )

            # ------------------------------------------------
            # Summary
            # ------------------------------------------------

            summary_values = {
                "student_id": student_id,
                "name": name,
                "course": course,
                "batch": batch,
                "section": section,
                "attendance": (
                    f"{present_count}/{total_attendance} "
                    f"({attendance_percentage:.2f}%)"
                ),
                "assessments": str(assessment_count),
                "average": f"{average_percentage:.2f}%"
            }

            for key, value in summary_values.items():
                self.summary_vars[key].set(value)

            # ------------------------------------------------
            # AI Smart Insight calculation
            # Rule-based insights from marks and attendance

            if student_marks.empty or "Percentage" not in student_marks.columns:
                insight = (
                    "No assessment data is available yet. "
                    "Add marks to generate personalized performance insights."
                )
            else:
                marks_percentages = pd.to_numeric(
                    student_marks["Percentage"],
                    errors="coerce"
                ).dropna()

                if marks_percentages.empty:
                    insight = (
                        "Valid percentage data is not available. "
                        "Check the student's marks records."
                    )
                else:
                    highest_index = marks_percentages.idxmax()
                    lowest_index = marks_percentages.idxmin()

                    highest_assessment = str(
                        student_marks.loc[highest_index].get(
                            "Assessment_ID", "N/A"
                        )
                    )

                    lowest_assessment = str(
                        student_marks.loc[lowest_index].get(
                            "Assessment_ID", "N/A"
                        )
                    )

                    highest_score = float(marks_percentages.loc[highest_index])
                    lowest_score = float(marks_percentages.loc[lowest_index])

                    if average_percentage >= 85:
                        performance_message = "Excellent performance."
                    elif average_percentage >= 70:
                        performance_message = "Good performance with room to improve."
                    else:
                        performance_message = "Performance needs improvement."

                    insight_parts = [
                        performance_message,
                        f"Student average: {average_percentage:.1f}%."
                    ]

                    # Compare with the available class-wide marks average
                    if "Percentage" in marks.columns:
                        class_percentages = pd.to_numeric(
                            marks["Percentage"],
                            errors="coerce"
                        ).dropna()

                        if not class_percentages.empty:
                            class_average = float(class_percentages.mean())
                            difference = average_percentage - class_average

                            if difference > 0.5:
                                comparison = (
                                    f"{difference:.1f} percentage points "
                                    "above the class average"
                                )
                            elif difference < -0.5:
                                comparison = (
                                    f"{abs(difference):.1f} percentage points "
                                    "below the class average"
                                )
                            else:
                                comparison = "approximately at the class average"

                            insight_parts.append(
                                f"Class average: {class_average:.1f}%; "
                                f"student is {comparison}."
                            )

                    insight_parts.append(
                        f"Strongest assessment: {highest_assessment} "
                        f"({highest_score:.1f}%)."
                    )

                    insight_parts.append(
                        f"Focus area: {lowest_assessment} "
                        f"({lowest_score:.1f}%)."
                    )

                    # Assessment Progress Trend
                    # Prefer assessment dates when at least two valid dates exist.
                    if len(student_marks) >= 2 and "Percentage" in student_marks.columns:
                        trend_data = student_marks.copy()
                        trend_data["_trend_percentage"] = pd.to_numeric(
                            trend_data["Percentage"],
                            errors="coerce"
                        )
                        trend_data = trend_data.dropna(
                            subset=["_trend_percentage"]
                        )

                        if len(trend_data) >= 2:
                            use_dates = False

                            if "Assessment_Date" in trend_data.columns:
                                trend_data["_trend_date"] = pd.to_datetime(
                                    trend_data["Assessment_Date"],
                                    errors="coerce"
                                )
                                use_dates = (
                                    trend_data["_trend_date"].notna().sum() >= 2
                                )

                            if use_dates:
                                trend_data = (
                                    trend_data
                                    .dropna(subset=["_trend_date"])
                                    .sort_values("_trend_date")
                                )

                            if len(trend_data) >= 2:
                                previous_score = float(
                                    trend_data.iloc[-2]["_trend_percentage"]
                                )
                                latest_score = float(
                                    trend_data.iloc[-1]["_trend_percentage"]
                                )
                                score_change = latest_score - previous_score

                                if score_change > 0.5:
                                    trend_message = (
                                        f"Progress trend: improving; the latest "
                                        f"recorded assessment increased by "
                                        f"{score_change:.1f} percentage points."
                                    )
                                elif score_change < -0.5:
                                    trend_message = (
                                        f"Progress trend: declining; the latest "
                                        f"recorded assessment decreased by "
                                        f"{abs(score_change):.1f} percentage points. "
                                        f"Review the topics that need more practice."
                                    )
                                else:
                                    trend_message = (
                                        "Progress trend: stable across the two "
                                        "latest recorded assessments."
                                    )

                                insight_parts.append(trend_message)

                    if attendance_percentage < 75:
                        insight_parts.append(
                            f"Attendance warning: {attendance_percentage:.1f}%. "
                            "Regular attendance should be a priority."
                        )

                    if lowest_score < 50:
                        insight_parts.append(
                            "Recommendation: review the lowest-scoring assessment "
                            "and arrange focused practice."
                        )
                    elif average_percentage < 70:
                        insight_parts.append(
                            "Recommendation: review difficult topics and practise "
                            "regularly before the next assessment."
                        )
                    else:
                        insight_parts.append(
                            "Recommendation: maintain consistent preparation "
                            "and continue practising weaker topics."
                        )

                    insight = " ".join(insight_parts)

            self.ai_insight_var.set(insight)

            # ------------------------------------------------
            # Preserve every assessment row for display-only filtering.
            self._marks_table_all_rows = []

            for _, row in student_marks.iterrows():
                percentage_value = pd.to_numeric(
                    row.get("Percentage", 0), errors="coerce"
                )
                percentage_display = (
                    f"{percentage_value:.2f}%"
                    if pd.notna(percentage_value)
                    else "N/A"
                )

                self._marks_table_all_rows.append((
                    row.get("Assessment_ID", ""),
                    row.get("Type", ""),
                    row.get("Topic", ""),
                    row.get("Assessment_Date", ""),
                    row.get("Total_Marks", ""),
                    row.get("Obtained_Marks", ""),
                    percentage_display,
                    row.get("Grade", "")
                ))

            self.filter_marks_table()

        except Exception as error:

            messagebox.showerror(
                "Report Error",
                f"Could not generate report.\n\n{error}"
            )


    # ========================================================
    # Print Report
    # ========================================================

    def filter_marks_table(self):
        """Filter visible assessment rows without modifying source data."""
        if not hasattr(self, "marks_tree"):
            return

        query = (
            self.marks_search_var.get().strip().casefold()
            if hasattr(self, "marks_search_var")
            else ""
        )

        for item in self.marks_tree.get_children():
            self.marks_tree.delete(item)

        for values in getattr(self, "_marks_table_all_rows", []):
            text = " ".join(str(value) for value in values).casefold()
            if not query or query in text:
                self.marks_tree.insert("", "end", values=values)

    def print_report(self):

        selected = self.student_var.get().strip()

        if not selected:
            messagebox.showwarning(
                "Select Student",
                "Please select a student first."
            )
            return

        try:
            # Generate the latest PDF first.
            self.export_pdf()

            student_id = selected.split(" - ")[0].strip()

            students, _, _ = load_data()

            student_rows = students[
                students["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ]

            if student_rows.empty:
                return

            student = student_rows.iloc[0]

            name = str(
                student.get("Name", "")
            )

            safe_name = "".join(
                char if char.isalnum() or char in "_-"
                else "_"
                for char in name
            )

            pdf_path = (
                PROJECT_ROOT
                / "reports"
                / f"Student_Report_{student_id}_{safe_name}.pdf"
            )

            if not pdf_path.exists():
                messagebox.showerror(
                    "Print Error",
                    "The report PDF could not be found."
                )
                return

            import os

            os.startfile(
                str(pdf_path)
            )

        except Exception as error:

            messagebox.showerror(
                "Print Report Error",
                f"Could not open the report for printing.\n\n{error}"
            )


    # ========================================================
    # Print Report
    # ========================================================

    def print_report(self):

        selected = self.student_var.get().strip()

        if not selected:
            messagebox.showwarning(
                "Select Student",
                "Please select a student first."
            )
            return

        try:
            # Generate the latest PDF first.
            self.export_pdf()

            student_id = selected.split(" - ")[0].strip()

            students, _, _ = load_data()

            student_rows = students[
                students["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ]

            if student_rows.empty:
                return

            student = student_rows.iloc[0]

            name = str(
                student.get("Name", "")
            )

            safe_name = "".join(
                char if char.isalnum() or char in "_-"
                else "_"
                for char in name
            )

            pdf_path = (
                PROJECT_ROOT
                / "reports"
                / f"Student_Report_{student_id}_{safe_name}.pdf"
            )

            if not pdf_path.exists():
                messagebox.showerror(
                    "Print Error",
                    "The report PDF could not be found."
                )
                return

            import os

            os.startfile(
                str(pdf_path)
            )

        except Exception as error:

            messagebox.showerror(
                "Print Report Error",
                f"Could not open the report for printing.\n\n{error}"
            )


    # ========================================================
    # Export PDF
    # ========================================================

    def export_pdf(self):

        selected = self.student_var.get().strip()

        if not selected:
            messagebox.showwarning(
                "Select Student",
                "Please select a student first."
            )
            return

        student_id = selected.split(" - ")[0].strip()

        try:

            students, attendance, marks = load_data()

            student_rows = students[
                students["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ]

            if student_rows.empty:
                messagebox.showerror(
                    "Student Not Found",
                    f"Student {student_id} was not found."
                )
                return

            student = student_rows.iloc[0]

            name = str(student.get("Name", ""))
            course = str(student.get("Course", ""))
            batch = str(student.get("Batch", ""))
            section = str(student.get("Section", ""))

            student_attendance = attendance[
                attendance["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ]

            total_attendance = len(student_attendance)

            present_count = len(
                student_attendance[
                    student_attendance["Status"]
                    .astype(str)
                    .str.upper()
                    == "PRESENT"
                ]
            )

            attendance_percentage = (
                (present_count / total_attendance) * 100
                if total_attendance > 0
                else 0
            )

            student_marks = marks[
                marks["Student_ID"]
                .astype(str)
                .str.upper()
                == student_id.upper()
            ].copy()

            assessment_count = len(student_marks)

            if assessment_count > 0:
                average_percentage = (
                    pd.to_numeric(
                        student_marks["Percentage"],
                        errors="coerce"
                    )
                    .fillna(0)
                    .mean()
                )
            else:
                average_percentage = 0

            overall_grade = "N/A"

            if (
                not student_marks.empty
                and "Grade" in student_marks.columns
            ):
                grades = student_marks["Grade"].dropna()

                if not grades.empty:
                    overall_grade = str(
                        grades.mode().iloc[0]
                    )

            reports_dir = PROJECT_ROOT / "reports"
            reports_dir.mkdir(
                parents=True,
                exist_ok=True
            )

            safe_name = "".join(
                char if char.isalnum() or char in "_-"
                else "_"
                for char in name
            )

            default_filename = (
                f"Student_Report_{student_id}_{safe_name}.pdf"
            )

            selected_path = filedialog.asksaveasfilename(
                parent=self.root,
                title="Save Student Report PDF",
                initialdir=str(reports_dir),
                initialfile=default_filename,
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )

            if not selected_path:
                return

            pdf_path = Path(selected_path)
            if pdf_path.suffix.lower() != ".pdf":
                pdf_path = pdf_path.with_suffix(".pdf")

            doc = SimpleDocTemplate(
                str(pdf_path),
                pagesize=A4,
                rightMargin=18 * mm,
                leftMargin=18 * mm,
                topMargin=18 * mm,
                bottomMargin=18 * mm
            )

            styles = getSampleStyleSheet()

            title_style = ParagraphStyle(
                "ReportTitle",
                parent=styles["Title"],
                fontName="Helvetica-Bold",
                fontSize=20,
                textColor=colors.HexColor("#172554"),
                alignment=TA_CENTER,
                spaceAfter=4
            )

            subtitle_style = ParagraphStyle(
                "ReportSubtitle",
                parent=styles["Normal"],
                fontSize=10,
                textColor=colors.HexColor("#64748b"),
                alignment=TA_CENTER,
                spaceAfter=16
            )

            section_style = ParagraphStyle(
                "Section",
                parent=styles["Heading2"],
                fontName="Helvetica-Bold",
                fontSize=12,
                textColor=colors.HexColor("#172554"),
                spaceBefore=8,
                spaceAfter=7
            )

            story = []

            story.append(
                Paragraph(
                    "ClassIQ AI",
                    title_style
                )
            )

            story.append(
                Paragraph(
                    "Student Performance Report",
                    subtitle_style
                )
            )

            student_info = [
                ["Student ID", student_id],
                ["Name", name],
                ["Course", course],
                ["Batch", batch],
                ["Section", section]
            ]

            info_table = Table(
                student_info,
                colWidths=[38 * mm, 125 * mm]
            )

            info_table.setStyle(
                TableStyle([
                    (
                        "BACKGROUND",
                        (0, 0),
                        (0, -1),
                        colors.HexColor("#e8eef7")
                    ),
                    (
                        "TEXTCOLOR",
                        (0, 0),
                        (0, -1),
                        colors.HexColor("#172554")
                    ),
                    (
                        "FONTNAME",
                        (0, 0),
                        (0, -1),
                        "Helvetica-Bold"
                    ),
                    (
                        "FONTNAME",
                        (1, 0),
                        (1, -1),
                        "Helvetica"
                    ),
                    (
                        "GRID",
                        (0, 0),
                        (-1, -1),
                        0.5,
                        colors.HexColor("#d6deea")
                    ),
                    (
                        "VALIGN",
                        (0, 0),
                        (-1, -1),
                        "MIDDLE"
                    ),
                    (
                        "TOPPADDING",
                        (0, 0),
                        (-1, -1),
                        7
                    ),
                    (
                        "BOTTOMPADDING",
                        (0, 0),
                        (-1, -1),
                        7
                    )
                ])
            )

            story.append(info_table)

            story.append(
                Paragraph(
                    "Performance Summary",
                    section_style
                )
            )

            kpi_data = [
                [
                    "Attendance",
                    "Assessments",
                    "Average",
                    "Grade"
                ],
                [
                    f"{attendance_percentage:.1f}%",
                    str(assessment_count),
                    f"{average_percentage:.1f}%",
                    overall_grade
                ]
            ]

            kpi_table = Table(
                kpi_data,
                colWidths=[
                    41 * mm,
                    41 * mm,
                    41 * mm,
                    41 * mm
                ]
            )

            kpi_table.setStyle(
                TableStyle([
                    (
                        "BACKGROUND",
                        (0, 0),
                        (-1, 0),
                        colors.HexColor("#172554")
                    ),
                    (
                        "TEXTCOLOR",
                        (0, 0),
                        (-1, 0),
                        colors.white
                    ),
                    (
                        "FONTNAME",
                        (0, 0),
                        (-1, 0),
                        "Helvetica-Bold"
                    ),
                    (
                        "FONTNAME",
                        (0, 1),
                        (-1, 1),
                        "Helvetica-Bold"
                    ),
                    (
                        "FONTSIZE",
                        (0, 0),
                        (-1, -1),
                        9
                    ),
                    (
                        "ALIGN",
                        (0, 0),
                        (-1, -1),
                        "CENTER"
                    ),
                    (
                        "BACKGROUND",
                        (0, 1),
                        (-1, 1),
                        colors.HexColor("#f1f5f9")
                    ),
                    (
                        "TEXTCOLOR",
                        (0, 1),
                        (-1, 1),
                        colors.HexColor("#172554")
                    ),
                    (
                        "GRID",
                        (0, 0),
                        (-1, -1),
                        0.5,
                        colors.HexColor("#d6deea")
                    ),
                    (
                        "TOPPADDING",
                        (0, 0),
                        (-1, -1),
                        8
                    ),
                    (
                        "BOTTOMPADDING",
                        (0, 0),
                        (-1, -1),
                        8
                    )
                ])
            )

            story.append(kpi_table)

            story.append(
                Paragraph(
                    "Attendance Details",
                    section_style
                )
            )

            story.append(
                Paragraph(
                    f"Present: {present_count} / "
                    f"{total_attendance} "
                    f"({attendance_percentage:.2f}%)",
                    styles["Normal"]
                )
            )

            story.append(
                Paragraph(
                    "Marks Details",
                    section_style
                )
            )

            marks_data = [
                [
                    "Assessment ID",
                    "Type",
                    "Topic",
                    "Assessment Date",
                    "Total",
                    "Obtained",
                    "Percentage",
                    "Grade"
                ]
            ]

            for _, row in student_marks.iterrows():

                # Safely format percentage values for PDF export.
                percentage_value = pd.to_numeric(
                    row.get("Percentage", 0),
                    errors="coerce"
                )
                percentage_display = (
                    f"{percentage_value:.2f}%"
                    if pd.notna(percentage_value)
                    else "N/A"
                )

                marks_data.append([
                    str(row.get("Assessment_ID", "")),
                    str(row.get("Type", "")),
                    str(row.get("Topic", "")),
                    str(row.get("Assessment_Date", "")),
                    str(row.get("Total_Marks", "")),
                    str(row.get("Obtained_Marks", "")),
                    percentage_display,
                    str(row.get("Grade", ""))
                ])

            if len(marks_data) == 1:
                marks_data.append(
                    [
                        "No assessments",
                        "",
                        "",
                        "",
                        "",
                        "",
                        "",
                        ""
                    ]
                )

            marks_table = Table(
                marks_data,
                colWidths=[
                    27 * mm,
                    18 * mm,
                    30 * mm,
                    24 * mm,
                    17 * mm,
                    20 * mm,
                    25 * mm,
                    15 * mm
                ],
                repeatRows=1
            )

            marks_table.setStyle(
                TableStyle([
                    (
                        "BACKGROUND",
                        (0, 0),
                        (-1, 0),
                        colors.HexColor("#172554")
                    ),
                    (
                        "TEXTCOLOR",
                        (0, 0),
                        (-1, 0),
                        colors.white
                    ),
                    (
                        "FONTNAME",
                        (0, 0),
                        (-1, 0),
                        "Helvetica-Bold"
                    ),
                    (
                        "FONTNAME",
                        (0, 1),
                        (-1, -1),
                        "Helvetica"
                    ),
                    (
                        "FONTSIZE",
                        (0, 0),
                        (-1, -1),
                        8
                    ),
                    (
                        "ALIGN",
                        (0, 0),
                        (-1, -1),
                        "CENTER"
                    ),
                    (
                        "GRID",
                        (0, 0),
                        (-1, -1),
                        0.5,
                        colors.HexColor("#d6deea")
                    ),
                    (
                        "ROWBACKGROUNDS",
                        (0, 1),
                        (-1, -1),
                        [
                            colors.white,
                            colors.HexColor("#f8fafc")
                        ]
                    ),
                    (
                        "TOPPADDING",
                        (0, 0),
                        (-1, -1),
                        6
                    ),
                    (
                        "BOTTOMPADDING",
                        (0, 0),
                        (-1, -1),
                        6
                    )
                ])
            )

            story.append(marks_table)

            remarks_found = False
            remarks_paragraphs = []

            for _, row in student_marks.iterrows():
                remark = str(row.get("Remarks", "") or "").strip()
                if not remark or remark.lower() == "nan":
                    continue

                assessment_id = str(
                    row.get("Assessment_ID", "") or ""
                ).strip()
                topic = str(row.get("Topic", "") or "").strip()

                label_parts = [
                    value for value in (assessment_id, topic)
                    if value and value.lower() != "nan"
                ]
                label = " - ".join(label_parts)

                safe_label = (
                    label.replace("&", "&amp;")
                    .replace("<", "&lt;")
                    .replace(">", "&gt;")
                )
                safe_remark = (
                    remark.replace("&", "&amp;")
                    .replace("<", "&lt;")
                    .replace(">", "&gt;")
                    .replace("\n", "<br/>")
                )

                prefix = f"<b>{safe_label}:</b> " if safe_label else ""
                remarks_paragraphs.append(
                    Paragraph(prefix + safe_remark, styles["Normal"])
                )
                remarks_paragraphs.append(Spacer(1, 4))
                remarks_found = True

            if remarks_found:
                story.append(Spacer(1, 10))
                story.append(Paragraph("Teacher Remarks", section_style))
                story.extend(remarks_paragraphs)

            story.append(Spacer(1, 12))

            story.append(
                Paragraph(
                    "ClassIQ AI - Student Report System",
                    ParagraphStyle(
                        "Footer",
                        parent=styles["Normal"],
                        fontSize=8,
                        textColor=colors.HexColor("#64748b"),
                        alignment=TA_CENTER
                    )
                )
            )

            doc.build(story)

            messagebox.showinfo(
                "PDF Export Complete",
                f"Student report exported successfully.\n\n"
                f"File:\n{pdf_path}"
            )

        except Exception as error:

            messagebox.showerror(
                "PDF Export Error",
                f"Could not export PDF.\n\n{error}"
            )


def open_reports(parent=None):

    if parent is not None:
        window = tk.Toplevel(parent)
        ReportsWindow(window, parent)
    else:
        window = tk.Toplevel()
        ReportsWindow(window)


def main():

    root = tk.Tk()

    ReportsWindow(root)

    root.mainloop()


if __name__ == "__main__":
    main()











