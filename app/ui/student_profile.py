import os
import io
import shutil
import tempfile
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
from PIL import Image, ImageTk
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from reportlab.lib import colors
from annual_attendance import get_annual_attendance
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    Image as ReportLabImage
)

PROJECT_ROOT = Path(__file__).resolve().parents[2]
EXCEL_FILE = Path(os.environ.get("CLASSIQ_EXCEL_FILE", str(PROJECT_ROOT / "data" / "SMARTCLASS_AI.xlsx"))).resolve()
REPORTS_DIR = PROJECT_ROOT / "reports"
FACES_DIR = PROJECT_ROOT / "data" / "faces"
ACADEMIC_YEAR_FILE = PROJECT_ROOT / "data" / "classiq_selected_academic_year.txt"


def _get_student360_selected_year():
    try:
        year = ACADEMIC_YEAR_FILE.read_text(encoding="utf-8").strip()
        if year.isdigit() and 2026 <= int(year) <= 2090:
            return year
    except OSError:
        pass
    return str(pd.Timestamp.now().year)


def _filter_student360_year(df, date_column):
    if df is None or df.empty:
        return df.copy() if df is not None else df

    result = df.copy()
    selected_year = _get_student360_selected_year()

    if "Academic_Year" in result.columns:
        years = result["Academic_Year"].fillna("").astype(str).str.strip()
    else:
        years = pd.Series("", index=result.index, dtype="object")

    numeric_years = pd.to_numeric(years, errors="coerce")
    whole_years = numeric_years.notna() & numeric_years.mod(1).eq(0)
    years.loc[whole_years] = numeric_years.loc[whole_years].astype(int).astype(str)

    missing = years.eq("")

    if date_column in result.columns:
        dates = pd.to_datetime(result[date_column], errors="coerce")
        valid = missing & dates.notna()
        years.loc[valid] = dates.loc[valid].dt.year.astype(int).astype(str)

    return result.loc[years.eq(selected_year)].copy()


def load_data():
    students = pd.read_excel(
        EXCEL_FILE,
        sheet_name="01_Students"
    )

    attendance = pd.read_excel(
        EXCEL_FILE,
        sheet_name="02_Attendance"
    )

    marks = pd.read_excel(
        EXCEL_FILE,
        sheet_name="08_Marks"
    )

    assignments = pd.read_excel(
        EXCEL_FILE,
        sheet_name="03_Assignments"
    )

    assignment_status = pd.read_excel(
        EXCEL_FILE,
        sheet_name="04_Assignment_Status"
    )

    tests = pd.read_excel(
        EXCEL_FILE,
        sheet_name="05_Tests"
    )

    module_papers = pd.read_excel(
        EXCEL_FILE,
        sheet_name="06_Module_Papers"
    )

    exams = pd.read_excel(
        EXCEL_FILE,
        sheet_name="07_Exams"
    )

    if "Expected_Subjects" not in exams.columns:
        exams["Expected_Subjects"] = pd.NA

    students = _filter_student360_year(students, "Joining_Date")

    return (
        students,
        attendance,
        marks,
        assignments,
        assignment_status,
        tests,
        module_papers,
        exams
    )


# STUDENT360_FIX_APPLIED
def _selected_academic_year():
    """Year chosen on the Dashboard (falls back to the current year)."""
    try:
        text = (PROJECT_ROOT / "data" / "classiq_selected_academic_year.txt").read_text(encoding="utf-8").strip()
        if text.isdigit():
            return int(text)
    except OSError:
        pass
    return datetime.now().year


class StudentProfileWindow:

    def __init__(self, root):
        self.root = root
        self.root.protocol("WM_DELETE_WINDOW", self._close_window)

        self.root.title(
            "ClassIQ AI - Student 360 Profile"
        )

        self.root.geometry(
            "1200x850"
        )

        self.root.minsize(
            1050,
            750
        )
        self.root.after(150, lambda: self.root.state("zoomed"))

        self.root.configure(
            bg="#f4f6f8"
        )

        (
            self.students,
            self.attendance,
            self.marks,
            self.assignments,
            self.assignment_status,
            self.tests,
            self.module_papers,
            self.exams
        ) = load_data()

        self.current_student_id = None
        self.current_student = None
        self.current_attendance = pd.DataFrame()
        self.current_marks = pd.DataFrame()
        self.profile_photo = None

        self._build_style()
        self._build_ui()

        if not self.students.empty:
            self.student_combo.set("Enter Roll Number / Student ID")

    # --------------------------------------------------------
    # STYLE
    # --------------------------------------------------------

    def _build_style(self):

        style = ttk.Style()

        style.theme_use(
            "clam"
        )

        style.configure(
            "Treeview",
            background="white",
            foreground="#172033",
            rowheight=32,
            fieldbackground="white",
            font=("Segoe UI", 9)
        )

        style.configure(
            "Treeview.Heading",
            background="#172554",
            foreground="white",
            font=("Segoe UI Semibold", 9),
            padding=9
        )

        style.map(
            "Treeview",
            background=[
                ("selected", "#dbeafe")
            ],
            foreground=[
                ("selected", "#172033")
            ]
        )

        style.configure(
            "TCombobox",
            background="white",
            foreground="#172033",
            fieldbackground="white",
            padding=7,
            font=("Segoe UI", 10)
        )

        style.map(
            "TCombobox",
            fieldbackground=[
                ("readonly", "white"),
                ("focus", "white"),
                ("!disabled", "white")
            ],
            foreground=[
                ("disabled", "#64748b"),
                ("!disabled", "#172033")
            ]
        )

    # --------------------------------------------------------
    # MAIN UI
    # --------------------------------------------------------

    def _build_ui(self):

        header = tk.Frame(
            self.root,
            bg="#172554",
            height=122
        )

        header.pack(
            fill="x"
        )

        header.pack_propagate(
            False
        )

        tk.Label(
            header,
            text="ClassIQ AI",
            bg="#172554",
            fg="white",
            font=("Segoe UI", 21, "bold")
        ).pack(
            side="left",
            padx=28,
            pady=(12, 0)
        )

        tk.Label(
            header,
            text="Student 360 Profile",
            bg="#172554",
            fg="#cbd5e1",
            font=("Segoe UI", 11)
        ).pack(
            side="left",
            padx=4,
            pady=(17, 0)
        )

        tk.Label(
            header,
            text="[OK] PROFILE SYSTEM ONLINE",
            bg="#172554",
            fg="#86efac",
            font=("Segoe UI", 9, "bold")
        ).pack(
            side="right",
            padx=28
        )

        # ----------------------------------------------------
        # Student Selector
        # ----------------------------------------------------

        selector = tk.Frame(
            self.root,
            bg="#f4f6f8"
        )

        selector.pack(
            fill="x",
            padx=28,
            pady=16
        )

        tk.Label(
            selector,
            text="Select Student",
            bg="#f4f6f8",
            fg="#172033",
            font=("Segoe UI Semibold", 10)
        ).pack(
            side="left"
        )

        self.student_var = tk.StringVar()

        self.student_combo = ttk.Combobox(
            selector,
            textvariable=self.student_var,
            state="normal",
            width=34
        )

        student_values = [
            f"{row.Student_ID} - {row.Name}"
            for row in self.students.itertuples()
        ]

        self.student_combo["values"] = student_values

        self.student_combo.pack(
            side="left",
            padx=12
        )

        # ----------------------------------------------------
        # Academic Month Filter
        # ----------------------------------------------------

        tk.Label(
            selector,
            text="Month",
            bg="#f4f6f8",
            fg="#172033",
            font=("Segoe UI Semibold", 10)
        ).pack(
            side="left",
            padx=(4, 8)
        )

        self.month_var = tk.StringVar(value="All Months")

        self.month_combo = ttk.Combobox(
            selector,
            textvariable=self.month_var,
            state="readonly",
            width=16,
            values=[
                "All Months", "January", "February", "March",
                "April", "May", "June", "July", "August",
                "September", "October", "November", "December"
            ]
        )

        self.month_combo.pack(
            side="left",
            padx=(0, 12)
        )

        self.month_combo.bind(
            "<<ComboboxSelected>>",
            lambda event: self._apply_month_filter()
        )

        load_button = tk.Button(
            selector,
            text="Load Profile",
            command=self.load_profile,
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            activeforeground="white",
            font=("Segoe UI Semibold", 10),
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2"
        )

        load_button.pack(
            side="left",
            padx=(0, 8)
        )

        # ----------------------------------------------------
        # Subject-wise Records Button
        # ----------------------------------------------------

        def open_subject_records():
            from app.ui.subject_wise_records import open_subject_wise_records
            open_subject_wise_records(self.root)

        tk.Button(
            selector,
            text="Subject-wise Records",
            command=open_subject_records,
            bg="#7c3aed",
            fg="white",
            activebackground="#6d28d9",
            activeforeground="white",
            font=("Segoe UI Semibold", 10),
            relief="flat",
            padx=16,
            pady=8,
            cursor="hand2"
        ).pack(side="left", padx=(0, 8))

        # ----------------------------------------------------
        # Export PDF Button
        # ----------------------------------------------------

        self.pdf_button = tk.Button(
            selector,
            text="Export PDF",
            command=self.export_pdf,
            bg="#16a34a",
            fg="white",
            activebackground="#15803d",
            activeforeground="white",
            font=("Segoe UI Semibold", 10),
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2"
        )

        self.pdf_button.pack(
            side="left",
            padx=(0, 8)
        )

        # ----------------------------------------------------
        # Back to Dashboard Button
        # ----------------------------------------------------

        self.back_button = tk.Button(
            selector,
            text="Back to Dashboard",
            command=self.back_to_dashboard,
            bg="#15803d",
            fg="white",
            activebackground="#166534",
            activeforeground="white",
            font=("Segoe UI Semibold", 10),
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2"
        )

        self.back_button.pack(
            side="left",
            padx=(0, 12)
        )
        # ----------------------------------------------------
        # Scrollable Student 360 Content
        # ----------------------------------------------------

        content_area = tk.Frame(
            self.root,
            bg="#f4f6f8"
        )

        content_area.pack(
            fill="both",
            expand=True,
            padx=0,
            pady=(0, 0)
        )

        self.content_canvas = tk.Canvas(
            content_area,
            bg="#f4f6f8",
            highlightthickness=0
        )

        self.content_scrollbar = ttk.Scrollbar(
            content_area,
            orient="vertical",
            command=self.content_canvas.yview
        )

        self.content_canvas.configure(
            yscrollcommand=self.content_scrollbar.set
        )

        self.content_scrollbar.pack(
            side="right",
            fill="y"
        )

        self.content_canvas.pack(
            side="left",
            fill="both",
            expand=True,
            padx=(28, 0),
            pady=(0, 20)
        )

        self.content = tk.Frame(
            self.content_canvas,
            bg="#f4f6f8"
        )

        self.content_window = self.content_canvas.create_window(
            (0, 0),
            window=self.content,
            anchor="nw"
        )

        def _update_content_scrollregion():
            try:
                if self.content_canvas.winfo_exists():
                    self.content_canvas.configure(
                        scrollregion=self.content_canvas.bbox("all")
                    )
            except tk.TclError:
                pass

        self.content.bind(
            "<Configure>",
            lambda event: self.content_canvas.after_idle(
                _update_content_scrollregion
            )
        )

        self.content_canvas.bind(
            "<Configure>",
            lambda event: self.content_canvas.itemconfig(
                self.content_window,
                width=event.width
            )
        )

        def _on_content_mousewheel(event):
            if not event.delta:
                return
            units = int(-event.delta / 120)
            if units == 0:
                units = -1 if event.delta > 0 else 1
            self.content_canvas.yview_scroll(units, "units")

        def _scroll_profile(event):
            try:
                if event.widget.winfo_toplevel() != self.content_canvas.winfo_toplevel():
                    return
                if getattr(event, "num", None) == 4:
                    units = -1
                elif getattr(event, "num", None) == 5:
                    units = 1
                else:
                    delta = getattr(event, "delta", 0)
                    if not delta:
                        return
                    units = int(-delta / 120) or (-1 if delta > 0 else 1)
                self.content_canvas.yview_scroll(units, "units")
            except tk.TclError:
                pass

        self.content_canvas.bind_all("<MouseWheel>", _scroll_profile)
        self.content_canvas.bind_all("<Button-4>", _scroll_profile)
        self.content_canvas.bind_all("<Button-5>", _scroll_profile)

        style = ttk.Style()
        style.configure(
            "Student360.Treeview",
            foreground="#111827",
            background="#ffffff",
            fieldbackground="#ffffff",
            rowheight=34,
            font=("Segoe UI", 9),
            borderwidth=1,
            relief="solid"
        )
        style.configure(
            "Student360.Treeview.Heading",
    background="#172554",
    foreground="#FFFFFF",
            relief="solid",
            borderwidth=1
        )
        style.map(
            "Student360.Treeview",
            background=[("selected", "#dbeafe")],
            foreground=[("selected", "#111827")]
        )
        style.configure(
            "Student360.Treeview.Heading",
            font=("Segoe UI Semibold", 9)
        )

        self._build_info_card()
        self._build_kpis()
        self._build_ai_summary()
        self._build_performance_chart()
        self._build_attendance_table()
        self._build_marks_table()
        self._build_tests_section()
        self._populate_tests()
        self._build_assignments_section()
        self._populate_assignments()
        self._build_presentations_section()
        self._populate_presentations()

    def _build_assignments_section(self):

        card = self._card(self.content)

        card.pack(
            fill="x",
            pady=(14, 0)
        )

        tk.Label(
            card,
            text="ASSIGNMENTS",
            bg="white",
            fg="#172554",
            font=("Segoe UI Semibold", 11)
        ).pack(
            anchor="w",
            padx=18,
            pady=(14, 8)
        )

        controls = tk.Frame(card, bg="white")
        controls.pack(fill="x", padx=18, pady=(0, 12))

        tk.Button(
            controls, text="Add Assignment",
            command=self._add_assignment_record,
            bg="#2563eb", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            controls, text="Edit Selected",
            command=self._edit_assignment_record,
            bg="#d97706", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        tk.Button(
            controls, text="Save",
            command=self._save_assignment_sheet,
            bg="#15803d", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        tk.Button(
            controls, text="Delete Selected",
            command=self._delete_assignment_record,
            bg="#dc2626", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        tk.Button(
            controls, text="Export PDF",
            command=self._export_assignments_pdf,
            bg="#475569", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        columns = (
            "Assignment ID",
            "Title",
            "Module",
            "Total Marks",
            "Issue Date",
            "Due Date",
            "Status",
            "Obtained",
            "Percentage"
        )

        self.assignments_tree = ttk.Treeview(
            card,
            columns=columns,
            show="headings",
            height=12
        )

        widths = {
            "Assignment ID": 150,
            "Title": 220,
            "Module": 160,
            "Total Marks": 105,
            "Issue Date": 120,
            "Due Date": 120,
            "Status": 110,
            "Obtained": 105,
            "Percentage": 110
        }

        for column in columns:
            self.assignments_tree.heading(
                column,
                text=column
            )
            self.assignments_tree.column(
                column,
                width=widths[column],
                anchor="w"
            )

        scrollbar = ttk.Scrollbar(
            card,
            orient="vertical",
            command=self.assignments_tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            card,
            orient="horizontal",
            command=self.assignments_tree.xview
        )

        self.assignments_tree.configure(
            yscrollcommand=scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        self.assignments_tree.pack(
            side="left",
            fill="both",
            expand=True,
            padx=(18, 0),
            pady=(0, 0)
        )

        scrollbar.pack(
            side="right",
            fill="y",
            padx=(0, 18),
            pady=(0, 0)
        )
        horizontal_scrollbar.pack(
            side="bottom",
            fill="x",
            padx=(18, 18),
            pady=(0, 18)
        )


    def _populate_assignments(self):

        if not hasattr(self, "assignments_tree"):
            return

        # Open the result-entry form from the selected assignment row.
        self.assignments_tree.bind(
            "<Double-1>",
            self._edit_assignment_result
        )

        self.assignments_tree.delete(
            *self.assignments_tree.get_children()
        )

        if self.assignments.empty:
            return

        assignments_df = self._filter_by_selected_month(
            self.assignments,
            "Due_Date"
        )

        student_id = str(
            self.student_var.get()
        ).split(" - ")[0].strip()

        status_df = self.assignment_status.copy()

        visible_assignment_ids = set(
            assignments_df["Assignment_ID"].astype(str).str.strip()
        )

        if not status_df.empty:
            status_df = status_df[
                status_df["Assignment_ID"].astype(str).str.strip().isin(
                    visible_assignment_ids
                )
            ].copy()

        if not status_df.empty and "Student_ID" in status_df.columns:
            status_df["Student_ID"] = status_df["Student_ID"].astype(str).str.strip()
            status_df = status_df[
                status_df["Student_ID"] == student_id
            ]

        for _, row in assignments_df.iterrows():

            assignment_id = str(
                row.get("Assignment_ID", "")
            )

            status = ""
            obtained = ""
            percentage = ""

            if not status_df.empty:
                matches = status_df[
                    status_df["Assignment_ID"].astype(str).str.strip()
                    == assignment_id
                ]

                if not matches.empty:
                    status_row = matches.iloc[0]
                    status = str(
                        status_row.get("Status", "")
                    )
                    obtained = str(
                        status_row.get("Obtained_Marks", "")
                    )
                    percentage = str(
                        status_row.get("Percentage", "")
                    )

            values = (
                assignment_id,
                str(row.get("Title", "")),
                str(row.get("Module", "")),
                str(row.get("Total_Marks", "")),
                str(row.get("Issue_Date", "")),
                str(row.get("Due_Date", "")),
                status,
                obtained,
                percentage
            )

            self.assignments_tree.insert(
                "",
                "end",
                values=values
            )

    def _edit_assignment_result(self, event=None):
        """Enter or update the selected student's result for an assignment."""
        if not hasattr(self, "assignments_tree"):
            return

        selected = self.assignments_tree.selection()
        if event is not None:
            item = self.assignments_tree.identify_row(event.y)
            if item:
                self.assignments_tree.selection_set(item)
                selected = (item,)

        if not selected:
            return

        values = self.assignments_tree.item(selected[0], "values")
        if not values:
            return

        assignment_id = str(values[0]).strip()
        student_id = str(
            self.student_var.get()
        ).split(" - ")[0].strip()

        if not assignment_id or not student_id:
            messagebox.showwarning(
                "Assignment Result",
                "Select a student and an assignment first.",
                parent=self.root
            )
            return

        assignment_matches = self.assignments[
            self.assignments["Assignment_ID"].astype(str).str.strip()
            .eq(assignment_id)
        ]
        if len(assignment_matches) != 1:
            messagebox.showerror(
                "Assignment Result",
                "The selected assignment could not be matched uniquely.",
                parent=self.root
            )
            return

        assignment = assignment_matches.iloc[0]
        total_marks = pd.to_numeric(
            pd.Series([assignment.get("Total_Marks")]),
            errors="coerce"
        ).iloc[0]

        if pd.isna(total_marks) or total_marks <= 0:
            messagebox.showerror(
                "Assignment Result",
                "This assignment has an invalid Total Marks value.",
                parent=self.root
            )
            return

        required = [
            "Assignment_ID", "Student_ID", "Name",
            "Status", "Obtained_Marks", "Percentage"
        ]
        status_df = self.assignment_status.copy()

        if not all(column in status_df.columns for column in required):
            messagebox.showerror(
                "Assignment Result",
                "The Assignment Status columns do not match the expected schema.",
                parent=self.root
            )
            return

        mask = (
            status_df["Assignment_ID"].astype(str).str.strip().eq(assignment_id)
            & status_df["Student_ID"].astype(str).str.strip().eq(student_id)
        )
        matches = status_df.index[mask]

        if len(matches) > 1:
            messagebox.showerror(
                "Duplicate Assignment Results",
                "Multiple result rows exist for this student and assignment. "
                "Please review them before editing; no row was changed.",
                parent=self.root
            )
            return

        existing = status_df.loc[matches[0]] if len(matches) == 1 else None
        dialog = tk.Toplevel(self.root)
        dialog.title("Assignment Result")
        dialog.geometry("430x260")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.configure(bg="white")

        tk.Label(
            dialog,
            text=f"{assignment.get('Title', assignment_id)}",
            bg="white",
            fg="#172554",
            font=("Segoe UI Semibold", 12),
            wraplength=390
        ).pack(anchor="w", padx=20, pady=(18, 6))

        tk.Label(
            dialog,
            text=f"Student ID: {student_id}    Total Marks: {total_marks:g}",
            bg="white",
            fg="#475569",
            font=("Segoe UI", 9)
        ).pack(anchor="w", padx=20, pady=(0, 12))

        tk.Label(
            dialog,
            text="Obtained Marks",
            bg="white",
            fg="#475569",
            font=("Segoe UI Semibold", 9)
        ).pack(anchor="w", padx=20)

        obtained_entry = ttk.Entry(dialog, width=30)
        obtained_entry.pack(anchor="w", padx=20, pady=(4, 10))

        if existing is not None:
            previous_obtained = existing.get("Obtained_Marks", "")
            if not pd.isna(previous_obtained):
                obtained_entry.insert(0, str(previous_obtained))

        def save_result():
            text = obtained_entry.get().strip()
            try:
                obtained = float(text)
            except (TypeError, ValueError):
                messagebox.showwarning(
                    "Invalid Marks",
                    "Enter Obtained Marks as a number.",
                    parent=dialog
                )
                return

            if obtained < 0 or obtained > float(total_marks):
                messagebox.showwarning(
                    "Invalid Marks",
                    f"Obtained Marks must be between 0 and {float(total_marks):g}.",
                    parent=dialog
                )
                return

            percentage = round(obtained / float(total_marks) * 100, 2)

            updated = status_df.copy(deep=True)
            if len(matches) == 1:
                idx = matches[0]
                updated.at[idx, "Name"] = str(
                    self.current_student.get("Name", "")
                    if self.current_student is not None else ""
                )
                updated.at[idx, "Status"] = "Submitted"
                updated.at[idx, "Obtained_Marks"] = obtained
                updated.at[idx, "Percentage"] = percentage
            else:
                name = (
                    str(self.current_student.get("Name", ""))
                    if self.current_student is not None else ""
                )
                record = {
                    "Assignment_ID": assignment_id,
                    "Student_ID": student_id,
                    "Name": name,
                    "Status": "Submitted",
                    "Obtained_Marks": obtained,
                    "Percentage": percentage
                }
                updated = pd.concat(
                    [updated, pd.DataFrame([record], columns=updated.columns)],
                    ignore_index=True
                )

            previous = self.assignment_status
            self.assignment_status = updated

            if not self._save_assignment_status_sheet():
                self.assignment_status = previous
                return

            dialog.destroy()
            self._populate_assignments()
            messagebox.showinfo(
                "Assignment Result",
                f"Result saved: {obtained:g}/{float(total_marks):g} "
                f"({percentage:.2f}%).",
                parent=self.root
            )

        buttons = tk.Frame(dialog, bg="white")
        buttons.pack(fill="x", padx=20, pady=(8, 16))

        tk.Button(
            buttons,
            text="Save Result",
            command=save_result,
            bg="#15803d",
            fg="white",
            relief="flat",
            padx=14,
            pady=7
        ).pack(side="left")

        tk.Button(
            buttons,
            text="Cancel",
            command=dialog.destroy,
            padx=14,
            pady=7
        ).pack(side="left", padx=8)

    def _save_assignment_status_sheet(self):
        """Safely save assignment results without replacing other workbook sheets."""
        import tempfile
        import shutil
        from datetime import datetime
        from openpyxl import load_workbook

        required = [
            "Assignment_ID", "Student_ID", "Name",
            "Status", "Obtained_Marks", "Percentage"
        ]
        staged_path = None

        try:
            if not all(column in self.assignment_status.columns for column in required):
                raise ValueError("Assignment Status columns do not match the expected schema.")

            with tempfile.NamedTemporaryFile(
                prefix="classiq_assignment_status_",
                suffix=".xlsx",
                dir=str(EXCEL_FILE.parent),
                delete=False
            ) as temp_file:
                staged_path = Path(temp_file.name)

            shutil.copy2(EXCEL_FILE, staged_path)

            original_book = load_workbook(EXCEL_FILE, read_only=True)
            original_sheets = list(original_book.sheetnames)
            original_book.close()

            with pd.ExcelWriter(
                staged_path,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="replace"
            ) as writer:
                self.assignment_status.to_excel(
                    writer,
                    sheet_name="04_Assignment_Status",
                    index=False
                )

            check_book = load_workbook(staged_path, read_only=True)
            if list(check_book.sheetnames) != original_sheets:
                check_book.close()
                raise ValueError("Workbook sheet list changed during staging.")
            check_book.close()

            check = pd.read_excel(
                staged_path,
                sheet_name="04_Assignment_Status"
            )
            if not all(column in check.columns for column in required):
                raise ValueError("Saved Assignment Status headers failed verification.")
            if len(check) != len(self.assignment_status):
                raise ValueError("Saved Assignment Status row count failed verification.")

            backup_dir = EXCEL_FILE.parent / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / (
                "SMARTCLASS_AI_BACKUP_ASSIGNMENT_STATUS_"
                + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                + ".xlsx"
            )
            shutil.copy2(EXCEL_FILE, backup_path)

            os.replace(staged_path, EXCEL_FILE)
            staged_path = None
            return True

        except Exception as exc:
            messagebox.showerror(
                "Assignment Result",
                "The assignment result could not be saved. "
                "The original workbook was retained.\n\n"
                f"Details: {exc}",
                parent=self.root
            )
            return False

        finally:
            if staged_path is not None:
                try:
                    staged_path.unlink(missing_ok=True)
                except OSError:
                    pass

    def _save_assignment_sheet(self, show_message=True):
        """Safely save only the assignments worksheet."""
        required = [
            "Assignment_ID", "Title", "Module",
            "Total_Marks", "Issue_Date", "Due_Date"
        ]

        if not all(column in self.assignments.columns for column in required):
            messagebox.showerror(
                "Save Assignments",
                "Assignments columns do not match the expected schema.",
                parent=self.root
            )
            return False

        import tempfile
        import shutil
        from datetime import datetime
        from openpyxl import load_workbook

        staged_path = None

        try:
            with tempfile.NamedTemporaryFile(
                prefix="classiq_assignments_",
                suffix=".xlsx",
                dir=str(EXCEL_FILE.parent),
                delete=False
            ) as temp_file:
                staged_path = Path(temp_file.name)

            shutil.copy2(EXCEL_FILE, staged_path)

            with pd.ExcelWriter(
                staged_path,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="replace"
            ) as writer:
                self.assignments[required].to_excel(
                    writer,
                    sheet_name="03_Assignments",
                    index=False
                )

            workbook = load_workbook(staged_path, read_only=True)
            expected_sheets = {
                "01_Students", "02_Attendance", "03_Assignments",
                "04_Assignment_Status", "05_Tests", "06_Module_Papers",
                "07_Exams", "08_Marks", "09_Leaves", "10_Monthly_Report",
                "11_Performance", "12_Dashboard", "13_Settings",
                "14_System_Log", "15_Academic_Calendar"
            }
            missing = expected_sheets - set(workbook.sheetnames)
            workbook.close()

            if missing:
                raise ValueError(
                    "Staged workbook is missing required sheets: "
                    + ", ".join(sorted(missing))
                )

            check = pd.read_excel(
                staged_path,
                sheet_name="03_Assignments"
            )
            if list(check.columns) != required:
                raise ValueError("Saved assignment columns failed verification.")

            # Keep a safety backup immediately before replacing the workbook.
            backup_dir = EXCEL_FILE.parent / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / (
                "SMARTCLASS_AI_BACKUP_ASSIGNMENTS_"
                + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                + ".xlsx"
            )
            shutil.copy2(EXCEL_FILE, backup_path)

            os.replace(staged_path, EXCEL_FILE)
            staged_path = None

            if show_message:
                messagebox.showinfo(
                    "Save Assignments",
                    "Assignments saved successfully.\n"
                    f"Safety backup created:\n{backup_path}",
                    parent=self.root
                )
            return True

        except Exception as exc:
            messagebox.showerror(
                "Save Assignments",
                f"Could not save assignments. The existing workbook was not "
                f"intentionally replaced.\n\nDetails: {exc}",
                parent=self.root
            )
            return False

        finally:
            if staged_path is not None:
                try:
                    staged_path.unlink(missing_ok=True)
                except OSError:
                    pass

    def _open_assignment_dialog(self, mode="add", row_data=None):
        """Open a validated Add/Edit Assignment form."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Add Assignment" if mode == "add" else "Edit Assignment")
        dialog.geometry("470x470")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.configure(bg="white")

        fields = [
            ("Assignment_ID", "Assignment ID"),
            ("Title", "Title"),
            ("Module", "Module"),
            ("Total_Marks", "Total Marks"),
            ("Issue_Date", "Issue Date (YYYY-MM-DD)"),
            ("Due_Date", "Due Date (YYYY-MM-DD)")
        ]
        entries = {}

        for index, (column, label) in enumerate(fields):
            tk.Label(
                dialog,
                text=label,
                bg="white",
                font=("Segoe UI", 10)
            ).grid(row=index, column=0, sticky="w", padx=18, pady=10)

            entry = ttk.Entry(dialog, width=32)
            entry.grid(row=index, column=1, padx=18, pady=10)

            if row_data is not None:
                value = row_data.get(column, "")
                entry.insert(0, "" if pd.isna(value) else str(value))

            entries[column] = entry

        if mode == "edit":
            entries["Assignment_ID"].configure(state="readonly")

        def commit():
            values = {
                key: entry.get().strip()
                for key, entry in entries.items()
            }

            if not values["Assignment_ID"] or not values["Title"]:
                messagebox.showwarning(
                    "Validation",
                    "Assignment ID and Title are required.",
                    parent=dialog
                )
                return

            try:
                total = float(values["Total_Marks"])
                if total <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning(
                    "Validation",
                    "Total Marks must be a number greater than zero.",
                    parent=dialog
                )
                return

            try:
                issue_date = pd.to_datetime(
                    values["Issue_Date"],
                    format="%Y-%m-%d",
                    errors="raise"
                )
                due_date = pd.to_datetime(
                    values["Due_Date"],
                    format="%Y-%m-%d",
                    errors="raise"
                )
                if due_date < issue_date:
                    raise ValueError("Due Date precedes Issue Date.")
                values["Issue_Date"] = issue_date.strftime("%Y-%m-%d")
                values["Due_Date"] = due_date.strftime("%Y-%m-%d")
            except (ValueError, TypeError):
                messagebox.showwarning(
                    "Validation",
                    "Enter valid dates as YYYY-MM-DD and ensure Due Date "
                    "is not earlier than Issue Date.",
                    parent=dialog
                )
                return

            values["Total_Marks"] = total
            ids = self.assignments["Assignment_ID"].astype(str).str.strip()
            duplicate = ids.eq(values["Assignment_ID"])

            if mode == "edit" and row_data is not None:
                duplicate &= self.assignments.index != row_data["_index"]

            if duplicate.any():
                messagebox.showwarning(
                    "Duplicate Assignment ID",
                    "This Assignment ID already exists.",
                    parent=dialog
                )
                return

            previous = self.assignments.copy(deep=True)

            if mode == "add":
                self.assignments = pd.concat(
                    [
                        self.assignments,
                        pd.DataFrame([values], columns=previous.columns)
                    ],
                    ignore_index=True
                )
            else:
                idx = row_data["_index"]
                for column, value in values.items():
                    self.assignments.at[idx, column] = value

            if not self._save_assignment_sheet(show_message=False):
                self.assignments = previous
                return

            self._populate_assignments()
            dialog.destroy()
            messagebox.showinfo(
                "Success",
                "Assignment saved successfully.",
                parent=self.root
            )

        tk.Button(
            dialog,
            text="Save Assignment",
            command=commit,
            bg="#15803d",
            fg="white",
            relief="flat",
            padx=20,
            pady=8
        ).grid(row=len(fields), column=0, padx=18, pady=18)

        tk.Button(
            dialog,
            text="Cancel",
            command=dialog.destroy,
            padx=20,
            pady=8
        ).grid(row=len(fields), column=1, sticky="w", padx=18, pady=18)

    def _add_assignment_record(self):
        self._open_assignment_dialog("add")

    def _edit_assignment_record(self):
        selected = self.assignments_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Assignment",
                "Please select an assignment to edit.",
                parent=self.root
            )
            return

        values = self.assignments_tree.item(selected[0], "values")
        assignment_id = str(values[0]).strip()
        matches = self.assignments.index[
            self.assignments["Assignment_ID"].astype(str).str.strip()
            .eq(assignment_id)
        ]

        if len(matches) != 1:
            messagebox.showerror(
                "Edit Assignment",
                "Could not uniquely identify this assignment.",
                parent=self.root
            )
            return

        row_data = self.assignments.loc[matches[0]].to_dict()
        row_data["_index"] = matches[0]
        self._open_assignment_dialog("edit", row_data)

    def _delete_assignment_record(self):
        selected = self.assignments_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Assignment",
                "Please select an assignment to delete.",
                parent=self.root
            )
            return

        assignment_id = str(
            self.assignments_tree.item(selected[0], "values")[0]
        ).strip()

        matches = self.assignments.index[
            self.assignments["Assignment_ID"].astype(str).str.strip().eq(
                assignment_id
            )
        ]
        if len(matches) != 1:
            messagebox.showerror(
                "Delete Assignment",
                "Could not uniquely identify this assignment.",
                parent=self.root
            )
            return

        status_df = self.assignment_status
        if (
            not status_df.empty
            and "Assignment_ID" in status_df.columns
            and status_df["Assignment_ID"].astype(str).str.strip()
            .eq(assignment_id).any()
        ):
            messagebox.showwarning(
                "Assignment Has Linked Records",
                "Deletion remains blocked because this assignment has linked "
                "student submission/status records. This protects those records.",
                parent=self.root
            )
            return

        if not messagebox.askyesno(
            "Move Assignment to Recycle Bin",
            f"Move assignment '{assignment_id}' to the Recycle Bin?",
            parent=self.root
        ):
            return

        previous = self.assignments.copy(deep=True)
        archive_entry = None
        row = self.assignments.loc[matches[0]]
        title = str(row.get("Title", "") or assignment_id)

        try:
            archive_entry, backup_name = _archive_profile_record(
                "assignment", "03_Assignments", row,
                student_id="", student_name=title
            )
            self.assignments = self.assignments.drop(
                index=matches[0]
            ).reset_index(drop=True)

            if not self._save_assignment_sheet(show_message=False):
                self.assignments = previous
                _discard_profile_archive(archive_entry)
                self._populate_assignments()
                return

        except Exception as error:
            self.assignments = previous
            messagebox.showerror(
                "Recycle Bin Error",
                f"Could not safely archive the assignment.\n\n{error}",
                parent=self.root
            )
            return

        warning = _log_profile_recycle_action(
            "Assignment Moved to Recycle Bin",
            f"{assignment_id} - {title}"
        )
        self._populate_assignments()
        messagebox.showinfo(
            "Assignment Archived",
            f"Assignment moved to the Recycle Bin. Safety backup: {backup_name}."
            + warning,
            parent=self.root
        )

    def _export_assignments_pdf(self):
        """Export the currently visible assignments table to PDF."""
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save Assignments PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="ClassIQ_Assignments.pdf"
        )
        if not path:
            return

        rows = [[
            "Assignment ID", "Title", "Module", "Total Marks",
            "Issue Date", "Due Date", "Status", "Obtained", "Percentage"
        ]]

        for item in self.assignments_tree.get_children():
            rows.append([
                "-" if value is None or str(value).lower() == "nan"
                or str(value).strip() == "" else str(value)
                for value in self.assignments_tree.item(item, "values")
            ])

        if len(rows) == 1:
            rows.append(["-", "No assignment records", "-", "-", "-", "-", "-", "-", "-"])

        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

            doc = SimpleDocTemplate(path, pagesize=landscape(A4))
            table = Table(rows, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white, colors.HexColor("#f1f5f9")
                ]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("PADDING", (0, 0), (-1, -1), 6)
            ]))
            doc.build([table])
            messagebox.showinfo(
                "PDF Export",
                f"Assignments PDF saved:\n{path}",
                parent=self.root
            )
        except Exception as exc:
            messagebox.showerror(
                "PDF Export",
                f"Could not create assignments PDF:\n{exc}",
                parent=self.root
            )

    # --------------------------------------------------------
    # TESTS
    # --------------------------------------------------------

    def _build_tests_section(self):

        card = self._card(self.content)

        card.pack(
            fill="x",
            pady=(14, 0)
        )

        tk.Label(
            card,
            text="TESTS",
            bg="white",
            fg="#172554",
            font=("Segoe UI Semibold", 11)
        ).pack(
            anchor="w",
            padx=18,
            pady=(14, 8)
        )

        # Tests management controls
        controls = tk.Frame(card, bg="white")
        controls.pack(fill="x", padx=18, pady=(0, 12))

        tk.Button(
            controls, text="Add Test",
            command=self._add_test_record,
            bg="#15803d", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            controls, text="Edit Selected",
            command=self._edit_test_record,
            bg="#2563eb", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        tk.Button(
            controls, text="Save",
            command=self._save_test_sheet,
            bg="#0f766e", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        tk.Button(
            controls, text="Delete Selected",
            command=self._delete_test_record,
            bg="#dc2626", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        tk.Button(
            controls, text="Export PDF",
            command=self._export_tests_pdf,
            bg="#7c3aed", fg="white", relief="flat",
            padx=12, pady=6, cursor="hand2"
        ).pack(side="left", padx=6)

        self.test_search_var = tk.StringVar()
        tk.Label(controls, text="Search:", bg="white", fg="#172554").pack(side="right", padx=(8, 4))
        test_search_entry = tk.Entry(controls, textvariable=self.test_search_var, width=24, bg="#FFFFFF", fg="#172033", insertbackground="#172033", selectbackground="#BFDBFE", selectforeground="#172033")
        test_search_entry.pack(side="right", padx=(0, 4))
        self.test_search_var.trace_add("write", lambda *_: self._populate_tests())

        columns = (
            "Test ID",
            "Title",
            "Module",
            "Total Marks",
            "Test Date",
            "Teacher Remarks"
        )

        self.tests_tree = ttk.Treeview(
            card,
            columns=columns,
            show="headings",
            height=12
        )

        widths = {
            "Test ID": 150,
            "Title": 260,
            "Module": 200,
            "Total Marks": 120,
            "Test Date": 140,
            "Teacher Remarks": 260
        }

        for column in columns:
            self.tests_tree.heading(
                column,
                text=column
            )
            self.tests_tree.column(
                column,
                width=widths[column],
                anchor="w"
            )

        scrollbar = ttk.Scrollbar(
            card,
            orient="vertical",
            command=self.tests_tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            card,
            orient="horizontal",
            command=self.tests_tree.xview
        )

        self.tests_tree.configure(
            yscrollcommand=scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        self.tests_tree.bind(
            "<Double-1>",
            self._enter_test_result
        )

        self.tests_tree.pack(
            side="left",
            fill="both",
            expand=True,
            padx=(18, 0),
            pady=(0, 0)
        )

        scrollbar.pack(
            side="right",
            fill="y",
            padx=(0, 18),
            pady=(0, 0)
        )
        horizontal_scrollbar.pack(
            side="bottom",
            fill="x",
            padx=(18, 18),
            pady=(0, 18)
        )

    def _save_test_sheet(self):
        """Save only the Tests dataframe to the 05_Tests worksheet."""
        required = ["Test_ID", "Title", "Module", "Total_Marks", "Test_Date"]
        if not all(column in self.tests.columns for column in required):
            messagebox.showerror("Save Tests", "Tests sheet columns do not match the expected schema.", parent=self.root)
            return False

        try:
            with pd.ExcelWriter(
                EXCEL_FILE,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="replace"
            ) as writer:
                self.tests.to_excel(writer, sheet_name="05_Tests", index=False)

            messagebox.showinfo("Save Tests", "Tests saved successfully.", parent=self.root)
            return True
        except Exception as exc:
            messagebox.showerror("Save Tests", f"Could not save Tests sheet:\n{exc}", parent=self.root)
            return False

    def _open_test_dialog(self, mode="add", row_data=None):
        """Open a validated Add/Edit Test form."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Add Test" if mode == "add" else "Edit Test")
        dialog.geometry("430x390")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.configure(bg="white")

        fields = [
            ("Test_ID", "Test ID"),
            ("Title", "Title"),
            ("Module", "Module"),
            ("Total_Marks", "Total Marks"),
            ("Test_Date", "Test Date (YYYY-MM-DD)")
        ]
        entries = {}

        for index, (column, label) in enumerate(fields):
            tk.Label(
                dialog, text=label, bg="white",
                font=("Segoe UI", 10)
            ).grid(row=index, column=0, sticky="w", padx=18, pady=10)

            entry = ttk.Entry(dialog, width=34)
            entry.grid(row=index, column=1, padx=18, pady=10)

            if row_data is not None:
                value = row_data.get(column, "")
                entry.insert(0, "" if pd.isna(value) else str(value))
            entries[column] = entry

        if mode == "edit":
            entries["Test_ID"].configure(state="readonly")

        def commit():
            values = {key: entry.get().strip() for key, entry in entries.items()}

            if not values["Test_ID"] or not values["Title"]:
                messagebox.showwarning(
                    "Validation", "Test ID and Title are required.", parent=dialog
                )
                return

            try:
                total = float(values["Total_Marks"])
                if total <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning(
                    "Validation", "Total Marks must be a number greater than zero.", parent=dialog
                )
                return

            try:
                parsed_date = pd.to_datetime(
                    values["Test_Date"], format="%Y-%m-%d", errors="raise"
                )
                values["Test_Date"] = parsed_date.strftime("%Y-%m-%d")
            except (ValueError, TypeError):
                messagebox.showwarning(
                    "Validation", "Enter Test Date as YYYY-MM-DD.", parent=dialog
                )
                return

            values["Total_Marks"] = total
            duplicate = self.tests["Test_ID"].astype(str).str.strip().eq(values["Test_ID"])
            if mode == "edit" and row_data is not None:
                duplicate &= self.tests.index != row_data.get("_index")

            if duplicate.any():
                messagebox.showwarning(
                    "Duplicate Test ID", "This Test ID already exists.", parent=dialog
                )
                return

            previous = self.tests.copy(deep=True)
            if mode == "add":
                self.tests = pd.concat(
                    [self.tests, pd.DataFrame([values])],
                    ignore_index=True
                )
            else:
                idx = row_data["_index"]
                for column, value in values.items():
                    self.tests.at[idx, column] = value

            # Save immediately so the form's Save action persists the record.
            try:
                with pd.ExcelWriter(
                    EXCEL_FILE, engine="openpyxl",
                    mode="a", if_sheet_exists="replace"
                ) as writer:
                    self.tests.to_excel(writer, sheet_name="05_Tests", index=False)
            except Exception as exc:
                self.tests = previous
                messagebox.showerror(
                    "Save Failed", f"Could not save the test:\n{exc}", parent=dialog
                )
                return

            self._populate_tests()
            dialog.destroy()
            messagebox.showinfo(
                "Success", "Test record saved successfully.", parent=self.root
            )

        tk.Button(
            dialog, text="Save Test", command=commit,
            bg="#15803d", fg="white", relief="flat",
            padx=20, pady=8
        ).grid(row=len(fields), column=0, padx=18, pady=18)

        tk.Button(
            dialog, text="Cancel", command=dialog.destroy,
            padx=20, pady=8
        ).grid(row=len(fields), column=1, sticky="w", padx=18, pady=18)

    def _enter_test_result(self, event=None):
        """Open the current student's result form for the selected test."""
        if not getattr(self, "current_student_id", None):
            messagebox.showwarning(
                "Student Required",
                "Please load a student profile before entering test results.",
                parent=self.root
            )
            return

        selected = self.tests_tree.selection()
        if event is not None:
            item = self.tests_tree.identify_row(event.y)
            if not item:
                return
            self.tests_tree.selection_set(item)
            selected = (item,)

        if not selected:
            return

        values = self.tests_tree.item(selected[0], "values")
        if len(values) < 5:
            return

        test_id, title, module, total_text, test_date = values[:5]
        test_id = str(test_id).strip()

        if not test_id:
            messagebox.showwarning(
                "Test Result",
                "The selected test has no Test ID.",
                parent=self.root
            )
            return

        try:
            total_marks = float(total_text)
            if total_marks <= 0:
                raise ValueError
        except (TypeError, ValueError):
            messagebox.showwarning(
                "Test Result",
                "The selected test has an invalid Total Marks value.",
                parent=self.root
            )
            return

        student_id = str(self.current_student_id).strip()
        if not all(
            column in self.marks.columns
            for column in ("Assessment_ID", "Student_ID", "Type")
        ):
            messagebox.showerror(
                "Test Result",
                "The existing Marks columns do not match the expected schema.",
                parent=self.root
            )
            return

        result_mask = (
            self.marks["Assessment_ID"].astype(str).str.strip().str.casefold().eq(
                test_id.casefold()
            )
            & self.marks["Student_ID"].astype(str).str.strip().str.casefold().eq(
                student_id.casefold()
            )
            & self.marks["Type"].astype(str).str.strip().str.casefold().eq("test")
        )
        result_matches = self.marks.index[result_mask]

        if len(result_matches) > 1:
            messagebox.showerror(
                "Test Result",
                "Multiple Test results already exist for this student and Test ID. "
                "Please review the records before editing.",
                parent=self.root
            )
            return

        if len(result_matches) == 1:
            result_row = self.marks.loc[result_matches[0]].to_dict()

            existing_subject = result_row.get("Subject", "")
            if pd.isna(existing_subject) or not str(existing_subject).strip():
                test_match = self.tests[
                    self.tests["Test_ID"].astype(str).str.strip().eq(test_id)
                ] if "Test_ID" in self.tests.columns else pd.DataFrame()

                if len(test_match) == 1:
                    result_row["Subject"] = str(
                        test_match.iloc[0].get("Module", "")
                    ).strip()

            self._open_assessment_dialog(
                mode="edit",
                row_data=result_row,
                forced_type="Test"
            )
            return

        prefill = {
            "Assessment_ID": test_id,
            "Type": "Test",
            "Subject": str(module).strip(),
            "Topic": str(title).strip(),
            "Total_Marks": total_marks,
            "Assessment_Date": str(test_date).strip(),
            "Remarks": ""
        }
        self._open_assessment_dialog(
            mode="add",
            row_data=prefill,
            forced_type="Test"
        )

    def _add_test_record(self):
        self._open_test_dialog("add")

    def _edit_test_record(self):
        selected = self.tests_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Test", "Please select a test to edit.", parent=self.root
            )
            return

        values = self.tests_tree.item(selected[0], "values")
        test_id = str(values[0]).strip()
        matches = self.tests.index[
            self.tests["Test_ID"].astype(str).str.strip().eq(test_id)
        ]
        if len(matches) != 1:
            messagebox.showerror(
                "Edit Test", "Could not uniquely identify this test.", parent=self.root
            )
            return

        row_data = self.tests.loc[matches[0]].to_dict()
        row_data["_index"] = matches[0]
        self._open_test_dialog("edit", row_data)

    def _delete_test_record(self):
        selected = self.tests_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Test", "Please select a test to delete.", parent=self.root
            )
            return

        test_id = str(self.tests_tree.item(selected[0], "values")[0]).strip()
        matches = self.tests.index[
            self.tests["Test_ID"].astype(str).str.strip().eq(test_id)
        ]
        if len(matches) != 1:
            messagebox.showerror(
                "Delete Test", "Could not uniquely identify this test.", parent=self.root
            )
            return

        if not messagebox.askyesno(
            "Move Test to Recycle Bin",
            f"Move test '{test_id}' to the Recycle Bin?",
            parent=self.root
        ):
            return

        previous = self.tests.copy(deep=True)
        row = self.tests.loc[matches[0]]
        title = str(row.get("Title", "") or test_id)
        archive_entry = None

        try:
            archive_entry, backup_name = _archive_profile_record(
                "test", "05_Tests", row,
                student_id="", student_name=title
            )
            self.tests = self.tests.drop(
                index=matches[0]
            ).reset_index(drop=True)

            if not self._save_test_sheet():
                self.tests = previous
                _discard_profile_archive(archive_entry)
                self._populate_tests()
                return

        except Exception as error:
            self.tests = previous
            messagebox.showerror(
                "Recycle Bin Error",
                f"Could not safely archive the test.\n\n{error}",
                parent=self.root
            )
            return

        warning = _log_profile_recycle_action(
            "Test Moved to Recycle Bin", f"{test_id} - {title}"
        )
        self._populate_tests()
        messagebox.showinfo(
            "Test Archived",
            f"Test moved to the Recycle Bin. Safety backup: {backup_name}."
            + warning,
            parent=self.root
        )

    def _export_tests_pdf(self):
        """Export the currently displayed Tests records to a chosen PDF path."""
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
        from reportlab.lib import colors

        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save Tests PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="ClassIQ_Tests.pdf"
        )
        if not path:
            return

        rows = [["Test ID", "Title", "Module", "Total Marks", "Test Date"]]
        for item in self.tests_tree.get_children():
            rows.append([
                "-" if value is None or str(value).lower() == "nan" or str(value).strip() == "" else str(value)
                for value in self.tests_tree.item(item, "values")
            ])

        if len(rows) == 1:
            rows.append(["-", "No test records", "-", "-", "-"])

        try:
            doc = SimpleDocTemplate(path, pagesize=landscape(A4))
            table = Table(rows, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f1f5f9")]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("PADDING", (0, 0), (-1, -1), 7),
            ]))
            doc.build([table])
            messagebox.showinfo("PDF Export", f"Tests PDF saved:\n{path}", parent=self.root)
        except Exception as exc:
            messagebox.showerror("PDF Export", f"Could not create PDF:\n{exc}", parent=self.root)

    def _populate_tests(self):

        if not hasattr(self, "tests_tree"):
            return

        for item in self.tests_tree.get_children():
            self.tests_tree.delete(item)

        if self.tests.empty:
            return

        tests_df = self._filter_by_selected_month(
            self.tests,
            "Test_Date"
        )

        student_id = str(getattr(self, "current_student_id", "") or "").strip()
        if student_id and not self.marks.empty:
            student_marks = self.marks.copy()
            if {"Student_ID", "Type", "Assessment_ID"}.issubset(student_marks.columns):
                student_marks["Student_ID"] = student_marks["Student_ID"].astype(str).str.strip()
                student_marks["Type"] = student_marks["Type"].astype(str).str.strip().str.casefold()
                student_marks["Assessment_ID"] = student_marks["Assessment_ID"].astype(str).str.strip()
                linked_test_ids = set(
                    student_marks.loc[
                        (student_marks["Student_ID"] == student_id)
                        & (student_marks["Type"] == "test"),
                        "Assessment_ID"
                    ]
                )
                if "Test_ID" in tests_df.columns:
                    tests_df = tests_df[
                        tests_df["Test_ID"].astype(str).str.strip().isin(linked_test_ids)
                    ].copy()

        search_text = str(getattr(self, "test_search_var", tk.StringVar()).get()).strip().casefold()
        if search_text:
            searchable = [c for c in ("Test_ID", "Title", "Module") if c in tests_df.columns]
            if searchable:
                mask = tests_df[searchable].fillna("").astype(str).apply(
                    lambda column: column.str.casefold().str.contains(search_text, regex=False)
                ).any(axis=1)
                tests_df = tests_df[mask]

        student_id = str(getattr(self, "current_student_id", "") or "").strip()

        for _, row in tests_df.iterrows():

            remarks = ""
            if not self.marks.empty and "Assessment_ID" in self.marks.columns:
                results = self.marks.copy()

                if "Student_ID" in results.columns:
                    results["Student_ID"] = results["Student_ID"].astype(str).str.strip()
                    results = results[results["Student_ID"] == student_id]

                if "Type" in results.columns:
                    results = results[
                        results["Type"].astype(str).str.strip().str.lower() == "test"
                    ]

                results = results[
                    results["Assessment_ID"].astype(str).str.strip()
                    == str(row.get("Test_ID", "")).strip()
                ]

                if not results.empty:
                    value = results.iloc[-1].get("Remarks", "")
                    remarks = "" if pd.isna(value) else str(value).strip()

            self.tests_tree.insert(
                "",
                "end",
                values=(
                    row.get("Test_ID", ""),
                    row.get("Title", ""),
                    row.get("Module", ""),
                    row.get("Total_Marks", ""),
                    row.get("Test_Date", ""),
                    remarks
                )
            )


    def _get_selected_presentation_row(self):
        """Return the selected student's selected Presentation record."""
        if not getattr(self, "current_student_id", None):
            messagebox.showwarning(
                "Student Required",
                "Please load a student profile first."
            )
            return None

        selection = self.presentations_tree.selection()
        if not selection:
            messagebox.showwarning(
                "Presentation Required",
                "Please select a presentation row first."
            )
            return None

        values = self.presentations_tree.item(selection[0], "values")
        if not values:
            return None

        assessment_id = str(values[0]).strip()
        mask = (
            self.marks["Assessment_ID"].astype(str).str.strip().eq(assessment_id)
            & self.marks["Student_ID"].astype(str).str.strip().eq(
                str(self.current_student_id).strip()
            )
            & self.marks["Type"].astype(str).str.strip().str.lower().eq(
                "presentation"
            )
        )
        rows = self.marks.loc[mask]

        if rows.empty:
            messagebox.showerror(
                "Presentation Not Found",
                "The selected presentation could not be found."
            )
            return None

        return rows.iloc[0].copy()

    def _add_presentation_record(self):
        """Open the shared assessment dialog locked to Presentation type."""
        if not getattr(self, "current_student_id", None):
            messagebox.showwarning(
                "Student Required",
                "Please load a student profile first."
            )
            return

        self._open_assessment_dialog(
            mode="add",
            forced_type="Presentation"
        )

    def _edit_presentation_record(self):
        """Edit only the selected student's Presentation record."""
        row = self._get_selected_presentation_row()
        if row is None:
            return

        self._open_assessment_dialog(
            mode="edit",
            row_data=row,
            forced_type="Presentation"
        )

    def _delete_presentation_record(self):
        """Archive the selected presentation row before changing active marks."""
        row = self._get_selected_presentation_row()
        if row is None:
            return

        assessment_id = str(row.get("Assessment_ID", "")).strip()
        student_id = str(getattr(self, "current_student_id", "") or "").strip().upper()
        confirmed = messagebox.askyesno(
            "Move Presentation to Recycle Bin",
            f"Move presentation '{assessment_id}' for {student_id} to the Recycle Bin?",
            icon="warning",
            parent=self.root
        )
        if not confirmed:
            return

        mask = (
            self.marks["Assessment_ID"].astype(str).str.strip().eq(assessment_id)
            & self.marks["Student_ID"].astype(str).str.strip().str.upper().eq(student_id)
            & self.marks["Type"].astype(str).str.strip().str.lower().eq("presentation")
        )
        match_count = int(mask.sum())
        if match_count != 1:
            messagebox.showerror(
                "Presentation Match Error",
                f"Expected exactly one matching presentation row; found {match_count}. "
                "No record was deleted. Resolve duplicate records first.",
                parent=self.root
            )
            return

        original_marks = self.marks.copy(deep=True)
        source_row = self.marks.loc[mask].iloc[0]
        archive_entry = None

        try:
            archive_entry, backup_name = _archive_profile_record(
                "presentation",
                "08_Marks",
                source_row,
                student_id=student_id,
                student_name=str(source_row.get("Name", "") or student_id),
            )
            self.marks = self.marks.loc[~mask].copy()
            self._save_marks_sheet_atomically()

        except Exception as error:
            try:
                _discard_profile_archive(archive_entry)
            except Exception:
                pass
            self.marks = original_marks
            messagebox.showerror(
                "Marks Save Failed",
                "The active workbook was not replaced, so the presentation remains active. "
                "Temporary archive cleanup was attempted.\n\n"
                f"{error}",
                parent=self.root
            )
            return

        warning = _log_profile_recycle_action(
            "Presentation Moved to Recycle Bin",
            f"{student_id} - {assessment_id}"
        )
        messagebox.showinfo(
            "Presentation Archived",
            f"Presentation moved to the Recycle Bin. Safety backup: {backup_name}."
            + warning,
            parent=self.root
        )
        self._refresh_after_assessment_change()

    def _export_presentations_pdf(self):
        """Export the currently displayed presentation rows to PDF."""
        if not hasattr(self, "presentations_tree"):
            return

        rows = [
            self.presentations_tree.item(item, "values")
            for item in self.presentations_tree.get_children()
        ]
        if not rows:
            messagebox.showinfo(
                "No Presentations",
                "There are no visible presentation records to export."
            )
            return

        output_path = filedialog.asksaveasfilename(
            title="Export Presentations to PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="ClassIQ_AI_Presentations.pdf"
        )
        if not output_path:
            return

        try:
            from reportlab.lib.pagesizes import landscape, A4
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
            from reportlab.lib import colors

            headers = [
                "Assessment ID", "Topic", "Total Marks",
                "Obtained", "Percentage", "Grade", "Teacher Remarks"
            ]
            table_data = [headers] + [
                [str(value) for value in row]
                for row in rows
            ]

            document = SimpleDocTemplate(
                output_path,
                pagesize=landscape(A4),
                rightMargin=24,
                leftMargin=24,
                topMargin=28,
                bottomMargin=28
            )
            table = Table(table_data, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("PADDING", (0, 0), (-1, -1), 7),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]))
            document.build([table])

        except Exception as exc:
            messagebox.showerror(
                "PDF Export Error",
                f"Could not export the PDF.\n\n{exc}"
            )
            return

        messagebox.showinfo(
            "PDF Exported",
            f"Presentations PDF saved successfully:\n{output_path}"
        )

    def _build_presentations_section(self):

        card = self._card(self.content)

        card.pack(
            fill="x",
            pady=(14, 0)
        )

        tk.Label(
            card,
            text="PRESENTATIONS",
            bg="white",
            fg="#172554",
            font=("Segoe UI Semibold", 11)
        ).pack(
            anchor="w",
            padx=18,
            pady=(14, 8)
        )

        # Presentation actions are scoped to the selected student.
        actions = tk.Frame(card, bg="white")
        actions.pack(fill="x", padx=18, pady=(0, 12))

        tk.Button(
            actions, text="Add Presentation",
            command=self._add_presentation_record, bg="#15803d", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            actions, text="Edit Selected",
            command=self._edit_presentation_record, bg="#2563eb", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=6)

        tk.Button(
            actions, text="Delete Selected",
            command=self._delete_presentation_record, bg="#dc2626", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=6)

        tk.Button(
            actions, text="Export PDF",
            command=self._export_presentations_pdf, bg="#7c3aed", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=6)

        self.presentation_search_var = tk.StringVar()
        tk.Label(actions, text="Search:", bg="white", fg="#172554").pack(side="right", padx=(8, 4))
        presentation_search_entry = tk.Entry(actions, textvariable=self.presentation_search_var, width=24, bg="#FFFFFF", fg="#172033", insertbackground="#172033", selectbackground="#BFDBFE", selectforeground="#172033")
        presentation_search_entry.pack(side="right", padx=(0, 4))
        self.presentation_search_var.trace_add("write", lambda *_: self._populate_presentations())

        columns = (
            "Assessment ID",
            "Topic",
            "Total Marks",
            "Obtained",
            "Percentage",
            "Grade",
            "Teacher Remarks"
        )

        self.presentations_tree = ttk.Treeview(
            card,
            columns=columns,
            show="headings",
            height=12,
            style="Student360.Treeview"
        )

        widths = {
            "Assessment ID": 170,
            "Topic": 280,
            "Total Marks": 120,
            "Obtained": 120,
            "Percentage": 120,
            "Grade": 100,
            "Teacher Remarks": 260
        }

        for column in columns:
            self.presentations_tree.heading(
                column,
                text=column
            )
            self.presentations_tree.column(
                column,
                width=widths[column],
                minwidth=90,
                anchor="center" if column in (
                    "Total Marks",
                    "Obtained",
                    "Percentage",
                    "Grade"
                ) else "w",
                stretch=False
            )

        self.presentations_tree.tag_configure(
            "excellent",
            foreground="#15803d",
            font=("Segoe UI Semibold", 10)
        )

        self.presentations_tree.tag_configure(
            "normal_result",
            foreground="#111827"
        )


        self.presentations_tree.tag_configure(
            "average",
            foreground="#111827"
        )
        self.presentations_tree.tag_configure(
            "low",
            foreground="#111827"
        )

        v_scrollbar = ttk.Scrollbar(
            card,
            orient="vertical",
            command=self.presentations_tree.yview
        )
        h_scrollbar = ttk.Scrollbar(
            card,
            orient="horizontal",
            command=self.presentations_tree.xview
        )

        self.presentations_tree.configure(
            yscrollcommand=v_scrollbar.set,
            xscrollcommand=h_scrollbar.set
        )

        self.presentations_tree.pack(
            side="top",
            fill="both",
            expand=True,
            padx=18,
            pady=(0, 0)
        )

        v_scrollbar.pack(
            side="right",
            fill="y",
            pady=(0, 0)
        )
        h_scrollbar.pack(
            side="bottom",
            fill="x",
            padx=18,
            pady=(0, 18)
        )


    def _populate_presentations(self):

        if not hasattr(self, "presentations_tree"):
            return

        for item in self.presentations_tree.get_children():
            self.presentations_tree.delete(item)

        if self.marks.empty:
            return

        student_id = str(getattr(self, "current_student_id", "") or "").strip()

        df = self.marks.copy()

        if "Student_ID" in df.columns:
            df["Student_ID"] = df["Student_ID"].astype(str).str.strip()
            df = df[df["Student_ID"] == student_id]

        if "Type" in df.columns:
            df = df[
                df["Type"].astype(str).str.strip().str.lower()
                == "presentation"
            ]

        df = self._filter_by_selected_month(
            df,
            "Assessment_Date"
        )

        search_text = str(getattr(self, "presentation_search_var", tk.StringVar()).get()).strip().casefold()
        if search_text:
            searchable = [c for c in ("Assessment_ID", "Topic") if c in df.columns]
            if searchable:
                mask = df[searchable].fillna("").astype(str).apply(
                    lambda column: column.str.casefold().str.contains(search_text, regex=False)
                ).any(axis=1)
                df = df[mask]

        for _, row in df.iterrows():

            percentage = row.get("Percentage", "")
            grade = str(row.get("Grade", "")).strip()

            try:
                percentage_value = float(percentage)
            except (TypeError, ValueError):
                percentage_value = None

            if grade in ("A+", "A") or (
                percentage_value is not None
                and percentage_value >= 80
            ):
                tag = "excellent"
            elif grade in ("B", "C") or (
                percentage_value is not None
                and percentage_value >= 60
            ):
                tag = "average"
            else:
                tag = "low"

            topic = row.get("Topic", "")
            if pd.isna(topic):
                topic = "ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬ÃƒÂ¢Ã¢â‚¬Å¾Ã‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã‚Â¦ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Â ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã†â€™Ãƒâ€šÃ‚Â¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã¢â‚¬Â¦Ãƒâ€šÃ‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â¬ÃƒÆ’Ã†â€™Ãƒâ€ Ã¢â‚¬â„¢ÃƒÆ’Ã‚Â¢ÃƒÂ¢Ã¢â‚¬Å¡Ã‚Â¬Ãƒâ€¦Ã‚Â¡ÃƒÆ’Ã†â€™ÃƒÂ¢Ã¢â€šÂ¬Ã…Â¡ÃƒÆ’Ã¢â‚¬Å¡Ãƒâ€šÃ‚Â"

            self.presentations_tree.insert(
                "",
                "end",
                values=(
                    row.get("Assessment_ID", ""),
                    topic,
                    row.get("Total_Marks", ""),
                    row.get("Obtained_Marks", ""),
                    row.get("Percentage", ""),
                    row.get("Grade", ""),
                    row.get("Remarks", "")
                ),
                tags=(tag,)
            )



    def _save_module_papers_sheet(self, show_message=True):
        """Safely save Module Papers while preserving the other workbook sheets."""
        required = ["Module_ID", "Title", "Total_Marks", "Paper_Date"]

        if not all(column in self.module_papers.columns for column in required):
            messagebox.showerror(
                "Save Module Papers",
                "Module Papers columns do not match the expected schema.",
                parent=self.root
            )
            return False

        import os
        import tempfile
        from datetime import datetime
        import pandas as pd
        from openpyxl import load_workbook

        staged_path = None

        try:
            with tempfile.NamedTemporaryFile(
                prefix="classiq_module_papers_",
                suffix=".xlsx",
                dir=str(EXCEL_FILE.parent),
                delete=False
            ) as temp_file:
                staged_path = Path(temp_file.name)

            shutil.copy2(EXCEL_FILE, staged_path)

            with pd.ExcelWriter(
                staged_path,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="replace"
            ) as writer:
                self.module_papers.to_excel(
                    writer,
                    sheet_name="06_Module_Papers",
                    index=False
                )

            workbook = load_workbook(staged_path, read_only=True)
            expected_sheets = {
                "01_Students", "02_Attendance", "03_Assignments",
                "04_Assignment_Status", "05_Tests", "06_Module_Papers",
                "07_Exams", "08_Marks", "09_Leaves", "10_Monthly_Report",
                "11_Performance", "12_Dashboard", "13_Settings",
                "14_System_Log", "15_Academic_Calendar"
            }
            missing = expected_sheets - set(workbook.sheetnames)
            workbook.close()

            if missing:
                raise ValueError(
                    "Workbook is missing required sheets: "
                    + ", ".join(sorted(missing))
                )

            check = pd.read_excel(
                staged_path,
                sheet_name="06_Module_Papers"
            )
            if not all(column in check.columns for column in required):
                raise ValueError("Saved Module Papers columns failed verification.")

            backup_dir = EXCEL_FILE.parent / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / (
                "SMARTCLASS_AI_BACKUP_MODULE_PAPERS_"
                + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                + ".xlsx"
            )
            shutil.copy2(EXCEL_FILE, backup_path)

            os.replace(staged_path, EXCEL_FILE)
            staged_path = None

            if show_message:
                messagebox.showinfo(
                    "Save Module Papers",
                    "Module Papers saved successfully.\n"
                    f"Safety backup created:\n{backup_path}",
                    parent=self.root
                )
            return True

        except Exception as exc:
            messagebox.showerror(
                "Save Module Papers",
                "Could not save Module Papers. The existing workbook "
                "was not intentionally replaced.\n\n"
                f"Details: {exc}",
                parent=self.root
            )
            return False

        finally:
            if staged_path is not None:
                try:
                    staged_path.unlink(missing_ok=True)
                except OSError:
                    pass

    def _open_module_paper_dialog(self, mode="add", row_data=None):
        """Open the validated Add/Edit Module Paper form."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Add Module Paper" if mode == "add" else "Edit Module Paper")
        dialog.geometry("470x330")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.configure(bg="white")

        fields = [
            ("Module_ID", "Module ID"),
            ("Title", "Title"),
            ("Total_Marks", "Total Marks"),
            ("Paper_Date", "Paper Date (YYYY-MM-DD)")
        ]
        entries = {}

        for index, (column, label) in enumerate(fields):
            tk.Label(
                dialog,
                text=label,
                bg="white",
                font=("Segoe UI", 10)
            ).grid(row=index, column=0, sticky="w", padx=18, pady=10)

            entry = ttk.Entry(dialog, width=30)
            entry.grid(row=index, column=1, padx=18, pady=10)

            if row_data is not None:
                value = row_data.get(column, "")
                entry.insert(0, "" if pd.isna(value) else str(value))

            entries[column] = entry

        if mode == "edit":
            entries["Module_ID"].configure(state="readonly")

        def commit():
            values = {
                key: entry.get().strip()
                for key, entry in entries.items()
            }

            if not values["Module_ID"] or not values["Title"]:
                messagebox.showwarning(
                    "Validation",
                    "Module ID and Title are required.",
                    parent=dialog
                )
                return

            try:
                total = float(values["Total_Marks"])
                if not pd.notna(total) or total <= 0:
                    raise ValueError
            except (ValueError, TypeError):
                messagebox.showwarning(
                    "Validation",
                    "Total Marks must be a number greater than zero.",
                    parent=dialog
                )
                return

            try:
                paper_date = pd.to_datetime(
                    values["Paper_Date"],
                    format="%Y-%m-%d",
                    errors="raise"
                )
                values["Paper_Date"] = paper_date.strftime("%Y-%m-%d")
            except (ValueError, TypeError):
                messagebox.showwarning(
                    "Validation",
                    "Enter a valid Paper Date in YYYY-MM-DD format.",
                    parent=dialog
                )
                return

            selected_year = _get_student360_selected_year()
            if str(paper_date.year) != str(selected_year):
                messagebox.showwarning(
                    "Academic Year Mismatch",
                    f"Paper Date must belong to Academic Year {selected_year}.",
                    parent=dialog
                )
                return

            values["Academic_Year"] = str(selected_year)

            values["Total_Marks"] = total
            ids = self.module_papers["Module_ID"].astype(str).str.strip()
            duplicate = ids.eq(values["Module_ID"])

            if mode == "edit" and row_data is not None:
                duplicate &= self.module_papers.index != row_data["_index"]

            if duplicate.any():
                messagebox.showwarning(
                    "Duplicate Module ID",
                    "This Module ID already exists.",
                    parent=dialog
                )
                return

            if "Academic_Year" not in self.module_papers.columns:
                paper_years = pd.to_datetime(
                    self.module_papers["Paper_Date"], errors="coerce"
                ).dt.year
                self.module_papers["Academic_Year"] = paper_years.apply(
                    lambda year: str(int(year)) if pd.notna(year) else ""
                )

            previous = self.module_papers.copy(deep=True)

            if mode == "add":
                new_row = pd.DataFrame(
                    [values],
                    columns=self.module_papers.columns
                )
                self.module_papers = pd.concat(
                    [self.module_papers, new_row],
                    ignore_index=True
                )
            else:
                idx = row_data["_index"]
                if idx not in self.module_papers.index:
                    messagebox.showerror(
                        "Edit Module Paper",
                        "The selected record no longer exists.",
                        parent=dialog
                    )
                    return

                for column, value in values.items():
                    self.module_papers.at[idx, column] = value

            if not self._save_module_papers_sheet(show_message=False):
                self.module_papers = previous
                return

            self._populate_module_papers()
            dialog.destroy()
            messagebox.showinfo(
                "Success",
                "Module Paper saved successfully.",
                parent=self.root
            )

        tk.Button(
            dialog,
            text="Save Module Paper",
            command=commit,
            bg="#15803d",
            fg="white",
            relief="flat",
            padx=18,
            pady=8
        ).grid(row=len(fields), column=0, padx=18, pady=18)

        tk.Button(
            dialog,
            text="Cancel",
            command=dialog.destroy,
            padx=18,
            pady=8
        ).grid(row=len(fields), column=1, sticky="w", padx=18, pady=18)

    def _add_module_paper_record(self):
        self._open_module_paper_dialog("add")

    def _edit_module_paper_record(self):
        selected = self.module_papers_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Module Paper",
                "Please select a Module Paper to edit.",
                parent=self.root
            )
            return

        values = self.module_papers_tree.item(selected[0], "values")
        module_id = str(values[0]).strip()
        matches = self.module_papers.index[
            self.module_papers["Module_ID"].astype(str).str.strip().eq(module_id)
        ]

        if len(matches) != 1:
            messagebox.showerror(
                "Edit Module Paper",
                "Could not uniquely identify this Module Paper.",
                parent=self.root
            )
            return

        row_data = self.module_papers.loc[matches[0]].to_dict()
        row_data["_index"] = matches[0]
        self._open_module_paper_dialog("edit", row_data)

    def _delete_module_paper_record(self):
        selected = self.module_papers_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Module Paper",
                "Please select a Module Paper to delete.",
                parent=self.root
            )
            return

        module_id = str(self.module_papers_tree.item(selected[0], "values")[0]).strip()
        matches = self.module_papers.index[
            self.module_papers["Module_ID"].astype(str).str.strip().eq(module_id)
        ]
        if len(matches) != 1:
            messagebox.showerror(
                "Delete Module Paper",
                "Could not uniquely identify this Module Paper.",
                parent=self.root
            )
            return

        if not messagebox.askyesno(
            "Move Module Paper to Recycle Bin",
            f"Move Module Paper '{module_id}' to the Recycle Bin?",
            parent=self.root
        ):
            return

        previous = self.module_papers.copy(deep=True)
        row = self.module_papers.loc[matches[0]]
        title = str(row.get("Title", "") or module_id)
        archive_entry = None

        try:
            archive_entry, backup_name = _archive_profile_record(
                "module_paper", "06_Module_Papers", row,
                student_id="", student_name=title
            )
            self.module_papers = self.module_papers.drop(
                index=matches[0]
            ).reset_index(drop=True)

            if not self._save_module_papers_sheet(show_message=False):
                self.module_papers = previous
                _discard_profile_archive(archive_entry)
                self._populate_module_papers()
                return

        except Exception as error:
            self.module_papers = previous
            messagebox.showerror(
                "Recycle Bin Error",
                f"Could not safely archive the Module Paper.\n\n{error}",
                parent=self.root
            )
            return

        warning = _log_profile_recycle_action(
            "Module Paper Moved to Recycle Bin", f"{module_id} - {title}"
        )
        self._populate_module_papers()
        messagebox.showinfo(
            "Module Paper Archived",
            f"Module Paper moved to the Recycle Bin. Safety backup: {backup_name}."
            + warning,
            parent=self.root
        )

    def _export_module_papers_pdf(self):
        """Export the currently visible Module Papers table to PDF."""
        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export Module Papers to PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="ClassIQ_AI_Module_Papers.pdf"
        )
        if not output_path:
            return

        rows = [["Module ID", "Title", "Total Marks", "Paper Date"]]

        for item in self.module_papers_tree.get_children():
            rows.append([
                "-" if value is None or str(value).strip() == ""
                or str(value).lower() == "nan" else str(value)
                for value in self.module_papers_tree.item(item, "values")
            ])

        if len(rows) == 1:
            rows.append(["-", "No module paper records", "-", "-"])

        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

            document = SimpleDocTemplate(
                output_path,
                pagesize=landscape(A4)
            )
            table = Table(rows, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white, colors.HexColor("#F1F5F9")
                ]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("PADDING", (0, 0), (-1, -1), 7)
            ]))
            document.build([table])

            messagebox.showinfo(
                "PDF Export",
                f"Module Papers PDF saved:\n{output_path}",
                parent=self.root
            )
        except Exception as exc:
            messagebox.showerror(
                "PDF Export",
                f"Could not create Module Papers PDF:\n{exc}",
                parent=self.root
            )

    def _save_exams_sheet(self, show_message=True):
        """Safely save Exams while preserving the other workbook sheets."""
        required = [
            "Exam_ID",
            "Title",
            "Total_Marks",
            "Exam_Date",
            "Expected_Subjects"
        ]

        if not all(column in self.exams.columns for column in required):
            messagebox.showerror(
                "Save Exams",
                "Exams columns do not match the expected schema.",
                parent=self.root
            )
            return False

        import os
        import tempfile
        from datetime import datetime
        import pandas as pd
        from openpyxl import load_workbook

        staged_path = None

        try:
            with tempfile.NamedTemporaryFile(
                prefix="classiq_exams_",
                suffix=".xlsx",
                dir=str(EXCEL_FILE.parent),
                delete=False
            ) as temp_file:
                staged_path = Path(temp_file.name)

            shutil.copy2(EXCEL_FILE, staged_path)

            with pd.ExcelWriter(
                staged_path,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="replace"
            ) as writer:
                self.exams.to_excel(
                    writer,
                    sheet_name="07_Exams",
                    index=False
                )

            workbook = load_workbook(staged_path, read_only=True)
            expected_sheets = {
                "01_Students", "02_Attendance", "03_Assignments",
                "04_Assignment_Status", "05_Tests", "06_Module_Papers",
                "07_Exams", "08_Marks", "09_Leaves", "10_Monthly_Report",
                "11_Performance", "12_Dashboard", "13_Settings",
                "14_System_Log", "15_Academic_Calendar"
            }
            missing = expected_sheets - set(workbook.sheetnames)
            workbook.close()

            if missing:
                raise ValueError(
                    "Workbook is missing required sheets: "
                    + ", ".join(sorted(missing))
                )

            check = pd.read_excel(
                staged_path,
                sheet_name="07_Exams"
            )
            if not all(column in check.columns for column in required):
                raise ValueError("Saved Exams columns failed verification.")

            backup_dir = EXCEL_FILE.parent / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / (
                "SMARTCLASS_AI_BACKUP_EXAMS_"
                + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                + ".xlsx"
            )
            shutil.copy2(EXCEL_FILE, backup_path)

            os.replace(staged_path, EXCEL_FILE)
            staged_path = None

            if show_message:
                messagebox.showinfo(
                    "Save Exams",
                    "Exams saved successfully.\n"
                    f"Safety backup created:\n{backup_path}",
                    parent=self.root
                )
            return True

        except Exception as exc:
            messagebox.showerror(
                "Save Exams",
                "Could not save Exams. The existing workbook "
                "was not intentionally replaced.\n\n"
                f"Details: {exc}",
                parent=self.root
            )
            return False

        finally:
            if staged_path is not None:
                try:
                    staged_path.unlink(missing_ok=True)
                except OSError:
                    pass

    def _open_exam_dialog(self, mode="add", row_data=None):
        """Open the validated Add/Edit Exam form."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Add Exam" if mode == "add" else "Edit Exam")
        dialog.geometry("470x390")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.configure(bg="white")

        fields = [
            ("Exam_ID", "Exam ID"),
            ("Title", "Title"),
            ("Total_Marks", "Total Marks"),
            ("Exam_Date", "Exam Date (YYYY-MM-DD)"),
            ("Expected_Subjects", "Expected Subjects (5 or 7)")
        
        ]
        entries = {}

        for index, (column, label) in enumerate(fields):
            tk.Label(
                dialog,
                text=label,
                bg="white",
                font=("Segoe UI", 10)
            ).grid(row=index, column=0, sticky="w", padx=18, pady=10)

            if column == "Expected_Subjects":
                entry = ttk.Combobox(
                    dialog,
                    width=27,
                    values=("5", "7"),
                    state="readonly"
                )
            else:
                entry = ttk.Entry(dialog, width=30)

            entry.grid(row=index, column=1, padx=18, pady=10)

            if row_data is not None:
                value = row_data.get(column, "")
                if not pd.isna(value):
                    entry.insert(0, str(value))

            entries[column] = entry
        if mode == "edit":
            entries["Exam_ID"].configure(state="readonly")

        def commit():
            values = {
                key: entry.get().strip()
                for key, entry in entries.items()
            }

            if not values["Exam_ID"] or not values["Title"]:
                messagebox.showwarning(
                    "Validation",
                    "Exam ID and Title are required.",
                    parent=dialog
                )
                return

            try:
                total = float(values["Total_Marks"])
                if not pd.notna(total) or total <= 0:
                    raise ValueError
            except (ValueError, TypeError):
                messagebox.showwarning(
                    "Validation",
                    "Total Marks must be a number greater than zero.",
                    parent=dialog
                )
                return

            try:
                paper_date = pd.to_datetime(
                    values["Exam_Date"],
                    format="%Y-%m-%d",
                    errors="raise"
                )
                values["Exam_Date"] = paper_date.strftime("%Y-%m-%d")
            except (ValueError, TypeError):
                messagebox.showwarning(
                    "Validation",
                    "Enter a valid Exam Date in YYYY-MM-DD format.",
                    parent=dialog
                )
                return

            selected_year = _get_student360_selected_year()
            if str(paper_date.year) != str(selected_year):
                messagebox.showwarning(
                    "Academic Year Mismatch",
                    f"Exam Date must belong to Academic Year {selected_year}.",
                    parent=dialog
                )
                return

            values["Academic_Year"] = str(selected_year)

            values["Total_Marks"] = total

            if values["Expected_Subjects"] not in ("5", "7"):
                messagebox.showwarning(
                    "Validation",
                    "Please select Expected Subjects: 5 or 7.",
                    parent=dialog
                )
                return

            values["Expected_Subjects"] = int(
                values["Expected_Subjects"]
            )

            ids = self.exams["Exam_ID"].astype(str).str.strip()
            duplicate = ids.eq(values["Exam_ID"])
            if mode == "edit" and row_data is not None:
                duplicate &= self.exams.index != row_data["_index"]

            if duplicate.any():
                messagebox.showwarning(
                    "Duplicate Exam ID",
                    "This Exam ID already exists.",
                    parent=dialog
                )
                return

            if "Academic_Year" not in self.exams.columns:
                exam_years = pd.to_datetime(
                    self.exams["Exam_Date"], errors="coerce"
                ).dt.year
                self.exams["Academic_Year"] = exam_years.apply(
                    lambda year: str(int(year)) if pd.notna(year) else ""
                )

            previous = self.exams.copy(deep=True)

            if mode == "add":
                new_row = pd.DataFrame(
                    [values],
                    columns=self.exams.columns
                )
                self.exams = pd.concat(
                    [self.exams, new_row],
                    ignore_index=True
                )
            else:
                idx = row_data["_index"]
                if idx not in self.exams.index:
                    messagebox.showerror(
                        "Edit Exam",
                        "The selected record no longer exists.",
                        parent=dialog
                    )
                    return

                for column, value in values.items():
                    self.exams.at[idx, column] = value

            if not self._save_exams_sheet(show_message=False):
                self.exams = previous
                return

            self._populate_exams()
            dialog.destroy()
            messagebox.showinfo(
                "Success",
                "Exam saved successfully.",
                parent=self.root
            )

        tk.Button(
            dialog,
            text="Save Exam",
            command=commit,
            bg="#15803d",
            fg="white",
            relief="flat",
            padx=18,
            pady=8
        ).grid(row=len(fields), column=0, padx=18, pady=18)

        tk.Button(
            dialog,
            text="Cancel",
            command=dialog.destroy,
            padx=18,
            pady=8
        ).grid(row=len(fields), column=1, sticky="w", padx=18, pady=18)

    def _scan_exam_paper(self):
        """Scan exam papers, verify student identity and save exam results."""
        import cv2
        import pytesseract
        import re
        import uuid
        from pathlib import Path
        from PIL import Image, ImageTk
        from io import BytesIO

        import numpy as np

        if not hasattr(self, "_trocr_state"):
            self._trocr_state = {"processor": None, "model": None}
        trocr_state = self._trocr_state

        def recognize_handwriting(image):
            """Recognize printed and handwritten text using Tesseract and cached TrOCR."""
            import torch
            import time
            ocr_start = time.perf_counter()
            from transformers import TrOCRProcessor, VisionEncoderDecoderModel

            if trocr_state["processor"] is None:
                model_id = "microsoft/trocr-small-handwritten"
                trocr_state["processor"] = TrOCRProcessor.from_pretrained(
                    model_id, local_files_only=True
                )
                trocr_state["model"] = VisionEncoderDecoderModel.from_pretrained(
                    model_id, local_files_only=True
                )
                trocr_state["model"].eval()

            rgb = image.convert("RGB")
            gray = cv2.cvtColor(np.array(rgb), cv2.COLOR_RGB2GRAY)
            # Avoid expensive full-page denoising; preserve original text detail.

            binary = cv2.adaptiveThreshold(
                gray, 255,
                cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                cv2.THRESH_BINARY_INV, 31, 15
            )

            horizontal_kernel = cv2.getStructuringElement(
                cv2.MORPH_RECT, (max(25, gray.shape[1] // 18), 1)
            )
            horizontal_lines = cv2.morphologyEx(
                binary, cv2.MORPH_OPEN, horizontal_kernel
            )
            binary = cv2.subtract(binary, horizontal_lines)

            binary = cv2.morphologyEx(
                binary,
                cv2.MORPH_CLOSE,
                cv2.getStructuringElement(cv2.MORPH_RECT, (2, 3))
            )

            # Smooth small vertical gaps without joining distant text rows.
            row_counts = np.count_nonzero(binary, axis=1)
            row_counts = cv2.blur(
                row_counts.astype(np.float32).reshape(-1, 1),
                (1, 5)
            ).ravel()

            threshold = max(3, int(binary.shape[1] * 0.0015))
            active = row_counts >= threshold

            raw_bands = []
            start_row = None

            for index, is_active in enumerate(active):
                if is_active and start_row is None:
                    start_row = index
                elif not is_active and start_row is not None:
                    raw_bands.append((start_row, index))
                    start_row = None

            if start_row is not None:
                raw_bands.append((start_row, len(active)))

            if raw_bands:
                heights = [bottom - top for top, bottom in raw_bands]
                typical_height = float(np.median(heights))
                merge_gap = max(6, int(typical_height * 0.35))

                bands = []
                for top, bottom in raw_bands:
                    if bands and top - bands[-1][1] <= merge_gap:
                        bands[-1] = (bands[-1][0], bottom)
                    else:
                        bands.append((top, bottom))
            else:
                bands = []

            line_images = []

            for top, bottom in bands:
                top = max(0, top - 10)
                bottom = min(gray.shape[0], bottom + 10)

                region = binary[top:bottom, :]
                columns = np.where(np.count_nonzero(region, axis=0) > 0)[0]

                if len(columns) == 0:
                    continue

                left = max(0, int(columns[0]) - 12)
                right = min(rgb.width, int(columns[-1]) + 13)

                if right - left < 15 or bottom - top < 8:
                    continue

                line_image = rgb.crop((left, top, right, bottom))

                # TrOCR processor performs its own resizing.
                line_images.append(line_image)

            print(f"[OCR DEBUG] Image segmentation: {len(line_images)} crops | {time.perf_counter() - ocr_start:.2f}s")
            trocr_start = time.perf_counter()

            recognized_lines = []

            # Small batches help control CPU memory usage.
            for batch_start in range(0, len(line_images), 4):
                batch = line_images[batch_start:batch_start + 4]

                pixels = trocr_state["processor"](
                    images=batch,
                    return_tensors="pt"
                ).pixel_values

                with torch.inference_mode():
                    generated = trocr_state["model"].generate(
                        pixels,
                        max_new_tokens=96
                    )

                decoded = trocr_state["processor"].batch_decode(
                    generated,
                    skip_special_tokens=True
                )

                recognized_lines.extend(
                    text.strip() for text in decoded if text.strip()
                )

            handwritten_text = "\n".join(recognized_lines)

            print(f"[OCR DEBUG] TrOCR: {time.perf_counter() - trocr_start:.2f}s")
            tesseract_start = time.perf_counter()

            # Create enhanced image variants for better text recognition.
            printed_candidates = []

            gray_ocr = cv2.cvtColor(
                np.array(rgb), cv2.COLOR_RGB2GRAY
            )

            enlarged = cv2.resize(
                gray_ocr,
                None,
                fx=2,
                fy=2,
                interpolation=cv2.INTER_CUBIC
            )

            clahe = cv2.createCLAHE(
                clipLimit=2.0,
                tileGridSize=(8, 8)
            )
            enhanced = clahe.apply(enlarged)

            adaptive = cv2.adaptiveThreshold(
                enhanced,
                255,
                cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                cv2.THRESH_BINARY,
                31,
                11
            )

            ocr_images = [
                ("original", rgb),
                ("enhanced", enhanced),
                ("adaptive", adaptive),
            ]

            for image_name, ocr_image in ocr_images:
                for page_mode in (6, 11, 12):
                    try:
                        candidate = pytesseract.image_to_string(
                            ocr_image,
                            config=(
                                f"--oem 3 --psm {page_mode} "
                                "-c preserve_interword_spaces=1"
                            )
                        ).strip()

                        if candidate:
                            printed_candidates.append(candidate)

                        print(
                            f"[OCR DEBUG] {image_name} PSM {page_mode}: "
                            f"{len(candidate)} characters"
                        )

                    except Exception as error:
                        print(
                            f"[OCR DEBUG] Tesseract {image_name} "
                            f"PSM {page_mode} failed: {error}"
                        )

            # Keep unique lines while preserving detection order.
            printed_lines = []
            seen_lines = set()

            for candidate in printed_candidates:
                for line in candidate.splitlines():
                    cleaned = " ".join(line.split())
                    normalized = cleaned.casefold()

                    if cleaned and normalized not in seen_lines:
                        seen_lines.add(normalized)
                        printed_lines.append(cleaned)

            printed_text = "\n".join(printed_lines)

            print(
                f"[OCR DEBUG] Tesseract: {time.perf_counter() - tesseract_start:.2f}s | "
                f"Total: {time.perf_counter() - ocr_start:.2f}s"
            )

            return "\n".join(
                item for item in [printed_text, handwritten_text] if item
            )

        try:
            tesseract_path = Path(
                r"C:\Program Files\Tesseract-OCR\tesseract.exe"
            )

            if not tesseract_path.exists():
                messagebox.showerror(
                    "OCR Error",
                    "Tesseract OCR installation was not found."
                )
                return

            pytesseract.pytesseract.tesseract_cmd = str(tesseract_path)

            fields = [
                ("Student Name", "name"),
                ("Father Name", "father_name"),
                ("Roll Number / Student ID", "student_id"),
                ("Class / Section", "class_section"),
                ("Subject", "subject"),
                ("Exam Name", "exam_name"),
                ("Exam Date", "exam_date"),
                ("Total Marks", "total"),
                ("Obtained Marks", "obtained"),
                ("Grade", "grade"),
                ("Heading", "heading"),
                ("Other Text", "other_text"),
            ]

            form = {"window": None, "entries": {}, "student_combo": None,
                    "exam_combo": None, "text": ""}

            def parse_ocr(text):
                lines = [
                    " ".join(line.split()).strip()
                    for line in text.splitlines()
                    if line.strip()
                ]

                result = {
                    "name": "",
                    "father_name": "",
                    "student_id": "",
                    "class_section": "",
                    "subject": "",
                    "exam_name": "",
                    "exam_date": "",
                    "total": "",
                    "obtained": "",
                    "grade": "",
                    "heading": "",
                    "other_text": "",
                }

                label_patterns = {
                    "name": r"(?:student\s*name|candidate\s*name|full\s*name|name)",
                    "father_name": r"(?:father(?:s)?\s*name|guardian\s*name|parent\s*name)",
                    "student_id": r"(?:roll\s*(?:no|number|#)?|registration\s*(?:no|number)?|student\s*id|admission\s*(?:no|number)|enrolment\s*(?:no|number))",
                    "class_section": r"(?:class(?:\s*/\s*section)?|section|batch|group)",
                    "subject": r"(?:subject|paper)",
                    "exam_date": r"(?:exam\s*date|test\s*date|paper\s*date|date)",
                    "exam_name": r"(?:exam(?:ination)?\s*(?:name|title|type)|test\s*(?:name|title)|assessment)",
                    "total": r"(?:total\s*marks?|maximum\s*marks?|max\s*marks?|full\s*marks?|marks\s*total)",
                    "obtained": r"(?:obtained\s*marks?|marks\s*obtained|marks\s*scored|secured\s*marks?|score|obtained)",
                    "grade": r"(?:grade|result|percentage)",
                    "remarks": r"(?:remarks?|comments?|teacher\s*comments?)",
                }

                consumed = set()
                candidates = {}

                for index, line in enumerate(lines):
                    for key, label in label_patterns.items():
                        match = re.match(
                            rf"^\s*{label}\s*(?:[:=\-]\s*|\s{{1,}})(.*)$",
                            line,
                            flags=re.IGNORECASE,
                        )
                        if not match:
                            continue

                        value = match.group(1).strip(" :-=|")
                        consumed.add(index)

                        # Handle labels whose value is printed on the next line.
                        if not value and index + 1 < len(lines):
                            next_line = lines[index + 1]
                            if not re.match(
                                r"^(?:student|candidate|father|guardian|roll|"
                                r"registration|class|section|subject|exam|test|"
                                r"date|total|maximum|obtained|marks|grade|"
                                r"remarks)\b",
                                next_line,
                                re.IGNORECASE,
                            ):
                                value = next_line
                                consumed.add(index + 1)

                        if value:
                            candidates.setdefault(key, []).append(value)
                        break

                # Accept only unambiguous values; conflicting detections stay
                # in Other Text for teacher verification.
                for key, values in candidates.items():
                    unique = list(dict.fromkeys(values))
                    if key == "class_section":
                        result[key] = " / ".join(unique)
                    elif key == "remarks":
                        result["other_text"] += (
                            "Remarks: " + " | ".join(unique) + "\n"
                        )
                    elif len(unique) == 1:
                        result[key] = unique[0]
                    else:
                        result["other_text"] += (
                            f"[VERIFY {key}: {' | '.join(unique)}]\n"
                        )

                # Extract a marks fraction only when it is clearly labelled.
                for index, line in enumerate(lines):
                    fraction = re.search(
                        r"(?:marks?\s*(?:obtained|scored)?|score)\s*[:=\-]?\s*(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)",
                        line,
                        re.IGNORECASE,
                    )
                    if fraction:
                        if not result["obtained"]:
                            result["obtained"] = fraction.group(1)
                        if not result["total"]:
                            result["total"] = fraction.group(2)
                        consumed.add(index)

                result["heading"] = next(
                    (
                        line for line in lines
                        if re.search(
                            r"result\s*sheet|mark\s*sheet|exam\s*result|"
                            r"examination\s*paper|question\s*paper",
                            line,
                            re.IGNORECASE,
                        )
                    ),
                    "",
                )

                for index, line in enumerate(lines):
                    if line == result["heading"]:
                        consumed.add(index)

                remaining = [
                    line for index, line in enumerate(lines)
                    if index not in consumed
                ]

                if remaining:
                    result["other_text"] = (
                        result["other_text"]
                        + "\n".join(remaining)
                    ).strip()

                return result

            def open_source_dialog(callback):
                chooser = tk.Toplevel(self.root)
                chooser.title("ClassIQ AI - Scan Exam Paper")
                chooser.geometry("430x270")
                chooser.configure(bg="#172554")
                chooser.transient(self.root)

                tk.Label(
                    chooser,
                    text="SCAN EXAM PAPER",
                    bg="#172554",
                    fg="white",
                    font=("Segoe UI", 16, "bold")
                ).pack(pady=22)

                def run_ocr_in_background(process_function, error_title):
                    result = {"done": False, "value": None, "error": None}

                    loading = tk.Toplevel(self.root)
                    loading.title("ClassIQ AI - Processing")
                    loading.geometry("390x150")
                    loading.configure(bg="#172554")
                    loading.transient(self.root)
                    loading.resizable(False, False)

                    tk.Label(
                        loading,
                        text="PROCESSING EXAM PAPER",
                        bg="#172554",
                        fg="white",
                        font=("Segoe UI", 13, "bold")
                    ).pack(pady=(25, 10))

                    tk.Label(
                        loading,
                        text="Please wait... OCR is reading the paper.",
                        bg="#172554",
                        fg="#bfdbfe",
                        font=("Segoe UI", 10)
                    ).pack(pady=5)

                    loading.protocol("WM_DELETE_WINDOW", lambda: None)

                    def worker():
                        try:
                            result["value"] = process_function()
                        except Exception as error:
                            result["error"] = error
                        finally:
                            result["done"] = True

                    def check_result():
                        if not loading.winfo_exists():
                            return

                        if not result["done"]:
                            loading.after(100, check_result)
                            return

                        loading.destroy()

                        if result["error"] is not None:
                            messagebox.showerror(
                                error_title,
                                f"Paper read nahi ho saka:\\n{result['error']}",
                                parent=self.root
                            )
                        else:
                            callback(result["value"])

                    import threading
                    threading.Thread(target=worker, daemon=True).start()
                    loading.after(100, check_result)

                def upload_paper():
                    file_path = filedialog.askopenfilename(
                        title="Select Exam Paper",
                        filetypes=[
                            ("Supported Files",
                             "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.pdf"),
                            ("Image Files",
                             "*.png *.jpg *.jpeg *.bmp *.tif *.tiff"),
                            ("PDF Files", "*.pdf")
                        ]
                    )

                    if not file_path:
                        return

                    chooser.destroy()

                    def read_uploaded_paper():
                        extracted_text = ""

                        if Path(file_path).suffix.lower() == ".pdf":
                            import pymupdf

                            document = pymupdf.open(file_path)
                            try:
                                for page in document:
                                    pix = page.get_pixmap(
                                        matrix=pymupdf.Matrix(2, 2)
                                    )
                                    image = Image.open(
                                        BytesIO(pix.tobytes("png"))
                                    ).convert("RGB")
                                    extracted_text += "\n" + recognize_handwriting(image)
                            finally:
                                document.close()
                        else:
                            with Image.open(file_path) as image:
                                extracted_text = recognize_handwriting(
                                    image.convert("RGB")
                                )

                        return extracted_text

                    run_ocr_in_background(
                        read_uploaded_paper,
                        "Upload Error"
                    )

                def open_camera():
                    camera = cv2.VideoCapture(0, cv2.CAP_DSHOW)

                    if not camera.isOpened():
                        camera.release()
                        messagebox.showerror(
                            "Camera Error",
                            "Camera open nahi ho saka."
                        )
                        return

                    camera.set(cv2.CAP_PROP_BUFFERSIZE, 1)

                    camera_window = tk.Toplevel(self.root)
                    camera_window.title("ClassIQ AI - Camera Scanner")
                    camera_window.geometry("950x700")
                    camera_window.configure(bg="#172554")

                    tk.Label(
                        camera_window,
                        text="PLACE EXAM PAPER IN FRONT OF CAMERA",
                        bg="#172554",
                        fg="white",
                        font=("Segoe UI", 14, "bold")
                    ).pack(pady=12)

                    camera_label = tk.Label(
                        camera_window,
                        bg="#0f172a"
                    )
                    camera_label.pack(
                        fill="both",
                        expand=True,
                        padx=15,
                        pady=10
                    )

                    state = {"active": True, "frame": None}

                    def close_camera():
                        if state["active"]:
                            state["active"] = False
                            camera.release()

                        if camera_window.winfo_exists():
                            camera_window.destroy()

                    def update_camera():
                        if not state["active"] or not camera_window.winfo_exists():
                            return

                        success, frame = camera.read()

                        if success:
                            state["frame"] = frame.copy()
                            rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                            image = Image.fromarray(rgb)
                            image.thumbnail((900, 520))

                            photo = ImageTk.PhotoImage(image)
                            camera_label.configure(image=photo)
                            camera_label.image = photo

                        if state["active"] and camera_window.winfo_exists():
                            camera_window.after(40, update_camera)

                    def capture_paper():
                        frame = state["frame"]

                        if frame is None:
                            messagebox.showwarning(
                                "Capture Notice",
                                "Camera frame abhi ready nahi. Dobara try karein."
                            )
                            return

                        captured_image = Image.fromarray(
                            cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                        )

                        close_camera()
                        chooser.destroy()

                        run_ocr_in_background(
                            lambda: recognize_handwriting(captured_image),
                            "OCR Error"
                        )

                    controls = tk.Frame(camera_window, bg="#172554")
                    controls.pack(pady=12)

                    tk.Button(
                        controls,
                        text="CAPTURE PAPER",
                        command=capture_paper,
                        bg="#15803d",
                        fg="white",
                        relief="flat",
                        cursor="hand2",
                        padx=25,
                        pady=12,
                        font=("Segoe UI", 11, "bold")
                    ).pack(side="left", padx=10)

                    tk.Button(
                        controls,
                        text="CLOSE CAMERA",
                        command=close_camera,
                        bg="#475569",
                        fg="white",
                        relief="flat",
                        cursor="hand2",
                        padx=25,
                        pady=12,
                        font=("Segoe UI", 11, "bold")
                    ).pack(side="left", padx=10)

                    camera_window.protocol(
                        "WM_DELETE_WINDOW",
                        close_camera
                    )

                    update_camera()

                tk.Button(
                    chooser,
                    text="CAPTURE FROM CAMERA",
                    command=open_camera,
                    bg="#2563eb",
                    fg="white",
                    relief="flat",
                    width=28,
                    pady=10
                ).pack(pady=7)

                tk.Button(
                    chooser,
                    text="UPLOAD PAPER FROM DESKTOP",
                    command=upload_paper,
                    bg="#15803d",
                    fg="white",
                    relief="flat",
                    width=28,
                    pady=10
                ).pack(pady=7)

                tk.Button(
                    chooser,
                    text="CANCEL",
                    command=chooser.destroy,
                    bg="#475569",
                    fg="white",
                    relief="flat",
                    width=28,
                    pady=8
                ).pack(pady=7)

            def build_form(extracted_text):
                form["text"] = extracted_text
                recognized = parse_ocr(extracted_text)

                if form["window"] is None or not form["window"].winfo_exists():
                    window = tk.Toplevel(self.root)
                    form["window"] = window
                    window.title("ClassIQ AI - Verify Exam Result")
                    window.geometry("760x720")
                    window.configure(bg="#f4f6f8")

                    tk.Label(
                        window,
                        text="SCANNED EXAM RESULT",
                        bg="#f4f6f8",
                        fg="#172554",
                        font=("Segoe UI", 16, "bold")
                    ).pack(anchor="w", padx=20, pady=15)

                    tk.Label(
                        window,
                        text="OCR values verify karein. Missing information manually enter karein.",
                        bg="#f4f6f8",
                        fg="#475569",
                        wraplength=700
                    ).pack(anchor="w", padx=20, pady=5)

                    body_container = tk.Frame(window, bg="#f4f6f8")
                    body_container.pack(
                        fill="both", expand=True, padx=20, pady=10
                    )

                    body_canvas = tk.Canvas(
                        body_container,
                        bg="#f4f6f8",
                        highlightthickness=0
                    )
                    body_scrollbar = ttk.Scrollbar(
                        body_container,
                        orient="vertical",
                        command=body_canvas.yview
                    )
                    body_canvas.configure(
                        yscrollcommand=body_scrollbar.set
                    )

                    body_scrollbar.pack(side="right", fill="y")
                    body_canvas.pack(side="left", fill="both", expand=True)

                    body = tk.Frame(body_canvas, bg="#f4f6f8")
                    body_window = body_canvas.create_window(
                        (0, 0), window=body, anchor="nw"
                    )

                    body.bind(
                        "<Configure>",
                        lambda event: body_canvas.configure(
                            scrollregion=body_canvas.bbox("all")
                        )
                    )
                    body_canvas.bind(
                        "<Configure>",
                        lambda event: body_canvas.itemconfigure(
                            body_window, width=event.width
                        )
                    )
                    body_canvas.bind(
                        "<MouseWheel>",
                        lambda event: body_canvas.yview_scroll(
                            int(-event.delta / 120), "units"
                        )
                    )
                    body.bind(
                        "<MouseWheel>",
                        lambda event: body_canvas.yview_scroll(
                            int(-event.delta / 120), "units"
                        )
                    )

                    for row, (label, key) in enumerate(fields):
                        tk.Label(
                            body,
                            text=label,
                            bg="#f4f6f8",
                            fg="#172554",
                            font=("Segoe UI", 10, "bold")
                        ).grid(
                            row=row,
                            column=0,
                            sticky="w",
                            padx=8,
                            pady=9
                        )

                        entry = tk.Entry(
                            body,
                            font=("Segoe UI", 10),
                            width=42
                        )
                        entry.grid(
                            row=row,
                            column=1,
                            sticky="ew",
                            padx=8,
                            pady=9
                        )
                        form["entries"][key] = entry

                    tk.Label(
                        body,
                        text="Existing Student",
                        bg="#f4f6f8",
                        fg="#172554",
                        font=("Segoe UI", 10, "bold")
                    ).grid(row=len(fields), column=0, sticky="w", padx=8, pady=9)

                    student_values = [
                        f"{str(row['Student_ID']).strip()} - {str(row['Name']).strip()}"
                        for _, row in self.students.iterrows()
                    ]

                    student_combo = ttk.Combobox(
                        body,
                        values=student_values,
                        state="readonly",
                        width=40
                    )
                    student_combo.grid(
                        row=len(fields),
                        column=1,
                        sticky="ew",
                        padx=8,
                        pady=9
                    )
                    form["student_combo"] = student_combo

                    tk.Label(
                        body,
                        text="Existing Exam",
                        bg="#f4f6f8",
                        fg="#172554",
                        font=("Segoe UI", 10, "bold")
                    ).grid(row=len(fields) + 1, column=0, sticky="w", padx=8, pady=9)

                    exam_values = [
                        f"{str(row['Exam_ID']).strip()} - {str(row['Title']).strip()}"
                        for _, row in self.exams.iterrows()
                    ]

                    exam_combo = ttk.Combobox(
                        body,
                        values=exam_values,
                        state="readonly",
                        width=40
                    )
                    exam_combo.grid(
                        row=len(fields) + 1,
                        column=1,
                        sticky="ew",
                        padx=8,
                        pady=9
                    )
                    form["exam_combo"] = exam_combo

                    def student_selected(event=None):
                        selected = student_combo.get().split(" - ", 1)

                        if len(selected) != 2:
                            return

                        student_id = selected[0].strip()

                        matched = self.students[
                            self.students["Student_ID"].astype(str).str.strip()
                            == student_id
                        ]

                        if not matched.empty:
                            student = matched.iloc[0]
                            form["entries"]["student_id"].delete(0, tk.END)
                            form["entries"]["student_id"].insert(
                                0, str(student["Student_ID"])
                            )

                            form["entries"]["name"].delete(0, tk.END)
                            form["entries"]["name"].insert(
                                0, str(student["Name"])
                            )

                    student_combo.bind(
                        "<<ComboboxSelected>>",
                        student_selected
                    )

                    tk.Label(
                        body,
                        text="Remarks (Optional)",
                        bg="#f4f6f8",
                        fg="#172554",
                        font=("Segoe UI", 10, "bold")
                    ).grid(row=len(fields) + 2, column=0, sticky="w", padx=8, pady=9)

                    remarks_entry = tk.Entry(
                        body,
                        font=("Segoe UI", 10),
                        width=42
                    )
                    remarks_entry.grid(
                        row=len(fields) + 2,
                        column=1,
                        sticky="ew",
                        padx=8,
                        pady=9
                    )
                    form["remarks"] = remarks_entry

                    next_row = len(fields) + 3

                    tk.Label(
                        body, text="Performance",
                        bg="#f4f6f8", fg="#172554",
                        font=("Segoe UI", 10, "bold")
                    ).grid(row=next_row, column=0, sticky="w", padx=8, pady=9)

                    performance_combo = ttk.Combobox(
                        body,
                        values=("Good", "Very Good", "Weak", "Very Weak"),
                        state="readonly",
                        width=40
                    )
                    performance_combo.grid(
                        row=next_row, column=1, sticky="ew", padx=8, pady=9
                    )
                    form["performance_combo"] = performance_combo

                    tk.Label(
                        body, text="Result",
                        bg="#f4f6f8", fg="#172554",
                        font=("Segoe UI", 10, "bold")
                    ).grid(row=next_row + 1, column=0, sticky="w", padx=8, pady=9)

                    result_combo = ttk.Combobox(
                        body,
                        values=("Pass", "Fail"),
                        state="readonly",
                        width=40
                    )
                    result_combo.grid(
                        row=next_row + 1, column=1, sticky="ew", padx=8, pady=9
                    )
                    form["result_combo"] = result_combo

                    body.columnconfigure(1, weight=1)

                    button_frame = tk.Frame(
                        window,
                        bg="#f4f6f8"
                    )
                    button_frame.pack(pady=18)

                    tk.Button(
                        button_frame,
                        text="SAVE RESULT",
                        command=save_result,
                        bg="#15803d",
                        fg="white",
                        relief="flat",
                        padx=20,
                        pady=11
                    ).pack(side="left", padx=8)

                    tk.Button(
                        button_frame,
                        text="RETRY CAPTURE",
                        command=lambda: open_source_dialog(build_form),
                        bg="#2563eb",
                        fg="white",
                        relief="flat",
                        padx=20,
                        pady=11
                    ).pack(side="left", padx=8)

                    tk.Button(
                        button_frame,
                        text="CANCEL",
                        command=window.destroy,
                        bg="#475569",
                        fg="white",
                        relief="flat",
                        padx=20,
                        pady=11
                    ).pack(side="left", padx=8)

                for key, value in recognized.items():
                    if key == "remarks":
                        form["remarks"].delete(0, tk.END)
                        form["remarks"].insert(0, value)
                        continue

                    entry = form["entries"].get(key)
                    if entry is not None:
                        entry.delete(0, tk.END)
                        entry.insert(0, value)
                ocr_id = recognized.get("student_id", "").strip()
                ocr_name = recognized.get("name", "").strip()

                candidates = self.students.copy()

                if ocr_id:
                    candidates = candidates[
                        candidates["Student_ID"].astype(str)
                        .str.strip().str.casefold() == ocr_id.casefold()
                    ]

                if ocr_name:
                    candidates = candidates[
                        candidates["Name"].astype(str)
                        .str.strip().str.casefold() == ocr_name.casefold()
                    ]

                if ocr_id or ocr_name:
                    if len(candidates) == 1:
                        registered = candidates.iloc[0]
                        selected_value = (
                            f"{str(registered['Student_ID']).strip()} - "
                            f"{str(registered['Name']).strip()}"
                        )
                        form["student_combo"].set(selected_value)

                        form["entries"]["student_id"].delete(0, tk.END)
                        form["entries"]["student_id"].insert(
                            0, str(registered["Student_ID"])
                        )
                        form["entries"]["name"].delete(0, tk.END)
                        form["entries"]["name"].insert(
                            0, str(registered["Name"])
                        )
                    else:
                        form["student_combo"].set("")
                        messagebox.showwarning(
                            "Student Identity Verification",
                            "Paper par detected student information ka "
                            "registered record se unique match nahi mila. "
                            "Please manually verify and select the correct student.",
                            parent=form["window"]
                        )
                else:
                    current_id = str(
                        getattr(self, "current_student_id", "") or ""
                    ).strip()

                    if current_id:
                        current_matches = self.students[
                            self.students["Student_ID"].astype(str)
                            .str.strip().str.casefold() == current_id.casefold()
                        ]

                        if len(current_matches) == 1:
                            registered = current_matches.iloc[0]
                            form["student_combo"].set(
                                f"{str(registered['Student_ID']).strip()} - "
                                f"{str(registered['Name']).strip()}"
                            )
                            form["entries"]["student_id"].delete(0, tk.END)
                            form["entries"]["student_id"].insert(
                                0, str(registered["Student_ID"])
                            )
                            form["entries"]["name"].delete(0, tk.END)
                            form["entries"]["name"].insert(
                                0, str(registered["Name"])
                            )

                form["window"].lift()

                if not any(recognized.values()):
                    messagebox.showwarning(
                        "OCR Notice",
                        "OCR readable fields detect nahi kar saka. "
                        "Aap fields manually fill kar sakte hain.",
                        parent=form["window"]
                    )

            def save_result():
                try:
                    student_selection = form["student_combo"].get().strip()
                    exam_selection = form["exam_combo"].get().strip()

                    if not student_selection or not exam_selection:
                        messagebox.showwarning(
                            "Required",
                            "Existing student aur exam select karein.",
                            parent=form["window"]
                        )
                        return

                    student_id = student_selection.split(" - ", 1)[0].strip()
                    exam_id = exam_selection.split(" - ", 1)[0].strip()

                    students = self.students[
                        self.students["Student_ID"].astype(str).str.strip()
                        == student_id
                    ]

                    exams = self.exams[
                        self.exams["Exam_ID"].astype(str).str.strip()
                        == exam_id
                    ]

                    if len(students) != 1 or len(exams) != 1:
                        messagebox.showerror(
                            "Verification Error",
                            "Student ya exam record uniquely verify nahi hua.",
                            parent=form["window"]
                        )
                        return

                    student = students.iloc[0]
                    exam = exams.iloc[0]

                    entered_name = form["entries"]["name"].get().strip()
                    entered_id = form["entries"]["student_id"].get().strip()

                    if (
                        entered_id.casefold() != student_id.casefold()
                        or entered_name.casefold() != str(student["Name"]).strip().casefold()
                    ):
                        messagebox.showerror(
                            "Student Verification",
                            "Name aur Roll Number selected registered student "
                            "ke record se match nahi karte. Existing student select "
                            "karke registered details verify karein.",
                            parent=form["window"]
                        )
                        return

                    subject = form["entries"]["subject"].get().strip()
                    total_text = form["entries"]["total"].get().strip()
                    obtained_text = form["entries"]["obtained"].get().strip()

                    if not subject or not total_text or not obtained_text:
                        messagebox.showwarning(
                            "Missing Information",
                            "Subject, Total Marks aur Obtained Marks required hain.",
                            parent=form["window"]
                        )
                        return

                    try:
                        total = float(total_text)
                        obtained = float(obtained_text)
                        exam_total = float(exam["Total_Marks"])
                    except (ValueError, TypeError):
                        messagebox.showerror(
                            "Invalid Marks",
                            "Marks numeric values mein enter karein.",
                            parent=form["window"]
                        )
                        return

                    if total <= 0 or obtained < 0 or obtained > total:
                        messagebox.showerror(
                            "Invalid Marks",
                            "Total marks positive hone chahiye aur obtained marks "
                            "0 se total marks ke darmiyan hone chahiye.",
                            parent=form["window"]
                        )
                        return

                    if pd.isna(exam_total) or exam_total <= 0:
                        messagebox.showerror(
                            "Exam Error",
                            "Selected exam ka total marks record invalid hai.",
                            parent=form["window"]
                        )
                        return

                    current = self.marks.copy(deep=True)

                    for new_column in ("Performance", "Result", "Academic_Year"):
                        if new_column not in current.columns:
                            current[new_column] = ""

                    performance = form["performance_combo"].get().strip()
                    result = form["result_combo"].get().strip()
                    paper_date_text = form["entries"]["exam_date"].get().strip()

                    if performance not in ("Good", "Very Good", "Weak", "Very Weak"):
                        messagebox.showwarning(
                            "Performance Required",
                            "Please select the student's performance.",
                            parent=form["window"]
                        )
                        return

                    if result not in ("Pass", "Fail"):
                        messagebox.showwarning(
                            "Result Required",
                            "Please select Pass or Fail.",
                            parent=form["window"]
                        )
                        return

                    paper_date = pd.to_datetime(paper_date_text, errors="coerce")
                    if pd.isna(paper_date):
                        messagebox.showerror(
                            "Invalid Exam Date",
                            "Exam Date valid format mein enter karein (YYYY-MM-DD).",
                            parent=form["window"]
                        )
                        return

                    selected_year = int(_get_student360_selected_year())
                    if paper_date.year != selected_year:
                        messagebox.showwarning(
                            "Academic Year Mismatch",
                            f"Selected academic year {selected_year} hai. "
                            "Exam date bhi isi year ki honi chahiye.",
                            parent=form["window"]
                        )
                        return

                    if "Exam_ID" not in current.columns:
                        current["Exam_ID"] = ""

                    if "Type" in current.columns:
                        existing = current[
                            (current["Exam_ID"].astype(str).str.strip() == exam_id)
                            & (current["Student_ID"].astype(str).str.strip() == student_id)
                            & (current["Type"].astype(str).str.strip().str.casefold() == "exam")
                        ]
                    else:
                        existing = current[
                            (current["Exam_ID"].astype(str).str.strip() == exam_id)
                            & (current["Student_ID"].astype(str).str.strip() == student_id)
                        ]

                    duplicate = existing[
                        existing["Topic"].astype(str).str.strip().str.casefold()
                        == subject.casefold()
                    ]

                    if not duplicate.empty:
                        messagebox.showerror(
                            "Duplicate Result",
                            "Is student ke liye is exam mein ye subject pehle se saved hai.",
                            parent=form["window"]
                        )
                        return

                    existing_total = pd.to_numeric(
                        existing["Total_Marks"],
                        errors="coerce"
                    ).fillna(0).sum()

                    if existing_total + total > exam_total:
                        messagebox.showerror(
                            "Exam Total Exceeded",
                            f"Exam total {exam_total:g} hai. "
                            f"Existing subject totals {existing_total:g} hain.",
                            parent=form["window"]
                        )
                        return

                    percentage = (obtained / total) * 100

                    record = {column: "" for column in current.columns}

                    record.update({
                        "Assessment_ID": (
                            f"EXAM-{exam_id}-{student_id}-{uuid.uuid4().hex[:10]}"
                        ),
                        "Student_ID": student_id,
                        "Name": str(student["Name"]),
                        "Type": "Exam",
                        "Topic": subject,
                        "Total_Marks": total,
                        "Obtained_Marks": obtained,
                        "Percentage": percentage,
                        "Grade": self._calculate_assessment_grade(percentage),
                        "Assessment_Date": paper_date.strftime("%Y-%m-%d"),
                        "Remarks": form["remarks"].get().strip(),
                        "Exam_ID": exam_id,
                        "Performance": performance,
                        "Result": result,
                        "Academic_Year": selected_year
                    })

                    confirmation = (
                        "Please verify before saving:\n\n"
                        f"Student: {student['Name']}\n"
                        f"Student ID: {student_id}\n"
                        f"Exam: {exam['Title']}\n"
                        f"Subject: {subject}\n"
                        f"Obtained Marks: {obtained:g} / {total:g}\n"
                        f"Percentage: {percentage:.2f}%\n\n"
                        "Save this result?"
                    )

                    if not messagebox.askyesno(
                        "Confirm Exam Result",
                        confirmation,
                        parent=form["window"]
                    ):
                        return

                    current = pd.concat(
                        [current, pd.DataFrame([record])],
                        ignore_index=True
                    )

                    self._save_exam_results_atomically(current)

                    self.marks = pd.read_excel(
                        EXCEL_FILE,
                        sheet_name="08_Marks"
                    )

                    if str(
                        getattr(self, "current_student_id", "")
                    ).strip() == student_id:
                        self._refresh_after_assessment_change()

                    messagebox.showinfo(
                        "Success",
                        "Exam result successfully save ho gaya.",
                        parent=form["window"]
                    )

                    form["window"].destroy()

                except Exception as error:
                    messagebox.showerror(
                        "Save Error",
                        f"Result save nahi ho saka:\n{error}",
                        parent=form["window"]
                    )

            open_source_dialog(build_form)

        except Exception as error:
            messagebox.showerror(
                "Scanner Error",
                f"Paper scanning failed:\n{error}"
            )
    def _open_exam_results_manager(
        self, institution_name=None, student_id=None,
        selected_assessment_id=None, initial_action=None
    ):
                  
        """Enter dynamic subject-wise results for an existing exam and student."""
        dialog = tk.Toplevel(self.root)
        dialog.title("ClassIQ AI - Manage Exam Results")
        dialog.geometry("1100x720")
        dialog.minsize(950, 600)
        # Keep the native Windows title bar and independent window controls.
        dialog.configure(bg="#f4f6f8")

        tk.Label(
            dialog, text="MANAGE EXAM RESULTS",
            bg="#f4f6f8", fg="#172554",
            font=("Segoe UI Semibold", 15)
        ).pack(anchor="w", padx=22, pady=(18, 12))

        selectors = tk.Frame(dialog, bg="white")
        selectors.pack(fill="x", padx=20, pady=8)

                # ----------------------------------------------------
        # INSTITUTION, STUDENT & ASSESSMENT DATE
        # ----------------------------------------------------
        from tkcalendar import DateEntry

        selectors.columnconfigure(1, weight=1)
        selectors.columnconfigure(3, weight=1)

        label_style = {
            "bg": "white",
            "fg": "#334155",
            "font": ("Segoe UI", 9, "bold")
        }

        tk.Label(
            selectors,
            text="Institute / College / University Name",
            **label_style
        ).grid(row=0, column=0, padx=12, pady=14, sticky="w")

        institution_entry = ttk.Entry(selectors, width=38)
        institution_entry.grid(
            row=0, column=1, padx=10, pady=14, sticky="ew"
        )

        tk.Label(
            selectors,
            text="Student",
            **label_style
        ).grid(row=0, column=2, padx=12, pady=14, sticky="w")

        student_values = [
            f"{str(row['Student_ID']).strip()} - "
            f"{str(row['Name']).strip()}"
            for _, row in self.students.iterrows()
        ]

        student_combo = ttk.Combobox(
            selectors,
            state="readonly",
            width=32,
            values=student_values
        )
        student_combo.grid(
            row=0, column=3, padx=10, pady=14, sticky="ew"
        )

        if institution_name:
            institution_entry.insert(0, str(institution_name))

        if student_id:
            selected_prefix = f"{str(student_id).strip()} - "
            for student_value in student_values:
                if student_value.startswith(selected_prefix):
                    student_combo.set(student_value)
                    break

        tk.Label(
            selectors,
            text="Assessment Date",
            **label_style
        ).grid(row=1, column=0, padx=12, pady=12, sticky="w")

        assessment_date_picker = DateEntry(
            selectors,
            width=20,
            date_pattern="yyyy-mm-dd",
            background="#172554",
            foreground="white",
            borderwidth=2,
            state="readonly"
        )
        assessment_date_picker.grid(
            row=1, column=1, padx=10, pady=12, sticky="w"
        )
        notebook = ttk.Notebook(dialog)
        notebook.pack(fill="both", expand=True, padx=20, pady=(8, 0))

        entry_tab = tk.Frame(notebook, bg="#f4f6f8")
        saved_tab = tk.Frame(notebook, bg="#f4f6f8")
        notebook.add(entry_tab, text="Enter Results")
        notebook.add(saved_tab, text="Saved Results")

        tk.Label(
            entry_tab,
            text="Add one row for each subject. You can add subjects whenever required.",
            bg="#f4f6f8", fg="#475569",
            font=("Segoe UI", 9)
        ).pack(anchor="w", padx=22, pady=(10, 5))

        table = tk.Frame(entry_tab, bg="white")
        table.pack(fill="both", expand=True, padx=20, pady=8)

        headers = [
            "Subject", "Total Marks", "Obtained Marks",
            "Remarks", "Performance", "Result"
        ]
        for col, title in enumerate(headers):
            tk.Label(
                table, text=title, bg="#172554", fg="white",
                font=("Segoe UI", 9, "bold"), padx=8, pady=9
            ).grid(row=0, column=col, sticky="nsew", padx=1, pady=1)

        for col, weight in enumerate((3, 1, 1, 3, 2, 1)):
            table.columnconfigure(col, weight=weight)

        subject_rows = []

        def add_subject_row():
            row_number = len(subject_rows) + 1
            widgets = []
            for col, width in enumerate((20, 11, 13, 18)):
                entry = ttk.Entry(table, width=width)
                entry.grid(
                    row=row_number, column=col, sticky="ew",
                    padx=4, pady=6
                )
                if col == 1:
                    entry.insert(0, "100")
                widgets.append(entry)

            performance_combo = ttk.Combobox(
                table, state="normal", width=13,
                values=("Outstanding Performance", "Excellent Performance",
                        "Very Good Performance", "Good Performance",
                        "Average Performance", "Needs Improvement",
                        "Weak Performance", "Very Weak Performance")
            )
            performance_combo.grid(
                row=row_number, column=4, sticky="ew",
                padx=4, pady=6
            )
            widgets.append(performance_combo)

            result_combo = ttk.Combobox(
                table, state="normal", width=12,
                values=("Pass", "Fail")
            )
            result_combo.grid(
                row=row_number, column=5, sticky="ew",
                padx=4, pady=6
            )
            widgets.append(result_combo)

            subject_rows.append(widgets)

        def remove_subject_row():
            if len(subject_rows) <= 1:
                messagebox.showinfo(
                    "Subject Rows", "At least one subject row is required.",
                    parent=dialog
                )
                return
            widgets = subject_rows.pop()
            for widget in widgets:
                widget.destroy()

        add_subject_row()
        add_subject_row()
        add_subject_row()

        row_actions = tk.Frame(entry_tab, bg="#f4f6f8")
        row_actions.pack(fill="x", padx=20, pady=5)

        tk.Button(
            row_actions, text="+ Add Subject",
            command=add_subject_row, bg="#2563eb", fg="white",
            relief="flat", padx=12, pady=7
        ).pack(side="left", padx=4)

        tk.Button(
            row_actions, text="Remove Last Row",
            command=remove_subject_row, bg="#64748b", fg="white",
            relief="flat", padx=12, pady=7
        ).pack(side="left", padx=4)

        # ----------------------------------------------------
        # SAVED SUBJECT RESULTS
        # ----------------------------------------------------
        saved_frame = tk.Frame(saved_tab, bg="white")
        saved_frame.pack(fill="both", expand=True, padx=10, pady=10)

        result_columns = (
            "Subject", "Total Marks", "Obtained Marks",
            "Percentage", "Grade", "Performance",
            "Result", "Assessment Date", "Remarks"
        )
        saved_tree = ttk.Treeview(
            saved_frame, columns=result_columns, show="headings"
        )

        result_widths = {
            "Subject": 140, "Total Marks": 95,
            "Obtained Marks": 105, "Percentage": 90,
            "Grade": 70, "Performance": 105,
            "Result": 80, "Assessment Date": 115, "Remarks": 200
        }
        for col in result_columns:
            saved_tree.heading(col, text=col)
            saved_tree.column(
                col, width=result_widths[col], minwidth=70, anchor="center"
            )

        saved_y = ttk.Scrollbar(
            saved_frame, orient="vertical", command=saved_tree.yview
        )
        saved_x = ttk.Scrollbar(
            saved_frame, orient="horizontal", command=saved_tree.xview
        )
        saved_tree.configure(
            yscrollcommand=saved_y.set, xscrollcommand=saved_x.set
        )
        saved_tree.pack(side="left", fill="both", expand=True)
        saved_y.pack(side="right", fill="y")
        saved_x.pack(side="bottom", fill="x")

        def refresh_saved_results(event=None):
            saved_tree.delete(*saved_tree.get_children())

            institution_name = institution_entry.get().strip()
            student_value = student_combo.get().strip()

            if not student_value:
                return

            student_id = student_value.split(" - ", 1)[0].strip()

            source = self.marks.copy()

            if not all(
                col in source.columns
                for col in ["Institution_Name", "Student_ID"]
            ):
                return

            student_records = source[
                source["Student_ID"]
                .fillna("")
                .astype(str)
                .str.strip()
                .eq(student_id)
            ].copy()

            institution_values = (
                student_records["Institution_Name"]
                .fillna("")
                .astype(str)
                .str.strip()
            )

            exact_matches = (
                pd.Series(True, index=student_records.index)
                if not institution_name
                else institution_values.str.casefold().eq(
                    institution_name.casefold()
                )
            )

            if exact_matches.any():
                selected = student_records.loc[exact_matches]
            else:
                from difflib import SequenceMatcher

                def normalize_institution(value):
                    return "".join(
                        char for char in str(value).casefold()
                        if char.isalnum()
                    )

                requested_name = normalize_institution(institution_name)
                candidate_names = institution_values[
                    institution_values.ne("")
                ].drop_duplicates()

                scores = [
                    (
                        SequenceMatcher(
                            None,
                            requested_name,
                            normalize_institution(candidate)
                        ).ratio(),
                        candidate
                    )
                    for candidate in candidate_names
                ]

                scores.sort(key=lambda item: item[0], reverse=True)

                selected = student_records.iloc[0:0]

                if scores and scores[0][0] >= 0.90:
                    best_score = scores[0][0]
                    best_names = [
                        name for score, name in scores
                        if abs(score - best_score) < 0.000001
                    ]

                    if len(best_names) == 1:
                        selected = student_records.loc[
                            institution_values.eq(best_names[0])
                        ]

            for _, record in selected.iterrows():
                assessment_id = str(
                    record.get("Assessment_ID", "")
                ).strip()

                if not assessment_id:
                    continue

                saved_tree.insert(
                    "",
                    "end",
                    iid=assessment_id,
                    values=(
                        record.get("Topic", ""),
                        record.get("Total_Marks", ""),
                        record.get("Obtained_Marks", ""),
                        record.get("Percentage", ""),
                        record.get("Grade", ""),
                        record.get("Performance", ""),
                        record.get("Result", ""),
                        record.get("Assessment_Date", ""),
                        record.get("Remarks", "")
                    )
                )

        def edit_saved_result():
            selection = saved_tree.selection()
            if not selection:
                messagebox.showwarning("Select Result", "Please select a saved subject result.", parent=dialog)
                return

            assessment_id = str(selection[0])
            matches = self.marks[
                self.marks["Assessment_ID"].fillna("").astype(str).str.strip().eq(assessment_id)
            ]
            if len(matches) != 1:
                messagebox.showerror("Result Not Found", "The selected result could not be uniquely identified.", parent=dialog)
                return

            original = matches.iloc[0]
            edit_dialog = tk.Toplevel(dialog)
            edit_dialog.title("Edit Subject Result")
            edit_dialog.geometry("520x570")
            edit_dialog.minsize(480, 520)
            edit_dialog.transient(dialog)
            edit_dialog.grab_set()
            edit_dialog.configure(bg="#f4f6f8")

            fields = {}
            for row_no, (label, key) in enumerate((
                ("Subject", "Topic"),
                ("Total Marks", "Total_Marks"),
                ("Obtained Marks", "Obtained_Marks"),
                ("Assessment Date (YYYY-MM-DD)", "Assessment_Date"),
                ("Remarks", "Remarks")
            )):
                tk.Label(edit_dialog, text=label, bg="#f4f6f8").grid(
                    row=row_no, column=0, padx=18, pady=10, sticky="w"
                )
                entry = ttk.Entry(edit_dialog, width=30)
                entry.grid(row=row_no, column=1, padx=12, pady=10, sticky="ew")
                value = original.get(key, "")
                if pd.notna(value):
                    if key == "Assessment_Date":
                        parsed_date = pd.to_datetime(value, errors="coerce")
                        value = parsed_date.strftime("%Y-%m-%d") if pd.notna(parsed_date) else str(value)
                    entry.insert(0, str(value))
                fields[key] = entry

            tk.Label(edit_dialog, text="Performance", bg="#f4f6f8").grid(
                row=5, column=0, padx=18, pady=10, sticky="w"
            )
            performance_combo = ttk.Combobox(
                edit_dialog, state="readonly", width=28,
                values=("Good", "Very Good", "Weak", "Very Weak")
            )
            performance_combo.grid(
                row=5, column=1, padx=12, pady=10, sticky="ew"
            )
            performance_value = str(original.get("Performance", "") or "").strip()
            if performance_value in ("Good", "Very Good", "Weak", "Very Weak"):
                performance_combo.set(performance_value)

            tk.Label(edit_dialog, text="Result", bg="#f4f6f8").grid(
                row=6, column=0, padx=18, pady=10, sticky="w"
            )
            result_combo = ttk.Combobox(
                edit_dialog, state="readonly", width=28,
                values=("Pass", "Fail")
            )
            result_combo.grid(
                row=6, column=1, padx=12, pady=10, sticky="ew"
            )
            result_value = str(original.get("Result", "") or "").strip()
            if result_value in ("Pass", "Fail"):
                result_combo.set(result_value)

            edit_dialog.columnconfigure(1, weight=1)

            def save_edit():
                subject = fields["Topic"].get().strip()
                try:
                    total = float(fields["Total_Marks"].get().strip())
                    obtained = float(fields["Obtained_Marks"].get().strip())
                except ValueError:
                    messagebox.showwarning("Invalid Marks", "Marks must be numeric.", parent=edit_dialog)
                    return

                if not subject or total <= 0 or obtained < 0 or obtained > total:
                    messagebox.showwarning("Invalid Result", "Enter a subject, positive total, and obtained marks between zero and total.", parent=edit_dialog)
                    return

                performance = performance_combo.get().strip()
                result = result_combo.get().strip()
                exam_date = pd.to_datetime(
                    fields["Assessment_Date"].get().strip(),
                    errors="coerce"
                )

                if performance not in ("Good", "Very Good", "Weak", "Very Weak") or result not in ("Pass", "Fail"):
                    messagebox.showwarning(
                        "Selection Required",
                        "Please select Performance and Pass/Fail.",
                        parent=edit_dialog
                    )
                    return

                if pd.isna(exam_date):
                    messagebox.showwarning(
                        "Invalid Exam Date",
                        "Enter a valid exam date in YYYY-MM-DD format.",
                        parent=edit_dialog
                    )
                    return

                selected_year = int(_get_student360_selected_year())
                if exam_date.year != selected_year:
                    messagebox.showwarning(
                        "Academic Year Mismatch",
                        f"Selected academic year {selected_year} hai. "
                        "Assessment date bhi isi year ki honi chahiye.",
                        parent=edit_dialog
                    )
                    return

                institution_name = institution_entry.get().strip()
                student_id = student_combo.get().split(" - ", 1)[0].strip()

                if not institution_name or not student_id:
                    messagebox.showwarning(
                        "Missing Information",
                        "Institute name and student are required.",
                        parent=edit_dialog
                    )
                    return

                current = self.marks.copy(deep=True)

                if "Institution_Name" not in current.columns:
                    messagebox.showerror(
                        "Missing Column",
                        "Institution_Name column is unavailable.",
                        parent=edit_dialog
                    )
                    return

                scope = current[
                    current["Institution_Name"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .str.casefold()
                    .eq(institution_name.casefold())
                    &
                    current["Student_ID"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .eq(student_id)
                ]

                other = scope[
                    scope["Assessment_ID"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .ne(assessment_id)
                ]

                duplicate = (
                    other["Topic"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .str.casefold()
                    .eq(subject.casefold())
                    .any()
                )

                if duplicate:
                    messagebox.showwarning(
                        "Duplicate Subject",
                        "Another saved result already uses this subject.",
                        parent=edit_dialog
                    )
                    return

                idx = matches.index[0]
                percentage = round((obtained / total) * 100, 2)
                current.at[idx, "Topic"] = subject
                current.at[idx, "Total_Marks"] = total
                current.at[idx, "Obtained_Marks"] = obtained
                current.at[idx, "Percentage"] = percentage
                current.at[idx, "Grade"] = self._calculate_assessment_grade(percentage)
                current.at[idx, "Remarks"] = fields["Remarks"].get().strip()
                current.at[idx, "Assessment_Date"] = exam_date.strftime("%Y-%m-%d")
                if "Academic_Year" not in current.columns:
                    current["Academic_Year"] = ""
                current.at[idx, "Academic_Year"] = selected_year
                current.at[idx, "Performance"] = performance
                current.at[idx, "Result"] = result

                if not messagebox.askyesno(
                    "Confirm Changes",
                    f"Save changes to {subject}?\n\n"
                    f"Marks: {obtained:g}/{total:g}\\n"
                    f"Assessment Date: {exam_date.strftime('%Y-%m-%d')}\\n"
                    f"Performance: {performance}\\n"
                    f"Result: {result}",
                    parent=edit_dialog
                ):
                    return

                try:
                    self._save_exam_results_atomically(current)
                    self.marks = pd.read_excel(EXCEL_FILE, sheet_name="08_Marks")
                    if str(getattr(self, "current_student_id", "")).strip() == student_id:
                        self._refresh_after_assessment_change()
                    refresh_saved_results()
                    edit_dialog.destroy()
                    messagebox.showinfo("Updated", "Subject result updated successfully.", parent=dialog)
                except Exception as exc:
                    messagebox.showerror("Update Failed", f"Workbook was not replaced successfully.\n\n{exc}", parent=edit_dialog)

            tk.Button(
                edit_dialog, text="Save Changes", command=save_edit,
                bg="#0f766e", fg="white", relief="flat", padx=14, pady=8
            ).grid(row=7, column=1, padx=12, pady=16, sticky="e")

        def build_exam_results_pdf(output_path):
            institution_name = institution_entry.get().strip()
            student_value = student_combo.get().strip()
            assessment_date = assessment_date_picker.get_date().strftime("%Y-%m-%d")

            if not institution_name or not student_value:
                messagebox.showwarning(
                    "Selection Required",
                    "Please enter an institution name and select a student.",
                    parent=dialog
                )
                return False

            student_id = student_value.split(" - ", 1)[0].strip()
            records = self.marks.copy()

            required = {"Institution_Name", "Student_ID"}
            if not required.issubset(records.columns):
                raise ValueError(
                    "Institution_Name or Student_ID column is missing from 08_Marks."
                )

            records = records[
                records["Institution_Name"].fillna("").astype(str).str.strip().str.casefold().eq(institution_name.casefold())
                & records["Student_ID"].fillna("").astype(str).str.strip().eq(student_id)
            ]

            if records.empty:
                messagebox.showwarning(
                    "No Results",
                    "No saved subject results are available for this institution and student.",
                    parent=dialog
                )
                return False

            student_name = str(records.iloc[0].get("Name", student_id))
            clean = lambda value: "-" if pd.isna(value) or str(value).strip().lower() in ("", "nan", "none") else str(value)
            paragraph_text = lambda value: escape(clean(value))

            rows = [[
                "Subject", "Total", "Obtained", "%", "Grade",
                "Performance", "Result", "Remarks"
            ]]

            total_marks = 0.0
            obtained_marks = 0.0

            for _, record in records.iterrows():
                total = pd.to_numeric(record.get("Total_Marks", 0), errors="coerce")
                obtained = pd.to_numeric(record.get("Obtained_Marks", 0), errors="coerce")
                if pd.notna(total):
                    total_marks += float(total)
                if pd.notna(obtained):
                    obtained_marks += float(obtained)

                rows.append([
                    clean(record.get("Topic", "")),
                    clean(record.get("Total_Marks", "")),
                    clean(record.get("Obtained_Marks", "")),
                    clean(record.get("Percentage", "")),
                    clean(record.get("Grade", "")),
                    clean(record.get("Performance", "")),
                    clean(record.get("Result", "")),
                    clean(record.get("Remarks", ""))
                ])

            overall_percentage = (
                round((obtained_marks / total_marks) * 100, 2)
                if total_marks > 0 else 0
            )

            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import getSampleStyleSheet
            from xml.sax.saxutils import escape
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

            document = SimpleDocTemplate(
                output_path,
                pagesize=landscape(A4),
                rightMargin=24,
                leftMargin=24,
                topMargin=28,
                bottomMargin=28
            )
            styles = getSampleStyleSheet()
            story = [
                Paragraph("ClassIQ AI - Institution Examination Results", styles["Title"]),
                Spacer(1, 12),
                Paragraph(
                    f"<b>Student:</b> {paragraph_text(student_name)}"
                    f"&nbsp;&nbsp;&nbsp; <b>Student ID:</b> {paragraph_text(student_id)}",
                    styles["Normal"]
                ),
                Spacer(1, 6),
                Paragraph(
                    f"<b>Institution:</b> {paragraph_text(institution_name)}"
                    f"&nbsp;&nbsp;&nbsp; <b>Assessment Date:</b> {paragraph_text(assessment_date)}",
                    styles["Normal"]
                ),
                Spacer(1, 14)
            ]

            table = Table(
                rows,
                repeatRows=1,
                colWidths=[105, 48, 58, 42, 48, 72, 48, 190]
            )
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white, colors.HexColor("#F1F5F9")
                ]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("PADDING", (0, 0), (-1, -1), 6)
            ]))
            story.extend([
                table,
                Spacer(1, 14),
                Paragraph(
                    f"<b>Total:</b> {obtained_marks:g} / {total_marks:g}"
                    f"&nbsp;&nbsp;&nbsp; <b>Overall Percentage:</b> {overall_percentage}%",
                    styles["Heading3"]
                )
            ])
            document.build(story)
            return True

        def export_saved_results_pdf():
            output_path = filedialog.asksaveasfilename(
                parent=dialog,
                title="Export Exam Results to PDF",
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")],
                initialfile="ClassIQ_AI_Exam_Results.pdf"
            )
            if not output_path:
                return

            try:
                if build_exam_results_pdf(output_path):
                    messagebox.showinfo(
                        "PDF Export",
                        f"Exam results PDF saved successfully:\n{output_path}",
                        parent=dialog
                    )
            except Exception as exc:
                messagebox.showerror(
                    "PDF Export Failed",
                    f"Could not create the PDF:\n\n{exc}",
                    parent=dialog
                )

        def print_saved_results():
            try:
                with tempfile.NamedTemporaryFile(
                    prefix="ClassIQ_AI_Exam_Results_",
                    suffix=".pdf",
                    delete=False
                ) as temp_file:
                    temp_path = temp_file.name

                if not build_exam_results_pdf(temp_path):
                    try:
                        os.remove(temp_path)
                    except OSError:
                        pass
                    return

                os.startfile(temp_path, "print")
                messagebox.showinfo(
                    "Print",
                    "The exam results PDF was sent to the default PDF application's print command. "
                    "Complete printing in that application.",
                    parent=dialog
                )
            except Exception as exc:
                messagebox.showerror(
                    "Print Failed",
                    f"Could not start printing:\n\n{exc}",
                    parent=dialog
                )

        def delete_saved_result():
            selection = saved_tree.selection()
            if not selection:
                messagebox.showwarning("Select Result", "Please select a saved subject result.", parent=dialog)
                return

            assessment_id = str(selection[0])
            matches = self.marks[
                self.marks["Assessment_ID"].fillna("").astype(str).str.strip().eq(assessment_id)
            ]
            if len(matches) != 1:
                messagebox.showerror("Result Not Found", "The selected result could not be uniquely identified.", parent=dialog)
                return

            subject = str(matches.iloc[0].get("Topic", ""))
            if not messagebox.askyesno(
                "Confirm Delete",
                f"Delete the saved result for {subject}?\n\nA workbook backup will be created first.",
                parent=dialog
            ):
                return

            current = self.marks.drop(index=matches.index[0]).copy()
            try:
                self._save_exam_results_atomically(current)
                self.marks = pd.read_excel(EXCEL_FILE, sheet_name="08_Marks")
                student_id = student_combo.get().split(" - ", 1)[0].strip()
                if str(getattr(self, "current_student_id", "")).strip() == student_id:
                    self._refresh_after_assessment_change()
                refresh_saved_results()
                messagebox.showinfo("Deleted", "Selected subject result deleted. Other results were preserved.", parent=dialog)
            except Exception as exc:
                messagebox.showerror("Delete Failed", f"Workbook was not replaced successfully.\n\n{exc}", parent=dialog)

        institution_entry.bind("<KeyRelease>", refresh_saved_results)
        student_combo.bind("<<ComboboxSelected>>", refresh_saved_results)

        saved_actions = tk.Frame(saved_tab, bg="#f4f6f8")
        saved_actions.pack(fill="x", padx=10, pady=(0, 10))

        tk.Button(
            saved_actions, text="Edit Selected",
            command=edit_saved_result,
            bg="#2563eb", fg="white", relief="flat",
            padx=14, pady=7
        ).pack(side="left", padx=4)

        tk.Button(
            saved_actions, text="Delete Selected",
            command=delete_saved_result,
            bg="#dc2626", fg="white", relief="flat",
            padx=14, pady=7
        ).pack(side="left", padx=4)

        tk.Button(
            saved_actions, text="Export PDF",
            command=export_saved_results_pdf,
            bg="#7c3aed", fg="white", relief="flat",
            padx=14, pady=7
        ).pack(side="left", padx=4)

        tk.Button(
            saved_actions, text="Print",
            command=print_saved_results,
            bg="#0f766e", fg="white", relief="flat",
            padx=14, pady=7
        ).pack(side="left", padx=4)

        tk.Button(
            saved_actions, text="Refresh",
            command=refresh_saved_results,
            bg="#475569", fg="white", relief="flat",
            padx=14, pady=7
        ).pack(side="left", padx=4)

        refresh_saved_results()

        if selected_assessment_id:
            def run_requested_exam_action():
                if not dialog.winfo_exists():
                    return

                if saved_tree.exists(str(selected_assessment_id)):
                    saved_tree.selection_set(str(selected_assessment_id))
                    saved_tree.focus(str(selected_assessment_id))
                    saved_tree.see(str(selected_assessment_id))
                    notebook.select(saved_tab)

                    handlers = {
                        "edit": edit_saved_result,
                        "delete": delete_saved_result,
                        "print": print_saved_results,
                        "pdf": export_saved_results_pdf
                    }
                    handler = handlers.get(str(initial_action or "").lower())
                    if handler:
                        handler()

            dialog.after(150, run_requested_exam_action)

        def save_results():
            institution_name = institution_entry.get().strip()
            student_value = student_combo.get().strip()

            if not institution_name or not student_value:
                messagebox.showwarning(
                    "Selection Required",
                    "Please enter the institution name and select a student.",
                    parent=dialog
                )
                return

            student_id = student_value.split(" - ", 1)[0].strip()
            student_matches = self.students[
                self.students["Student_ID"].astype(str).str.strip().eq(student_id)
            ]

            if len(student_matches) != 1:
                messagebox.showerror(
                    "Selection Error",
                    "Could not uniquely identify the selected student.",
                    parent=dialog
                )
                return

            student = student_matches.iloc[0]
            assessment_date = pd.to_datetime(
                assessment_date_picker.get_date(),
                errors="coerce"
            )

            if pd.isna(assessment_date):
                messagebox.showerror(
                    "Assessment Date",
                    "Please select a valid assessment date.",
                    parent=dialog
                )
                return

            selected_year = int(_get_student360_selected_year())
            if assessment_date.year != selected_year:
                messagebox.showwarning(
                    "Academic Year Mismatch",
                    f"Selected academic year {selected_year} hai. "
                    "Assessment date bhi isi year ki honi chahiye.",
                    parent=dialog
                )
                return

            pending = []
            seen_subjects = set()

            for widgets in subject_rows:
                (
                    subject, total_text, obtained_text, remarks,
                    performance, result
                ) = [widget.get().strip() for widget in widgets]

                if not any((
                    subject, total_text, obtained_text,
                    remarks, performance, result
                )):
                    continue

                if not subject or not total_text or not obtained_text:
                    messagebox.showwarning(
                        "Incomplete Subject",
                        "Enter Subject, Total Marks and Obtained Marks for each used row.",
                        parent=dialog
                    )
                    return

                try:
                    total = float(total_text)
                    obtained = float(obtained_text)
                except ValueError:
                    messagebox.showwarning(
                        "Invalid Marks",
                        "Marks must be numeric.",
                        parent=dialog
                    )
                    return

                if total <= 0 or obtained < 0 or obtained > total:
                    messagebox.showwarning(
                        "Invalid Marks",
                        "Total must be greater than zero; obtained marks must be between zero and total.",
                        parent=dialog
                    )
                    return

                subject_key = subject.casefold()
                if subject_key in seen_subjects:
                    messagebox.showwarning(
                        "Duplicate Subject",
                        f"{subject} appears more than once.",
                        parent=dialog
                    )
                    return

                seen_subjects.add(subject_key)
                percentage = round((obtained / total) * 100, 2)

                if not performance:
                    if percentage >= 90:
                        performance = "Outstanding Performance"
                    elif percentage >= 80:
                        performance = "Excellent Performance"
                    elif percentage >= 70:
                        performance = "Very Good Performance"
                    elif percentage >= 60:
                        performance = "Good Performance"
                    elif percentage >= 50:
                        performance = "Average Performance"
                    elif percentage >= 40:
                        performance = "Needs Improvement"
                    else:
                        performance = "Very Weak Performance"

                if not result:
                    result = "Pass" if percentage >= 50 else "Fail"

                pending.append({
                    "subject": subject,
                    "total": total,
                    "obtained": obtained,
                    "percentage": percentage,
                    "grade": self._calculate_assessment_grade(percentage),
                    "remarks": remarks,
                    "performance": performance,
                    "result": result
                })

            if not pending:
                messagebox.showwarning(
                    "No Subjects",
                    "Please enter at least one subject.",
                    parent=dialog
                )
                return

            current = self.marks.copy(deep=True)

            required_columns = (
                "Assessment_ID", "Student_ID", "Name", "Type",
                "Topic", "Total_Marks", "Obtained_Marks",
                "Percentage", "Grade", "Assessment_Date",
                "Remarks", "Exam_ID", "Institution_Name",
                "Performance", "Result", "Assessment_Group_ID",
                "Academic_Year"
            )

            for column in required_columns:
                if column not in current.columns:
                    current[column] = ""

            import uuid
            assessment_group_id = f"GROUP-{uuid.uuid4().hex[:16]}"

            existing = current[
                current["Assessment_Group_ID"]
                .fillna("")
                .astype(str)
                .str.strip()
                .eq(assessment_group_id)
                &
                current["Institution_Name"]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.casefold()
                .eq(institution_name.casefold())
                &
                current["Student_ID"]
                .fillna("")
                .astype(str)
                .str.strip()
                .eq(student_id)
            ]

            existing_subjects = set(
                existing["Topic"]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.casefold()
            )

            duplicate_subjects = [
                item["subject"] for item in pending
                if item["subject"].casefold() in existing_subjects
            ]

            if duplicate_subjects:
                messagebox.showwarning(
                    "Existing Results",
                    "Results already exist for: "
                    + ", ".join(duplicate_subjects)
                    + ". Existing records were not overwritten.",
                    parent=dialog
                )
                return

            confirmation_lines = [
                "Please verify these examination results:",
                "",
                f"Institution: {institution_name}",
                f"Student: {student['Name']}",
                f"Student ID: {student_id}",
                f"Assessment Date: {assessment_date.strftime('%Y-%m-%d')}",
                ""
            ]

            for item in pending:
                confirmation_lines.append(
                    f"{item['subject']}: {item['obtained']:g}/{item['total']:g} "
                    f"({item['percentage']:.2f}%) | "
                    f"Performance: {item['performance']} | "
                    f"Result: {item['result']}"
                )

            confirmation_lines.extend([
                "",
                "Save these results to the workbook?"
            ])

            if not messagebox.askyesno(
                "Confirm Examination Results",
                "\n".join(confirmation_lines),
                parent=dialog
            ):
                return

            for item in pending:
                record = {column: "" for column in current.columns}
                record.update({
                    "Assessment_ID": (
                        f"INST-{student_id}-{uuid.uuid4().hex[:12]}"
                    ),
                    "Student_ID": student_id,
                    "Name": str(student["Name"]),
                    "Type": "Exam",
                    "Topic": item["subject"],
                    "Total_Marks": item["total"],
                    "Obtained_Marks": item["obtained"],
                    "Percentage": item["percentage"],
                    "Grade": item["grade"],
                    "Assessment_Date": assessment_date.strftime("%Y-%m-%d"),
                    "Remarks": item["remarks"],
                    "Exam_ID": "",
                    "Institution_Name": institution_name,
                    "Performance": item["performance"],
                    "Result": item["result"],
                    "Assessment_Group_ID": assessment_group_id,
                    "Academic_Year": selected_year
                })

                current = pd.concat(
                    [current, pd.DataFrame([record], columns=current.columns)],
                    ignore_index=True
                )

            try:
                self._save_exam_results_atomically(current)
                self.marks = pd.read_excel(
                    EXCEL_FILE,
                    sheet_name="08_Marks"
                )

                if str(getattr(self, "current_student_id", "")).strip() == student_id:
                    self._refresh_after_assessment_change()

                refresh_saved_results()

                messagebox.showinfo(
                    "Results Saved",
                    f"{len(pending)} subject result(s) saved successfully.\n"
                    "Saved Results has been refreshed.",
                    parent=dialog
                )

            except Exception as exc:
                messagebox.showerror(
                    "Save Examination Results",
                    f"Results could not be saved. Existing workbook was preserved.\n\n{exc}",
                    parent=dialog
                )

        buttons = tk.Frame(entry_tab, bg="#f4f6f8")
        buttons.pack(fill="x", padx=20, pady=(8, 18))

        tk.Button(
            buttons, text="Save Results", command=save_results,
            bg="#0f766e", fg="white", relief="flat",
            padx=18, pady=9, font=("Segoe UI", 9, "bold")
        ).pack(side="right", padx=5)

        tk.Button(
            buttons, text="Cancel", command=dialog.destroy,
            bg="#64748b", fg="white", relief="flat",
            padx=18, pady=9
        ).pack(side="right", padx=5)

    def _save_exam_results_atomically(self, updated_marks):
        """Back up, stage, verify and atomically replace the workbook."""
        import os
        import tempfile
        import shutil
        from datetime import datetime
        from openpyxl import load_workbook

        workbook_path = Path(EXCEL_FILE).resolve()
        if not workbook_path.is_file():
            raise FileNotFoundError(f"Workbook not found: {workbook_path}")

        staged_path = None
        check_book = None

        try:
            source_book = load_workbook(workbook_path, read_only=True)
            try:
                original_sheets = list(source_book.sheetnames)
            finally:
                source_book.close()

            if "08_Marks" not in original_sheets:
                raise ValueError("Required 08_Marks sheet is missing.")

            fd, temp_name = tempfile.mkstemp(
                prefix="classiq_exam_results_",
                suffix=".xlsx",
                dir=str(workbook_path.parent)
            )
            os.close(fd)
            staged_path = Path(temp_name)
            shutil.copy2(workbook_path, staged_path)

            with pd.ExcelWriter(
                staged_path, engine="openpyxl",
                mode="a", if_sheet_exists="replace"
            ) as writer:
                updated_marks.to_excel(
                    writer, sheet_name="08_Marks", index=False
                )

            check_book = load_workbook(
                staged_path, read_only=True, data_only=True
            )
            if list(check_book.sheetnames) != original_sheets:
                raise ValueError("Workbook sheet structure changed.")

            sheet = check_book["08_Marks"]
            rows = sheet.iter_rows(values_only=True)
            saved_headers = list(next(rows, ()))
            expected_headers = [str(column) for column in updated_marks.columns]

            if saved_headers != expected_headers:
                raise ValueError("Saved Marks headers failed verification.")

            saved_count = sum(1 for _ in rows)
            if saved_count != len(updated_marks):
                raise ValueError("Saved Marks row count failed verification.")

            check_book.close()
            check_book = None

            backup_dir = workbook_path.parent / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / (
                "SMARTCLASS_AI_BACKUP_EXAM_RESULTS_"
                + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                + ".xlsx"
            )
            shutil.copy2(workbook_path, backup_path)

            if not backup_path.is_file() or backup_path.stat().st_size == 0:
                raise IOError("Safety backup could not be verified.")

            os.replace(staged_path, workbook_path)
            staged_path = None

        finally:
            if check_book is not None:
                check_book.close()
            if staged_path is not None:
                try:
                    staged_path.unlink(missing_ok=True)
                except OSError:
                    pass

    def _add_exam_record(self):
        self._open_exam_dialog("add")

    def _edit_exam_record(self):
        selected = self.exams_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Exam",
                "Please select a Exam to edit.",
                parent=self.root
            )
            return

        values = self.exams_tree.item(selected[0], "values")
        module_id = str(values[0]).strip()
        matches = self.exams.index[
            self.exams["Exam_ID"].astype(str).str.strip().eq(module_id)
        ]

        if len(matches) != 1:
            messagebox.showerror(
                "Edit Exam",
                "Could not uniquely identify this Exam.",
                parent=self.root
            )
            return

        row_data = self.exams.loc[matches[0]].to_dict()
        row_data["_index"] = matches[0]
        self._open_exam_dialog("edit", row_data)

    def _delete_exam_record(self):
        selected = self.exams_tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Exam",
                "Please select an exam to delete.",
                parent=self.root
            )
            return

        exam_id = str(self.exams_tree.item(selected[0], "values")[0]).strip()
        matches = self.exams.index[
            self.exams["Exam_ID"].astype(str).str.strip().eq(exam_id)
        ]
        if len(matches) != 1:
            messagebox.showerror(
                "Delete Exam",
                "Could not uniquely identify this Exam.",
                parent=self.root
            )
            return

        if not messagebox.askyesno(
            "Move Exam to Recycle Bin",
            f"Move exam '{exam_id}' to the Recycle Bin?",
            parent=self.root
        ):
            return

        previous = self.exams.copy(deep=True)
        row = self.exams.loc[matches[0]]
        title = str(row.get("Title", "") or exam_id)
        archive_entry = None

        try:
            archive_entry, backup_name = _archive_profile_record(
                "exam", "07_Exams", row,
                student_id="", student_name=title
            )
            self.exams = self.exams.drop(
                index=matches[0]
            ).reset_index(drop=True)

            if not self._save_exams_sheet(show_message=False):
                self.exams = previous
                _discard_profile_archive(archive_entry)
                self._populate_exams()
                return

        except Exception as error:
            self.exams = previous
            messagebox.showerror(
                "Recycle Bin Error",
                f"Could not safely archive the exam.\n\n{error}",
                parent=self.root
            )
            return

        warning = _log_profile_recycle_action(
            "Exam Moved to Recycle Bin", f"{exam_id} - {title}"
        )
        self._populate_exams()
        messagebox.showinfo(
            "Exam Archived",
            f"Exam moved to the Recycle Bin. Safety backup: {backup_name}."
            + warning,
            parent=self.root
        )

    def _export_exams_pdf(self):
        """Export the currently visible Exams table to PDF."""
        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export Exams to PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="ClassIQ_AI_Exams.pdf"
        )
        if not output_path:
            return

        rows = [["Exam ID", "Title", "Total Marks", "Exam Date"]]

        for item in self.exams_tree.get_children():
            rows.append([
                "-" if value is None or str(value).strip() == ""
                or str(value).lower() == "nan" else str(value)
                for value in self.exams_tree.item(item, "values")
            ])

        if len(rows) == 1:
            rows.append(["-", "No exam records", "-", "-"])

        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

            document = SimpleDocTemplate(
                output_path,
                pagesize=landscape(A4)
            )
            table = Table(rows, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white, colors.HexColor("#F1F5F9")
                ]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("PADDING", (0, 0), (-1, -1), 7)
            ]))
            document.build([table])

            messagebox.showinfo(
                "PDF Export",
                f"Exams PDF saved:\n{output_path}",
                parent=self.root
            )
        except Exception as exc:
            messagebox.showerror(
                "PDF Export",
                f"Could not create Exams PDF:\n{exc}",
                parent=self.root
            )

    def _build_module_papers_section(self):

        card = self._card(self.content)

        card.pack(
            fill="x",
            pady=(14, 0)
        )

        tk.Label(
            card,
            text="MODULE PAPERS",
            bg="white",
            fg="#172554",
            font=("Segoe UI Semibold", 11)
        ).pack(
            anchor="w",
            padx=18,
            pady=(14, 8)
        )
        # Module Paper actions
        actions = tk.Frame(card, bg="white")
        actions.pack(fill="x", padx=18, pady=(0, 12))

        tk.Button(
            actions, text="Add Paper",
            command=self._add_module_paper_record, bg="#15803d", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            actions, text="Edit Selected",
            command=self._edit_module_paper_record, bg="#2563eb", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=6)

        tk.Button(
            actions, text="Delete Selected",
            command=self._delete_module_paper_record, bg="#dc2626", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=6)

        tk.Button(
            actions, text="Export PDF",
            command=self._export_module_papers_pdf, bg="#7c3aed", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=6)

        columns = (
            "Module ID",
            "Title",
            "Total Marks",
            "Paper Date"
        )

        self.module_papers_tree = ttk.Treeview(
            card,
            columns=columns,
            show="headings",
            height=12
        )

        widths = {
            "Module ID": 170,
            "Title": 330,
            "Total Marks": 140,
            "Paper Date": 150
        }

        for column in columns:
            self.module_papers_tree.heading(
                column,
                text=column
            )
            self.module_papers_tree.column(
                column,
                width=widths[column],
                anchor="w"
            )

        scrollbar = ttk.Scrollbar(
            card,
            orient="vertical",
            command=self.module_papers_tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            card,
            orient="horizontal",
            command=self.module_papers_tree.xview
        )

        self.module_papers_tree.configure(
            yscrollcommand=scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        self.module_papers_tree.pack(
            side="left",
            fill="both",
            expand=True,
            padx=(18, 0),
            pady=(0, 0)
        )

        scrollbar.pack(
            side="right",
            fill="y",
            padx=(0, 18),
            pady=(0, 0)
        )
        horizontal_scrollbar.pack(
            side="bottom",
            fill="x",
            padx=(18, 18),
            pady=(0, 18)
        )


    def _populate_module_papers(self):

        if not hasattr(self, "module_papers_tree"):
            return

        for item in self.module_papers_tree.get_children():
            self.module_papers_tree.delete(item)

        if self.module_papers.empty:
            return

        papers_df = self._filter_by_selected_month(
            self.module_papers,
            "Paper_Date"
        )

        for _, row in papers_df.iterrows():

            self.module_papers_tree.insert(
                "",
                "end",
                values=(
                    row.get("Module_ID", ""),
                    row.get("Title", ""),
                    row.get("Total_Marks", ""),
                    row.get("Paper_Date", "")
                )
            )


    def _build_exams_section(self):

        card = self._card(self.content)
        card.pack(fill="x", pady=(14, 0))

        header = tk.Frame(card, bg="white")
        header.pack(fill="x", padx=20, pady=(18, 6))

        tk.Label(
            header,
            text="EXAMINATION RESULTS",
            bg="white", fg="#172554",
            font=("Segoe UI Semibold", 12, "bold")
        ).pack(anchor="w")

        tk.Label(
            header,
            text="Institution-based examination history and subject-wise results.",
            bg="white", fg="#64748b",
            font=("Segoe UI", 9)
        ).pack(anchor="w", pady=(5, 0))

        # EXAM MASTER
        master_header = tk.Frame(card, bg="white")
        master_header.pack(fill="x", padx=20, pady=(14, 5))

        tk.Label(
            master_header,
            text="EXAM MASTER",
            bg="white",
            fg="#172554",
            font=("Segoe UI Semibold", 11, "bold")
        ).pack(anchor="w")

        master_actions = tk.Frame(card, bg="white")
        master_actions.pack(fill="x", padx=20, pady=6)

        master_buttons = [
            ("Add Exam", self._add_exam_record, "#0f766e"),
            ("Edit Exam", self._edit_exam_record, "#2563eb"),
            ("Delete Exam", self._delete_exam_record, "#dc2626"),
            ("Export Exams PDF", self._export_exams_pdf, "#7c3aed"),
        ]

        for title, command, color in master_buttons:
            tk.Button(
                master_actions,
                text=title,
                command=command,
                bg=color,
                fg="white",
                activeforeground="white",
                relief="flat",
                cursor="hand2",
                padx=12,
                pady=7,
                font=("Segoe UI", 9, "bold")
            ).pack(side="left", padx=(0, 6))

        master_table_frame = tk.Frame(card, bg="white")
        master_table_frame.pack(
            fill="x",
            padx=20,
            pady=(0, 12)
        )

        self.exams_columns = (
            "Exam ID",
            "Title",
            "Total Marks",
            "Exam Date",
            "Expected Subjects"
        )

        self.exams_tree = ttk.Treeview(
            master_table_frame,
            columns=self.exams_columns,
            show="headings",
            height=4
        )

        master_widths = {
            "Exam ID": 120,
            "Title": 220,
            "Total Marks": 120,
            "Exam Date": 140,
            "Expected Subjects": 150
        }

        for column in self.exams_columns:
            self.exams_tree.heading(column, text=column)
            self.exams_tree.column(
                column,
                width=master_widths[column],
                minwidth=80,
                anchor="center",
                stretch=True
            )

        master_scroll = ttk.Scrollbar(
            master_table_frame,
            orient="vertical",
            command=self.exams_tree.yview
        )

        self.exams_tree.configure(
            yscrollcommand=master_scroll.set
        )

        self.exams_tree.pack(
            side="left",
            fill="x",
            expand=True
        )

        master_scroll.pack(
            side="right",
            fill="y"
        )

        self.exams_tree.bind(
            "<Double-1>",
            lambda event: self._edit_exam_record()
        )
        actions = tk.Frame(card, bg="white")
        actions.pack(fill="x", padx=20, pady=10)

        action_specs = [
            ("Manage Exam Results", lambda: self._open_exam_results_manager(student_id=getattr(self, "current_student_id", None)), "#0f766e"),
            ("Scan Paper", self._scan_exam_paper, "#0369a1"),
            ("Edit Selected", lambda: self._open_selected_exam_action("edit"), "#2563eb"),
            ("Delete Selected", lambda: self._open_selected_exam_action("delete"), "#dc2626"),
            ("Print", lambda: self._open_selected_exam_action("print"), "#0f766e"),
            ("PDF", lambda: self._open_selected_exam_action("pdf"), "#7c3aed"),
            ("Refresh", self._refresh_institution_exam_results, "#475569"),
        ]

        for title, command, color in action_specs:
            tk.Button(
                actions, text=title, command=command,
                bg=color, fg="white", activeforeground="white",
                relief="flat", cursor="hand2",
                padx=12, pady=8, font=("Segoe UI", 9, "bold")
            ).pack(side="left", padx=(0, 6))

        table_frame = tk.Frame(card, bg="white")
        table_frame.pack(fill="both", expand=True, padx=20, pady=(0, 18))

        self.exam_results_columns = (
            "Institution", "Assessment Date", "Subject",
            "Total Marks", "Obtained Marks", "Percentage",
            "Grade", "Performance", "Result", "Remarks"
        )

        self.exam_results_tree = ttk.Treeview(
            table_frame,
            columns=self.exam_results_columns,
            show="headings",
            height=9
        )

        widths = {
            "Institution": 190, "Assessment Date": 115,
            "Subject": 145, "Total Marks": 95,
            "Obtained Marks": 110, "Percentage": 95,
            "Grade": 75, "Performance": 110,
            "Result": 80, "Remarks": 200
        }

        for column in self.exam_results_columns:
            self.exam_results_tree.heading(column, text=column)
            self.exam_results_tree.column(
                column, width=widths[column],
                minwidth=65, anchor="center", stretch=False
            )

        exam_y = ttk.Scrollbar(
            table_frame, orient="vertical",
            command=self.exam_results_tree.yview
        )
        exam_x = ttk.Scrollbar(
            table_frame, orient="horizontal",
            command=self.exam_results_tree.xview
        )
        self.exam_results_tree.configure(
            yscrollcommand=exam_y.set,
            xscrollcommand=exam_x.set
        )

        self.exam_results_tree.grid(row=0, column=0, sticky="nsew")
        exam_y.grid(row=0, column=1, sticky="ns")
        exam_x.grid(row=1, column=0, sticky="ew")
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self.exam_results_tree.bind(
            "<Double-1>",
            lambda event: self._open_selected_exam_action("edit")
        )

        self._refresh_institution_exam_results()

    def _refresh_institution_exam_results(self):

        tree = getattr(self, "exam_results_tree", None)
        if tree is None:
            return

        tree.delete(*tree.get_children())

        student_id = str(
            getattr(self, "current_student_id", "")
        ).strip()

        if not student_id or not hasattr(self, "marks"):
            return

        source = self.marks.copy()

        required = {"Student_ID", "Type", "Assessment_ID", "Topic"}
        if not required.issubset(source.columns):
            return

        records = source[
            source["Student_ID"].fillna("").astype(str).str.strip().eq(student_id)
            &
            source["Type"].fillna("").astype(str).str.strip().str.casefold().eq("exam")
        ]

        for position, (_, row) in enumerate(records.iterrows()):
            assessment_id = str(row.get("Assessment_ID", "")).strip()
            item_id = assessment_id or f"exam_record_{position}"

            if tree.exists(item_id):
                item_id = f"{item_id}_{position}"

            values = [
                row.get("Institution_Name", "-"),
                row.get("Assessment_Date", ""),
                row.get("Topic", ""),
                row.get("Total_Marks", ""),
                row.get("Obtained_Marks", ""),
                row.get("Percentage", ""),
                row.get("Grade", ""),
                row.get("Performance", ""),
                row.get("Result", ""),
                row.get("Remarks", "")
            ]

            values = [
                "-" if pd.isna(value) or str(value).strip() == "" else str(value)
                for value in values
            ]

            tree.insert(
                "", "end", iid=item_id,
                values=values,
                tags=("zebra",) if position % 2 else ()
            )

    def _open_selected_exam_action(self, action):

        tree = getattr(self, "exam_results_tree", None)
        if tree is None:
            return

        selection = tree.selection()
        if not selection:
            messagebox.showwarning(
                "Select Exam Result",
                "Please select an examination result first.",
                parent=self.root
            )
            return

        assessment_id = selection[0]
        source = self.marks.copy()

        if "Assessment_ID" not in source.columns:
            messagebox.showerror(
                "Result Not Found",
                "Assessment ID column is missing.",
                parent=self.root
            )
            return

        matches = source[
            source["Assessment_ID"].fillna("").astype(str).str.strip().eq(
                str(assessment_id)
            )
        ]

        if len(matches) != 1:
            messagebox.showerror(
                "Result Not Found",
                "The selected examination record could not be uniquely identified.",
                parent=self.root
            )
            return

        record = matches.iloc[0]
        institution = str(record.get("Institution_Name", "")).strip()
        student_id = str(record.get("Student_ID", "")).strip()

        self._open_exam_results_manager(
            institution_name=institution,
            student_id=student_id,
            selected_assessment_id=assessment_id,
            initial_action=action
        )



    def _open_exam_report_card(self):
        """Generate an independent report card from Examination Center saved results."""
        import tkinter as tk
        from tkinter import ttk, messagebox, filedialog
        from pathlib import Path
        from xml.sax.saxutils import escape
        import json
        import math
        import pandas as pd

        student = getattr(self, "current_student", {}) or {}
        student_id = str(student.get("Student_ID", student.get("ID", ""))).strip()
        student_name = str(student.get("Name", student.get("Student_Name", "Student"))).strip()

        if not student_id:
            messagebox.showwarning("Report Card", "Student ID is missing.", parent=self.root)
            return

        try:
            marks = pd.read_excel(
                EXCEL_FILE,
                sheet_name="08_Marks"
            )
            self.marks = marks.copy()
        except Exception as error:
            messagebox.showerror(
                "Report Card",
                f"Latest examination records load nahi ho sake:\n{error}",
                parent=self.root
            )
            return

        marks = _filter_student360_year(marks, "Assessment_Date")

        if marks.empty or "Student_ID" not in marks.columns:
            messagebox.showinfo(
                "Report Card",
                "Examination Center ke saved results abhi available nahi hain.",
                parent=self.root
            )
            return

        if "Type" not in marks.columns or "Topic" not in marks.columns:
            messagebox.showerror(
                "Report Card",
                "Examination records ka required structure missing hai.",
                parent=self.root
            )
            return

        student_marks = marks[
            marks["Student_ID"].fillna("").astype(str).str.strip().eq(student_id)
            & marks["Type"].fillna("").astype(str).str.strip().str.casefold().eq("exam")
        ].copy()

        if student_marks.empty:
            messagebox.showinfo(
                "Report Card",
                "Is student ke Examination Center mein koi saved subject result nahi mila.",
                parent=self.root
            )
            return

        def clean(value, default=""):
            if value is None:
                return default
            try:
                if pd.isna(value):
                    return default
            except Exception:
                pass
            return str(value).strip() or default

        def safe_num(value, default=0.0):
            try:
                number = pd.to_numeric(value, errors="coerce")
                if pd.isna(number):
                    return default
                number = float(number)
                return number if math.isfinite(number) else default
            except Exception:
                return default

        exam_options = []
        assessment_groups = {}

        if "Assessment_Group_ID" not in student_marks.columns:
            student_marks["Assessment_Group_ID"] = ""

        if "Institution_Name" not in student_marks.columns:
            student_marks["Institution_Name"] = ""

        if "Assessment_Date" not in student_marks.columns:
            student_marks["Assessment_Date"] = ""

        group_values = (
            student_marks["Assessment_Group_ID"]
            .fillna("").astype(str).str.strip()
        )

        # New records: use their unique saved examination group.
        for group_id in group_values[group_values.ne("")].unique():
            group_rows = student_marks[
                group_values.eq(group_id)
            ].copy()

            first_row = group_rows.iloc[0]
            institution = clean(first_row.get("Institution_Name"), "Examination")
            assessment_date = clean(first_row.get("Assessment_Date"), "Date not set")
            key = f"GROUP::{group_id}"

            label = f"{institution} | {assessment_date} | {group_id[-8:]}"
            assessment_groups[key] = group_rows
            exam_options.append((label, key))

        # Legacy records: group by institution and assessment date.
        legacy_rows = student_marks[group_values.eq("")].copy()

        if not legacy_rows.empty:
            legacy_rows["_group_institution"] = (
                legacy_rows["Institution_Name"].fillna("").astype(str).str.strip()
            )
            legacy_rows["_group_date"] = (
                legacy_rows["Assessment_Date"].fillna("").astype(str).str.strip()
            )

            for (institution, assessment_date), group_rows in legacy_rows.groupby(
                ["_group_institution", "_group_date"],
                sort=False,
                dropna=False
            ):
                group_rows = group_rows.drop(
                    columns=["_group_institution", "_group_date"],
                    errors="ignore"
                ).copy()

                key = f"LEGACY::{institution}::{assessment_date}"
                label = (
                    f"{institution or 'Examination'} | "
                    f"{assessment_date or 'Date not set'} | Legacy"
                )
                assessment_groups[key] = group_rows
                exam_options.append((label, key))

        if not exam_options:
            messagebox.showinfo(
                "Report Card",
                "Koi valid examination group available nahi hai.",
                parent=self.root
            )
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("Independent Examination Report Card")
        dialog.geometry("660x500")
        dialog.minsize(620, 460)
        dialog.transient(self.root)

        container = ttk.Frame(dialog, padding=18)
        container.pack(fill="both", expand=True)

        ttk.Label(
            container,
            text="EXAMINATION REPORT CARD",
            font=("Segoe UI", 16, "bold")
        ).pack(anchor="w", pady=(0, 14))

        ttk.Label(container, text=f"Student: {student_name}  |  ID: {student_id}").pack(anchor="w", pady=4)

        report_photo_dir = Path(__file__).resolve().parents[2] / "data" / "report_card_photos"
        safe_student_photo_id = "".join(
            ch for ch in student_id if ch.isalnum() or ch in ("-", "_")
        ) or "student"
        report_photo_path = report_photo_dir / f"{safe_student_photo_id}.jpg"
        photo_status_var = tk.StringVar(
            value="Passport photo saved for this student."
            if report_photo_path.is_file()
            else "No passport photo selected yet."
        )

        def browse_report_photo():
            selected = filedialog.askopenfilename(
                parent=dialog,
                title="Select Student Passport Photo",
                filetypes=[
                    ("Image files", "*.png *.jpg *.jpeg *.bmp *.webp"),
                    ("All files", "*.*")
                ]
            )
            if not selected:
                return
            try:
                from PIL import Image
                report_photo_dir.mkdir(parents=True, exist_ok=True)
                with Image.open(selected) as source_image:
                    source_image.convert("RGB").save(
                        report_photo_path, "JPEG", quality=95
                    )
                photo_status_var.set("Passport photo saved for this student.")
                messagebox.showinfo(
                    "Student Photo",
                    "Passport photo saved successfully for this student.",
                    parent=dialog
                )
            except Exception as exc:
                messagebox.showerror(
                    "Student Photo",
                    f"Photo save nahi ho saki:\n{exc}",
                    parent=dialog
                )

        photo_frame = ttk.Frame(container)
        photo_frame.pack(fill="x", pady=(8, 4))
        ttk.Button(
            photo_frame, text="Browse Passport Photo",
            command=browse_report_photo
        ).pack(side="left")
        ttk.Label(
            photo_frame, textvariable=photo_status_var
        ).pack(side="left", padx=10)

        ttk.Label(container, text="Select examination:").pack(anchor="w", pady=(14, 4))

        exam_var = tk.StringVar(value=exam_options[0][0])
        exam_box = ttk.Combobox(
            container,
            textvariable=exam_var,
            values=[item[0] for item in exam_options],
            state="readonly",
            width=65
        )
        exam_box.pack(fill="x", pady=4)

        ttk.Label(container, text="Teacher remarks:").pack(anchor="w", pady=(14, 4))
        remarks_box = tk.Text(container, height=4, wrap="word")
        remarks_box.pack(fill="x", pady=3)

        branding_file = Path(__file__).resolve().parents[2] / "data" / "exam_report_card_branding.json"

        def load_branding():
            try:
                if branding_file.exists():
                    data = json.loads(branding_file.read_text(encoding="utf-8"))
                    if isinstance(data, dict):
                        return data
            except Exception:
                pass
            return {"institute_name": "", "logo_1": "", "logo_2": ""}

        def configure_branding():
            current = load_branding()
            brand = tk.Toplevel(dialog)
            brand.title("Institute Branding")
            brand.geometry("650x260")
            brand.transient(dialog)

            frame = ttk.Frame(brand, padding=14)
            frame.pack(fill="both", expand=True)

            ttk.Label(frame, text="Institute name:").grid(row=0, column=0, sticky="w", pady=6)
            name_var = tk.StringVar(value=clean(current.get("institute_name")))
            ttk.Entry(frame, textvariable=name_var, width=48).grid(row=0, column=1, sticky="ew", pady=6)

            logo_vars = [
                tk.StringVar(value=clean(current.get("logo_1"))),
                tk.StringVar(value=clean(current.get("logo_2")))
            ]

            def browse_logo(index):
                selected = filedialog.askopenfilename(
                    parent=brand,
                    title="Select institute logo",
                    filetypes=[("Image files", "*.png *.jpg *.jpeg *.bmp"), ("All files", "*.*")]
                )
                if selected:
                    logo_vars[index].set(selected)

            logo_labels = [
                "Logo 1 (Right Side):",
                "Logo 2 (Left Side):"
            ]
            for index in range(2):
                ttk.Label(frame, text=logo_labels[index]).grid(row=index + 1, column=0, sticky="w", pady=6)
                ttk.Entry(frame, textvariable=logo_vars[index], width=38).grid(row=index + 1, column=1, sticky="ew", pady=6)
                ttk.Button(frame, text="Browse", command=lambda i=index: browse_logo(i)).grid(row=index + 1, column=2, padx=5)

            def save_branding():
                data = {
                    "institute_name": name_var.get().strip(),
                    "logo_1": logo_vars[0].get().strip(),
                    "logo_2": logo_vars[1].get().strip()
                }
                try:
                    branding_file.parent.mkdir(parents=True, exist_ok=True)
                    temp = branding_file.with_suffix(".tmp")
                    temp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
                    temp.replace(branding_file)
                    messagebox.showinfo("Branding", "Institute branding saved.", parent=brand)
                    brand.destroy()
                except Exception as exc:
                    messagebox.showerror("Branding", f"Could not save branding:\n{exc}", parent=brand)

            ttk.Button(frame, text="Save Branding", command=save_branding).grid(row=3, column=1, sticky="e", pady=12)
            frame.columnconfigure(1, weight=1)

        def generate_pdf():
            selected_label = exam_var.get()
            selected_pair = next((item for item in exam_options if item[0] == selected_label), None)
            if not selected_pair:
                messagebox.showwarning("Report Card", "Please select an examination.", parent=dialog)
                return

            assessment_key = selected_pair[1]
            selected_rows = assessment_groups.get(assessment_key)

            if selected_rows is None or selected_rows.empty:
                messagebox.showerror(
                    "Report Card",
                    "Selected examination ke saved records nahi mile.",
                    parent=dialog
                )
                return

            selected_rows = selected_rows.copy()
            first_row = selected_rows.iloc[0]

            exam_id = clean(
                first_row.get("Assessment_Group_ID"),
                assessment_key
            )
            exam = {
                "Title": clean(
                    first_row.get("Institution_Name"),
                    "Examination"
                ),
                "Exam_Date": clean(
                    first_row.get("Assessment_Date"),
                    "?"
                ),
                "Exam_ID": exam_id
            }

            if "Topic" not in selected_rows.columns:
                messagebox.showerror("Report Card", "Subject/Topic column missing hai.", parent=dialog)
                return

            normalized = selected_rows["Topic"].fillna("").astype(str).str.strip().str.casefold()
            if normalized.eq("").any():
                messagebox.showerror("Report Card", "Kisi saved subject ka naam blank hai. Pehle record correct karein.", parent=dialog)
                return
            if normalized.duplicated().any():
                messagebox.showerror("Report Card", "Is exam mein duplicate subject records milay hain. Report Card generate nahi kiya gaya.", parent=dialog)
                return

            actual_subjects = int(normalized.nunique())
            if actual_subjects < 1:
                messagebox.showwarning(
                    "Report Card",
                    "Is examination mein koi subject result available nahi hai.",
                    parent=dialog
                )
                return

            table_rows = []
            chart_labels = []
            chart_values = []
            total_marks = 0.0
            obtained_marks = 0.0

            for _, row in selected_rows.iterrows():
                subject = clean(row.get("Topic"), "Subject")
                subject_total = safe_num(row.get("Total_Marks"))
                subject_obtained = safe_num(row.get("Obtained_Marks"))

                if subject_total <= 0 or subject_obtained < 0 or subject_obtained > subject_total:
                    messagebox.showerror(
                        "Invalid Marks",
                        f"{subject}: marks values invalid hain. Report Card generate nahi kiya gaya.",
                        parent=dialog
                    )
                    return

                subject_pct = (subject_obtained / subject_total) * 100
                subject_grade = clean(row.get("Grade"))
                if not subject_grade:
                    try:
                        subject_grade = str(self._calculate_assessment_grade(subject_pct))
                    except Exception:
                        subject_grade = "N/A"

                subject_result = clean(
                    row.get("Result"),
                    "PASS" if subject_pct >= 50 else "FAIL"
                )
                subject_performance = clean(row.get("Performance"), "Not recorded")

                table_rows.append((
                    subject, subject_total, subject_obtained,
                    subject_pct, subject_grade,
                    subject_performance, subject_result
                ))
                chart_labels.append(subject[:20])
                chart_values.append(subject_pct)
                total_marks += subject_total
                obtained_marks += subject_obtained

            if total_marks <= 0:
                messagebox.showerror("Report Card", "Total marks zero hain.", parent=dialog)
                return

            overall_pct = obtained_marks / total_marks * 100
            overall_result = "PASS" if overall_pct >= 50 else "FAIL"
            try:
                overall_grade = str(self._calculate_assessment_grade(overall_pct))
            except Exception:
                overall_grade = "N/A"

            attendance_text = "No attendance records available for this student."
            attendance = getattr(self, "attendance", pd.DataFrame()).copy()
            if not attendance.empty and {"Student_ID", "Status"}.issubset(attendance.columns):
                attendance_rows = attendance[
                    attendance["Student_ID"].fillna("").astype(str).str.strip().eq(student_id)
                ]
                statuses = attendance_rows["Status"].fillna("").astype(str).str.strip().str.upper()
                present = int(statuses.eq("PRESENT").sum())
                absent = int(statuses.eq("ABSENT").sum())
                late = int(statuses.eq("LATE").sum())
                on_leave = int(statuses.eq("LEAVE").sum())
                total = present + absent + late + on_leave
                if total > 0:
                    rate = (present + late) / total * 100
                    attendance_text = (
                        f"Present {present} | Absent {absent} | Late {late} | "
                        f"Leave {on_leave} | Attendance Rate {rate:.1f}%"
                    )

            output_path = filedialog.asksaveasfilename(
                parent=dialog,
                title="Save Examination Report Card",
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")],
                initialfile=f"Report_Card_{student_id}_{exam_id}.pdf"
            )
            if not output_path:
                return

            try:
                from reportlab.lib import colors
                from reportlab.lib.enums import TA_CENTER, TA_LEFT
                from reportlab.lib.pagesizes import A4
                from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                from reportlab.lib.units import mm
                from reportlab.platypus import (
                    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
                    Image as ReportLabImage, HRFlowable, Flowable
                )

                def safe_text(value):
                    return escape(clean(value, "Not recorded"))

                branding = load_branding()
                styles = getSampleStyleSheet()
                styles.add(ParagraphStyle(
                    name="MarkTitle", parent=styles["Title"],
                    alignment=TA_CENTER, fontName="Helvetica-Bold", fontSize=17, leading=21, spaceAfter=5, textColor=colors.white
                ))
                styles.add(ParagraphStyle(
                    name="MarkSmall", parent=styles["Normal"],
                    fontSize=8, leading=11
                ))
                styles.add(ParagraphStyle(
                    name="MarkSection", parent=styles["Heading2"],
                    fontSize=11, leading=14, spaceBefore=9, spaceAfter=5
                ))

                doc = SimpleDocTemplate(
                    output_path, pagesize=A4,
                    rightMargin=16 * mm, leftMargin=16 * mm,
                    topMargin=13 * mm, bottomMargin=14 * mm
                )
                story = []

                # Professional certificate-style header
                institute_name = clean(branding.get("institute_name"), "ClassIQ AI")

                class ArchedInstituteName(Flowable):
                    def __init__(self, text):
                        super().__init__()
                        self.text = text
                        self.width = 106 * mm
                        self.height = 34 * mm

                    def wrap(self, available_width, available_height):
                        return self.width, self.height

                    def draw(self):
                        if not self.text:
                            return

                        canvas = self.canv
                        navy = colors.HexColor("#17365D")
                        font_name = "Helvetica-Bold"
                        font_size = 17

                        from reportlab.pdfbase.pdfmetrics import stringWidth
                        max_width = self.width - 12 * mm
                        text_width = stringWidth(
                            self.text, font_name, font_size
                        )
                        if text_width > max_width:
                            font_size *= max_width / text_width

                        canvas.saveState()
                        canvas.setFillColor(navy)
                        canvas.setFont(font_name, font_size)
                        canvas.drawCentredString(
                            self.width / 2, 19 * mm, self.text
                        )

                        canvas.setStrokeColor(navy)
                        canvas.setLineWidth(1.5)
                        canvas.line(
                            18 * mm, 12 * mm,
                            self.width - 18 * mm, 12 * mm
                        )
                        canvas.restoreState()

                def make_header_logo(key):
                    logo_path = clean(branding.get(key))
                    if logo_path and Path(logo_path).is_file():
                        try:
                            logo_size = 30
                            return ReportLabImage(
                                logo_path,
                                width=logo_size * mm,
                                height=logo_size * mm,
                                kind="proportional"
                            )
                        except Exception:
                            pass
                    return Paragraph("", styles["Normal"])

                # Dedicated passport photo; separate from face-attendance photos.
                photo_path = report_photo_path
                if photo_path.is_file():
                    try:
                        photo_cell = ReportLabImage(
                            str(photo_path),
                            width=22 * mm,
                            height=28 * mm,
                            kind="proportional"
                        )
                    except Exception:
                        photo_cell = Paragraph(
                            "<b>PHOTO</b>", styles["MarkSmall"]
                        )
                else:
                    photo_cell = Paragraph(
                        "<b>PHOTO NOT AVAILABLE</b>",
                        styles["MarkSmall"]
                    )

                photo_frame = Table(
                    [[photo_cell]],
                    colWidths=[27 * mm],
                    rowHeights=[33 * mm]
                )
                photo_frame.setStyle(TableStyle([
                    ("BOX", (0, 0), (-1, -1), 1.1, colors.HexColor("#17365D")),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 2),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 2),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2)
                ]))

                right_header = Table(
                    [[make_header_logo("logo_1")]],
                    colWidths=[36 * mm],
                    rowHeights=[58 * mm]
                )
                right_header.setStyle(TableStyle([
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 1),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 1),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0)
                ]))

                header_data = [[
                    make_header_logo("logo_2"),
                    ArchedInstituteName(institute_name),
                    right_header
                ]]
                header_table = Table(
                    header_data,
                    colWidths=[36 * mm, 106 * mm, 36 * mm],
                    rowHeights=[58 * mm]
                )
                header_table.setStyle(TableStyle([
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 1),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 1),
                    ("TOPPADDING", (0, 0), (-1, -1), 1),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 1)
                ]))
                story.append(header_table)
                report_heading = Table(
                    [[Paragraph(
                        '<font color="#FFFFFF"><b>EXAMINATION REPORT CARD</b></font>',
                        styles["MarkTitle"]
                    )]],
                    colWidths=[178 * mm]
                )
                report_heading.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#17365D")),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 9),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4)
                ]))
                story.append(report_heading)
                story.append(HRFlowable(
                    width="100%", thickness=1.3,
                    color=colors.HexColor("#17365D")
                ))
                story.append(Spacer(1, 5 * mm))


                exam_title = clean(exam.get("Title"), exam_id)
                exam_date = clean(exam.get("Exam_Date"), "Not recorded")
                course = clean(student.get("Course", student.get("Class", "")), "Not recorded")
                batch = clean(student.get("Batch", ""), "Not recorded")
                section = clean(student.get("Section", ""), "Not recorded")

                # Clean two-pair student information grid.
                info_data = [
                    [Paragraph("<b>Student Name</b>", styles["Normal"]),
                     Paragraph(safe_text(student_name), styles["Normal"]),
                     Paragraph("<b>Student ID</b>", styles["Normal"]),
                     Paragraph(safe_text(student_id), styles["Normal"])],
                    [Paragraph("<b>Course</b>", styles["Normal"]),
                     Paragraph(safe_text(course), styles["Normal"]),
                     Paragraph("<b>Batch</b>", styles["Normal"]),
                     Paragraph(safe_text(batch), styles["Normal"])],
                    [Paragraph("<b>Section</b>", styles["Normal"]),
                     Paragraph(safe_text(section), styles["Normal"]),
                     Paragraph("<b>Exam Date</b>", styles["Normal"]),
                     Paragraph(safe_text(exam_date), styles["Normal"])],
                    [Paragraph("<b>Exam Title</b>", styles["Normal"]),
                     Paragraph(safe_text(exam_title), styles["Normal"]),
                     Paragraph("<b>Exam ID</b>", styles["Normal"]),
                     Paragraph(safe_text(exam_id), styles["Normal"])]
                ]
                info_table = Table(
                    info_data,
                    colWidths=[22 * mm, 48 * mm, 22 * mm, 48 * mm],
                    rowHeights=[11 * mm, 11 * mm, 11 * mm, 12 * mm]
                )
                info_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF0F6")),
                    ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#EAF0F6")),
                    ("GRID", (0, 0), (-1, -1), 0.55, colors.HexColor("#AAB7C4")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5)
                ]))
                student_info_panel = Table(
                    [[info_table, photo_frame]],
                    colWidths=[145 * mm, 33 * mm]
                )
                student_info_panel.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (1, 0), (1, 0), "CENTER"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 1),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 1),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2)
                ]))
                story.append(student_info_panel)
                story.append(Paragraph("Subject-wise Performance", styles["MarkSection"]))

                subject_data = [[
                    "Subject", "Total", "Obtained", "Percentage",
                    "Grade", "Performance", "Result"
                ]]
                for (
                    subject, subject_total, subject_obtained,
                    subject_pct, subject_grade,
                    subject_performance, subject_result
                ) in table_rows:
                    subject_data.append([
                        Paragraph(safe_text(subject), styles["MarkSmall"]),
                        f"{subject_total:g}", f"{subject_obtained:g}",
                        f"{subject_pct:.1f}%", safe_text(subject_grade),
                        Paragraph(safe_text(subject_performance), styles["MarkSmall"]),
                        safe_text(subject_result)
                    ])

                subject_table = Table(
                    subject_data,
                    colWidths=[43 * mm, 22 * mm, 22 * mm, 22 * mm,
                               17 * mm, 28 * mm, 18 * mm],
                    repeatRows=1
                )
                subject_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#263B53")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#AAB7C4")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F3F6F9")]),
                    ("ALIGN", (1, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6)
                ]))
                story.append(subject_table)

                story.append(Paragraph("Overall Result", styles["MarkSection"]))
                overall_data = [
                    ["Total Marks", "Obtained Marks", "Percentage", "Grade", "Result"],
                    [f"{total_marks:g}", f"{obtained_marks:g}", f"{overall_pct:.1f}%", overall_grade, overall_result]
                ]
                overall_table = Table(overall_data, colWidths=[35 * mm, 35 * mm, 35 * mm, 30 * mm, 30 * mm])
                overall_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EAF0F6")),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#AAB7C4")),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 7),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 7)
                ]))
                story.append(overall_table)
                story.append(Paragraph(f"<b>Attendance:</b> {safe_text(attendance_text)}", styles["Normal"]))

                chart_file = None
                try:
                    import matplotlib
                    matplotlib.use("Agg")
                    import matplotlib.pyplot as plt
                    fig, ax = plt.subplots(figsize=(8, 3))
                    ax.bar(chart_labels, chart_values)
                    ax.set_ylabel("Percentage")
                    ax.set_ylim(0, max(110, max(chart_values, default=0) + 10))
                    ax.set_title("Subject Performance")
                    ax.tick_params(axis="x", labelrotation=25, labelsize=8)
                    fig.tight_layout()
                    fd, chart_file = tempfile.mkstemp(suffix=".png")
                    os.close(fd)
                    fig.savefig(chart_file, dpi=140)
                    plt.close(fig)
                    story.append(Paragraph("Performance Chart", styles["MarkSection"]))
                    story.append(ReportLabImage(chart_file, width=165 * mm, height=62 * mm))
                except Exception:
                    pass

                remarks = remarks_box.get("1.0", "end").strip()
                story.append(Paragraph("Teacher Remarks", styles["MarkSection"]))
                story.append(Paragraph(safe_text(remarks or "No remarks provided."), styles["Normal"]))
                story.append(Spacer(1, 15 * mm))

                signature = Table(
                    [["", ""], ["____________________________", "____________________________"],
                     ["Teacher Signature", "Date"]],
                    colWidths=[85 * mm, 85 * mm]
                )
                signature.setStyle(TableStyle([
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("FONTNAME", (0, 2), (-1, 2), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 2), (-1, 2), 8),
                    ("TOPPADDING", (0, 1), (-1, 1), 3)
                ]))
                story.append(signature)

                doc.build(story)
                if chart_file:
                    try:
                        Path(chart_file).unlink(missing_ok=True)
                    except Exception:
                        pass

                messagebox.showinfo("Report Card", f"Professional Report Card successfully saved:\n{output_path}", parent=dialog)

            except Exception as exc:
                messagebox.showerror("Report Card PDF", f"PDF generate nahi ho saka:\n{exc}", parent=dialog)

        buttons = ttk.Frame(container)
        buttons.pack(fill="x", pady=(16, 0))
        ttk.Button(buttons, text="Configure Institute Branding", command=configure_branding).pack(side="left")
        ttk.Button(buttons, text="Generate PDF Marksheet", command=generate_pdf).pack(side="right")


    def _populate_exams(self):

        if not hasattr(self, "exams_tree"):
            return

        for item in self.exams_tree.get_children():
            self.exams_tree.delete(item)

        if self.exams.empty:
            return

        exams_df = self._filter_by_selected_month(
            self.exams,
            "Exam_Date"
        )

        for _, row in exams_df.iterrows():

            self.exams_tree.insert(
                "",
                "end",
                values=(
                    row.get("Exam_ID", ""),
                    row.get("Title", ""),
                    row.get("Total_Marks", ""),
                    row.get("Exam_Date", "")
                )
            )


    # --------------------------------------------------------
    # CARD
    # --------------------------------------------------------

    def _card(self, parent):

        return tk.Frame(
            parent,
            bg="white",
            highlightbackground="#dbe2ea",
            highlightthickness=1
        )

    # --------------------------------------------------------
    # STUDENT INFORMATION
    # --------------------------------------------------------

    def _build_info_card(self):

        card = self._card(
            self.content
        )

        card.pack(
            fill="x",
            pady=(0, 12)
        )

        tk.Label(
            card,
            text="STUDENT INFORMATION",
            bg="white",
            fg="#172554",
            font=("Segoe UI", 11, "bold")
        ).grid(
            row=0,
            column=0,
            columnspan=6,
            sticky="w",
            padx=18,
            pady=(13, 8)
        )

        self.info_labels = {}

        # ----------------------------------------------------
        # Profile Photo
        # ----------------------------------------------------

        photo_frame = tk.Frame(
            card,
            bg="#f8fafc",
            highlightbackground="#dbe2ea",
            highlightthickness=1,
            width=130,
            height=155
        )

        photo_frame.grid(
            row=1,
            column=6,
            columnspan=2,
            rowspan=4,
            padx=(8, 18),
            pady=(4, 8),
            sticky="nsew"
        )

        photo_frame.grid_propagate(
            False
        )

        tk.Label(
            photo_frame,
            text="PROFILE PHOTO",
            bg="#f8fafc",
            fg="#64748b",
            font=("Segoe UI", 8, "bold")
        ).pack(
            pady=(8, 5)
        )

        self.profile_photo_label = tk.Label(
            photo_frame,
            text="NO PHOTO",
            bg="#e2e8f0",
            fg="#64748b",
            font=("Segoe UI", 9, "bold"),
            width=16,
            height=6
        )

        self.profile_photo_label.pack(
            padx=8,
            pady=(0, 8)
        )

        fields = [
            "Student ID",
            "Name",
            "Father / Guardian",
            "Course",
            "Batch",
            "Section",
            "Joining Date",
            "Face Registered",
            "Active"
        ]

        column_map = {
            "Student ID": "Student_ID",
            "Name": "Name",
            "Father / Guardian": "Father_Guardian",
            "Course": "Course",
            "Batch": "Batch",
            "Section": "Section",
            "Joining Date": "Joining_Date",
            "Face Registered": "Face_Registered",
            "Active": "Active"
        }

        for index, field in enumerate(fields):

            row = 1 + index // 3
            col = (index % 3) * 2

            tk.Label(
                card,
                text=field,
                bg="white",
                fg="#64748b",
                font=("Segoe UI", 8, "bold")
            ).grid(
                row=row,
                column=col,
                sticky="w",
                padx=(18, 6),
                pady=6
            )

            value = tk.Label(
                card,
                text="-",
                bg="white",
                fg="#172033",
                font=("Segoe UI", 9, "bold")
            )

            value.grid(
                row=row,
                column=col + 1,
                sticky="w",
                padx=(0, 18),
                pady=6
            )

            self.info_labels[field] = value

        for col in range(8):

            card.grid_columnconfigure(
                col,
                weight=1
            )

    # --------------------------------------------------------
    # PROFILE PHOTO
    # --------------------------------------------------------

    def _update_profile_photo(self, student_id):
        if not hasattr(self, "profile_photo_label"):
            return


        photo_path = (
            FACES_DIR
            / f"{student_id}.jpg"
        )

        if photo_path.exists():

            try:

                image = Image.open(
                    photo_path
                ).convert(
                    "RGB"
                )

                width, height = image.size

                crop_width = int(
                    width * 0.62
                )

                crop_height = int(
                    height * 0.78
                )

                left = (
                    width - crop_width
                ) // 2

                top = int(
                    (height - crop_height)
                    * 0.38
                )

                image = image.crop(
                    (
                        left,
                        top,
                        left + crop_width,
                        top + crop_height
                    )
                )

                image = image.resize(
                    (110, 125),
                    Image.Resampling.LANCZOS
                )

                self.profile_photo = ImageTk.PhotoImage(
                    image
                )

                self.profile_photo_label.configure(
                    image=self.profile_photo,
                    text="",
                    width=110,
                    height=125
                )

            except Exception:

                self.profile_photo = None

                self.profile_photo_label.configure(
                    image="",
                    text="PHOTO ERROR"
                )

        else:

            self.profile_photo = None

            self.profile_photo_label.configure(
                image="",
                text="NO PHOTO"
            )

    # --------------------------------------------------------
    # KPI CARDS
    # --------------------------------------------------------
            
    def _build_kpis(self):

        frame = tk.Frame(
            self.content,
            bg="#f4f6f8"
        )

        frame.pack(
            fill="x",
            pady=(0, 12)
        )

        self.kpi_values = {}

        kpis = [
            ("ATTENDANCE", "0%", "#2563eb"),
            ("ASSESSMENTS", "0", "#7c3aed"),
            ("AVG PERFORMANCE", "0%", "#059669"),
            ("OVERALL GRADE", "-", "#d97706")
        ]

        for title, value, accent in kpis:

            card = tk.Frame(
                frame,
                bg="white",
                highlightbackground="#dbe2ea",
                highlightthickness=1
            )

            card.pack(
                side="left",
                fill="both",
                expand=True,
                padx=5
            )

            tk.Frame(
                card,
                bg=accent,
                width=5
            ).pack(
                side="left",
                fill="y"
            )

            body = tk.Frame(
                card,
                bg="white"
            )

            body.pack(
                fill="both",
                expand=True,
                padx=14,
                pady=10
            )

            tk.Label(
                body,
                text=title,
                bg="white",
                fg="#64748b",
                font=("Segoe UI", 8, "bold")
            ).pack(
                anchor="w"
            )

            value_label = tk.Label(
                body,
                text=value,
                bg="white",
                fg="#172033",
                font=("Segoe UI", 17, "bold")
            )

            value_label.pack(
                anchor="w",
                pady=(3, 0)
            )

            self.kpi_values[title] = value_label

        progress_frame = tk.Frame(
            self.content,
            bg="white",
            highlightbackground="#dbe2ea",
            highlightthickness=1
        )

        progress_frame.pack(
            fill="x",
            pady=(0, 12),
            padx=5
        )

        progress_header = tk.Frame(
            progress_frame,
            bg="white"
        )

        progress_header.pack(
            fill="x",
            padx=14,
            pady=(10, 5)
        )

        tk.Label(
            progress_header,
            text="ATTENDANCE PROGRESS",
            bg="white",
            fg="#334155",
            font=("Segoe UI", 9, "bold")
        ).pack(
            side="left"
        )

        self.attendance_progress_label = tk.Label(
            progress_header,
            text="0.0%",
            bg="white",
            fg="#2563eb",
            font=("Segoe UI", 9, "bold")
        )

        self.attendance_progress_label.pack(
            side="right"
        )

        self.attendance_progress_var = tk.DoubleVar(
            value=0
        )

        progress_bar = ttk.Progressbar(
            progress_frame,
            orient="horizontal",
            mode="determinate",
            maximum=100,
            variable=self.attendance_progress_var
        )

        progress_bar.pack(
            fill="x",
            padx=14,
            pady=(2, 12)
        )

    # --------------------------------------------------------
    # AI PERFORMANCE SUMMARY
    # ----------------------------------------------------

    # --------------------------------------------------------
    # AI PERFORMANCE SUMMARY

    def _build_ai_summary(self):

        card = self._card(
            self.content
        )

        card.pack(
            fill="x",
            pady=(0, 12)
        )

        self._section_title(
            card,
            "AI PERFORMANCE SUMMARY"
        )   
        body = tk.Frame(
            card,
            bg="white"
        )

        body.pack(
            fill="x",
            padx=16,
            pady=(0, 14)
        )

        self.ai_summary_label = tk.Label(
            body,
            text="Load a student profile to generate performance insights.",
            bg="white",
            fg="#172033",
            font=("Segoe UI", 10),
            justify="left",
            anchor="w",
            wraplength=1080
        )

        self.ai_summary_label.pack(
            fill="x",
            pady=(0, 10)
        )

        self.ai_recommendation_label = tk.Label(
            body,
            text="",
            bg="#f8fafc",
            fg="#334155",
            font=("Segoe UI", 9),
            justify="left",
            anchor="w",
            wraplength=1040,
            padx=14,
            pady=10
        )

        self.ai_recommendation_label.pack(
            fill="x"
        )

    # --------------------------------------------------------
    # SECTION TITLE
    # --------------------------------------------------------

    def _section_title(
        self,
        parent,
        title
    ):

        tk.Label(
            parent,
            text=title,
            bg="white",
            fg="#172554",
            font=("Segoe UI", 11, "bold")
        ).pack(
            anchor="w",
            padx=16,
            pady=(12, 8)
        )

    # --------------------------------------------------------
    # ATTENDANCE TABLE
    # --------------------------------------------------------

    def _build_performance_chart(self):

        card = self._card(
            self.content
        )

        card.pack(
            fill="x",
            pady=(0, 12)
        )

        tk.Label(
            card,
            text="PERFORMANCE OVERVIEW",
            bg="white",
            fg="#172554",
            font=("Segoe UI", 11, "bold")
        ).pack(
            anchor="w",
            padx=18,
            pady=(13, 2)
        )

        tk.Label(
            card,
            text="Student performance based on recorded assessment results",
            bg="white",
            fg="#64748b",
            font=("Segoe UI", 8)
        ).pack(
            anchor="w",
            padx=18,
            pady=(0, 8)
        )

        self.performance_chart_frame = tk.Frame(
            card,
            bg="white",
            height=340
        )

        self.performance_chart_frame.pack(
            fill="x",
            padx=12,
            pady=(0, 12)
        )

        self.performance_chart_frame.pack_propagate(
            False
        )

        self.performance_chart_card = card

        self._refresh_performance_chart()


    def _refresh_performance_chart(self):

        if not hasattr(
            self,
            "performance_chart_frame"
        ):
            return

        for widget in self.performance_chart_frame.winfo_children():
            widget.destroy()

        marks = getattr(
            self,
            "current_marks",
            pd.DataFrame()
        )

        if marks is None or marks.empty:

            label = tk.Label(
                self.performance_chart_frame,
                text="No performance data available for this student.",
                font=("Segoe UI", 10),
                fg="#64748b",
                bg="white"
            )

            label.pack(
                pady=120
            )

            return

        data = marks.copy()

        data["Percentage"] = pd.to_numeric(
            data["Percentage"],
            errors="coerce"
        )

        data = data.dropna(
            subset=["Percentage"]
        )

        if data.empty:

            label = tk.Label(
                self.performance_chart_frame,
                text="No valid performance data available.",
                font=("Segoe UI", 10),
                fg="#64748b",
                bg="white"
            )

            label.pack(
                pady=120
            )

            return

        data["Type"] = (
            data["Type"]
            .astype(str)
            .str.strip()
            .str.title()
        )

        category_order = [
            "Assignment",
            "Quiz",
            "Test",
            "Presentation",
            "Exam"
        ]

        values = []

        for category in category_order:

            rows = data[
                data["Type"] == category
            ]

            if not rows.empty:

                values.append(
                    (
                        category,
                        float(
                            rows["Percentage"].mean()
                        )
                    )
                )

        known_types = {
            item[0]
            for item in values
        }

        for category in sorted(
            data["Type"].dropna().unique()
        ):

            if category not in known_types:

                rows = data[
                    data["Type"] == category
                ]

                if not rows.empty:

                    values.append(
                        (
                            category,
                            float(
                                rows["Percentage"].mean()
                            )
                        )
                    )

        if not values:

            label = tk.Label(
                self.performance_chart_frame,
                text="No categorized performance data available.",
                font=("Segoe UI", 10),
                fg="#64748b",
                bg="white"
            )

            label.pack(
                pady=120
            )

            return

        categories = [
            item[0]
            for item in values
        ]

        percentages = [
            max(
                0,
                min(
                    100,
                    item[1]
                )
            )
            for item in values
        ]

        figure = plt.Figure(
            figsize=(9.0, 3.4),
            dpi=100,
            facecolor="white"
        )

        axis = figure.add_subplot(111)

        axis.set_facecolor(
            "white"
        )

        chart_colors = [
            "#2563EB",
            "#7C3AED",
            "#0891B2",
            "#059669",
            "#D97706",
            "#DC2626",
            "#DB2777",
            "#0F766E"
        ]

        bars = axis.bar(
            categories,
            percentages,
            color=[
                chart_colors[i % len(chart_colors)]
                for i in range(len(categories))
            ],
            width=0.58,
            edgecolor="none"
        )

        axis.set_ylim(
            0,
            100
        )

        axis.set_ylabel(
            "Percentage",
            color="#475569",
            fontsize=9
        )

        axis.set_title(
            "Student Performance by Assessment Type",
            color="#172033",
            fontsize=12,
            fontweight="bold",
            pad=10
        )

        axis.tick_params(
            axis="x",
            colors="#475569",
            labelsize=8,
            length=0
        )

        axis.tick_params(
            axis="y",
            colors="#64748b",
            labelsize=8,
            length=0
        )

        axis.grid(
            axis="y",
            linestyle="--",
            linewidth=0.6,
            alpha=0.25,
            color="#94A3B8"
        )

        axis.set_axisbelow(
            True
        )

        for spine in axis.spines.values():
            spine.set_visible(False)

        for bar, value in zip(
            bars,
            percentages
        ):

            axis.text(
                bar.get_x()
                + bar.get_width() / 2,
                value + 2,
                f"{value:.1f}%",
                ha="center",
                va="bottom",
                color="#172033",
                fontsize=8,
                fontweight="bold"
            )

        figure.tight_layout(
            pad=1.2
        )

        canvas = FigureCanvasTkAgg(
            figure,
            master=self.performance_chart_frame
        )

        canvas.draw()

        canvas.get_tk_widget().pack(
            fill="both",
            expand=True
        )

        self.performance_chart_figure = figure
        self.performance_chart_canvas = canvas


    def _build_attendance_table(self):

        card = self._card(
            self.content
        )

        card.pack(
            fill="both",
            expand=True,
            pady=(0, 12)
        )

        self._section_title(
            card,
            "ATTENDANCE DETAILS"
        )

        attendance_actions = tk.Frame(
            card,
            bg="white"
        )
        attendance_actions.pack(
            fill="x",
            padx=16,
            pady=(8, 10)
        )

        attendance_buttons = [
            ("Add Attendance", self._add_attendance_record, "#15803d"),
            ("Edit Selected", self._edit_attendance_record, "#2563eb"),
            ("Delete Selected", self._delete_attendance_record, "#dc2626"),
            ("Save", self._save_attendance_sheet, "#0f766e"),
            ("Export PDF", self._export_attendance_pdf, "#7c3aed"),
            ("Forward", self._forward_attendance_report, "#475569"),
        ]

        for button_text, button_command, button_color in attendance_buttons:
            tk.Button(
                attendance_actions,
                text=button_text,
                command=button_command,
                bg=button_color,
                fg="white",
                activeforeground="white",
                relief="flat",
                cursor="hand2",
                padx=10,
                pady=7,
                font=("Segoe UI", 9, "bold")
            ).pack(
                side="left",
                padx=(0, 7)
            )

        table_frame = tk.Frame(
            card,
            bg="white"
        )

        table_frame.pack(
            fill="both",
            expand=True,
            padx=16,
            pady=(0, 12)
        )

        columns = (
            "Date",
            "Day",
            "Status",
            "Time",
            "Verification",
            "Remarks"
        )

        self.attendance_tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings"
        )

        widths = {
            "Date": 120,
            "Day": 110,
            "Status": 120,
            "Time": 120,
            "Verification": 160,
            "Remarks": 300
        }

        for col in columns:

            self.attendance_tree.heading(
                col,
                text=col
            )

            self.attendance_tree.column(
                col,
                width=widths[col],
                anchor="center"
            )

        self.attendance_tree.column(
            "Remarks",
            anchor="w"
        )

        scrollbar = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.attendance_tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            table_frame,
            orient="horizontal",
            command=self.attendance_tree.xview
        )

        self.attendance_tree.configure(
            yscrollcommand=scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        self.attendance_tree.pack(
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

        self.attendance_tree.tag_configure(
            "zebra",
            background="#f8fafc"
        )

        self.attendance_tree.tag_configure(
            "present",
            foreground="#15803d",
            background="#f0fdf4"
        )

        self.attendance_tree.tag_configure(
            "absent",
            foreground="#dc2626",
            background="#fef2f2"
        )


    # --------------------------------------------------------
    # ATTENDANCE CRUD AND REPORT ACTIONS
    # --------------------------------------------------------

    def _attendance_selected_index(self):
        """Return the selected Attendance dataframe index safely."""
        selected = self.attendance_tree.selection()

        if not selected:
            messagebox.showwarning(
                "Select Attendance",
                "Please select an attendance record first.",
                parent=self.root
            )
            return None

        item_id = selected[0]

        if not item_id.startswith("att_"):
            messagebox.showerror(
                "Attendance",
                "The selected row does not have a valid record ID.",
                parent=self.root
            )
            return None

        try:
            index = int(item_id[4:])
        except ValueError:
            messagebox.showerror(
                "Attendance",
                "The selected record ID is invalid.",
                parent=self.root
            )
            return None

        if index not in self.attendance.index:
            messagebox.showerror(
                "Attendance",
                "This record is no longer available. Refresh the profile.",
                parent=self.root
            )
            return None

        row = self.attendance.loc[index]

        if isinstance(row, pd.DataFrame):
            messagebox.showerror(
                "Attendance",
                "The record index is ambiguous. No change was made.",
                parent=self.root
            )
            return None

        if str(row.get("Student_ID", "")).strip() != str(
            self.current_student_id
        ).strip():
            messagebox.showerror(
                "Attendance",
                "This record does not belong to the current student.",
                parent=self.root
            )
            return None

        return index

    def _save_attendance_sheet(self, show_message=True):
        """Save only 02_Attendance to the currently configured workbook."""
        required = [
            "Date",
            "Student_ID",
            "Name",
            "Status",
            "Time",
            "Verification",
            "Remarks"
        ]

        missing = [
            column for column in required
            if column not in self.attendance.columns
        ]

        if missing:
            messagebox.showerror(
                "Save Attendance",
                "Attendance sheet is missing columns: "
                + ", ".join(missing),
                parent=self.root
            )
            return False

        try:
            with pd.ExcelWriter(
                EXCEL_FILE,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="replace"
            ) as writer:
                self.attendance.to_excel(
                    writer,
                    sheet_name="02_Attendance",
                    index=False
                )

            if show_message:
                messagebox.showinfo(
                    "Save Attendance",
                    "Attendance records saved successfully.",
                    parent=self.root
                )

            return True

        except Exception as exc:
            messagebox.showerror(
                "Save Attendance",
                f"Could not save the Attendance worksheet:\n{exc}",
                parent=self.root
            )
            return False

    def _add_attendance_record(self):
        """Open a form to add attendance for the current student."""
        if not getattr(self, "current_student_id", None):
            messagebox.showwarning(
                "Attendance",
                "Open a student profile first.",
                parent=self.root
            )
            return

        self._open_attendance_dialog(mode="add")

    def _edit_attendance_record(self):
        """Edit the selected attendance record."""
        index = self._attendance_selected_index()

        if index is None:
            return

        row_data = self.attendance.loc[index].to_dict()
        row_data["_index"] = index

        self._open_attendance_dialog(
            mode="edit",
            row_data=row_data
        )

    def _open_attendance_dialog(self, mode="add", row_data=None):
        """Open a validated Add/Edit Attendance dialog."""
        required = [
            "Date",
            "Student_ID",
            "Name",
            "Status",
            "Time",
            "Verification",
            "Remarks"
        ]

        missing = [
            column for column in required
            if column not in self.attendance.columns
        ]

        if missing:
            messagebox.showerror(
                "Attendance",
                "Attendance sheet is missing columns: "
                + ", ".join(missing),
                parent=self.root
            )
            return

        dialog = tk.Toplevel(self.root)
        dialog.title(
            "Add Attendance"
            if mode == "add"
            else "Edit Attendance"
        )
        dialog.geometry("470x470")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.configure(bg="white")

        current_date = datetime.now().strftime("%Y-%m-%d")

        fields = [
            ("Date", "Date (YYYY-MM-DD)", current_date),
            ("Status", "Status", "PRESENT"),
            ("Time", "Time", ""),
            ("Verification", "Verification", "Manual"),
            ("Remarks", "Remarks", "")
        ]

        entries = {}

        for index, (column, label_text, default_value) in enumerate(fields):
            tk.Label(
                dialog,
                text=label_text,
                bg="white",
                font=("Segoe UI", 10)
            ).grid(
                row=index,
                column=0,
                sticky="w",
                padx=18,
                pady=12
            )

            if column == "Status":
                entry = ttk.Combobox(
                    dialog,
                    values=("PRESENT", "ABSENT", "LATE", "LEAVE"),
                    state="readonly",
                    width=30
                )
            else:
                entry = ttk.Entry(dialog, width=33)

            entry.grid(
                row=index,
                column=1,
                sticky="ew",
                padx=18,
                pady=12
            )

            if row_data is not None:
                value = row_data.get(column, "")
                value = "" if pd.isna(value) else str(value)
            else:
                value = default_value

            entry.set(value) if column == "Status" else entry.insert(
                0, value
            )

            entries[column] = entry

        if mode == "edit":
            entries["Date"].focus_set()

        def commit():
            values = {
                key: widget.get().strip()
                for key, widget in entries.items()
            }

            try:
                parsed_date = pd.to_datetime(
                    values["Date"],
                    format="%Y-%m-%d",
                    errors="raise"
                )
                values["Date"] = parsed_date.strftime("%Y-%m-%d")
            except (ValueError, TypeError):
                messagebox.showwarning(
                    "Invalid Date",
                    "Enter the date in YYYY-MM-DD format.",
                    parent=dialog
                )
                return

            if not values["Status"]:
                messagebox.showwarning(
                    "Validation",
                    "Please select an attendance status.",
                    parent=dialog
                )
                return

            student_id = str(self.current_student_id).strip()

            student_name = ""
            if self.current_student is not None:
                student_name = self.current_student.get("Name", "")
                if pd.isna(student_name):
                    student_name = ""

            # Prevent duplicate records for the same student and date.
            normalized_dates = pd.to_datetime(
                self.attendance["Date"],
                errors="coerce"
            ).dt.strftime("%Y-%m-%d")

            same_student = (
                self.attendance["Student_ID"].astype(str).str.strip()
                == student_id
            )

            same_date = normalized_dates.eq(values["Date"])
            duplicates = self.attendance.index[
                same_student & same_date
            ]

            if mode == "edit":
                edit_index = row_data["_index"]
                duplicates = duplicates[
                    duplicates != edit_index
                ]

            if len(duplicates):
                messagebox.showwarning(
                    "Duplicate Attendance",
                    "This student already has an attendance record "
                    "for that date.",
                    parent=dialog
                )
                return

            previous = self.attendance.copy(deep=True)

            record = {
                column: ""
                for column in self.attendance.columns
            }

            record.update({
                "Date": values["Date"],
                "Student_ID": student_id,
                "Name": str(student_name),
                "Status": values["Status"].upper(),
                "Time": values["Time"],
                "Verification": values["Verification"],
                "Remarks": values["Remarks"]
            })

            if mode == "add":
                self.attendance = pd.concat(
                    [
                        self.attendance,
                        pd.DataFrame([record])
                    ],
                    ignore_index=True
                )
            else:
                edit_index = row_data["_index"]

                for column, value in record.items():
                    self.attendance.at[edit_index, column] = value

            # Persist immediately; restore memory if saving fails.
            if not self._save_attendance_sheet(show_message=False):
                self.attendance = previous
                return

            dialog.destroy()
            self._apply_month_filter()

            messagebox.showinfo(
                "Attendance Saved",
                "Attendance record saved successfully.",
                parent=self.root
            )

        tk.Button(
            dialog,
            text="Save Attendance",
            command=commit,
            bg="#15803d",
            fg="white",
            relief="flat",
            padx=18,
            pady=9,
            font=("Segoe UI", 10, "bold")
        ).grid(
            row=len(fields),
            column=0,
            padx=18,
            pady=22
        )

        tk.Button(
            dialog,
            text="Cancel",
            command=dialog.destroy,
            padx=18,
            pady=9
        ).grid(
            row=len(fields),
            column=1,
            sticky="w",
            padx=18,
            pady=22
        )

    def _delete_attendance_record(self):
        """Archive one attendance record before removing it from the active sheet."""
        index = self._attendance_selected_index()
        if index is None:
            return

        row = self.attendance.loc[index]
        date_value = row.get("Date", "")
        date_text = str(date_value)
        student_id = str(row.get("Student_ID", "") or "").strip().upper()
        student_name_value = row.get("Name", "")
        student_name = (
            "" if pd.isna(student_name_value) else str(student_name_value)
        )

        confirmed = messagebox.askyesno(
            "Move Attendance to Recycle Bin",
            f"Move attendance for {student_name or student_id} on "
            f"{date_text} to the Recycle Bin?\n\n"
            "You will be able to restore the archived record later.",
            parent=self.root
        )
        if not confirmed:
            return

        previous = self.attendance.copy(deep=True)
        archive_entry = None
        saved = False

        try:
            from shutil import copy2
            from recycle_bin import (
                archive_generic_record,
                discard_recycle_bin_entry,
                record_recycle_bin_activity,
            )

            project_root = Path(__file__).resolve().parents[2]
            backup_dir = project_root / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / (
                f"SMARTCLASS_AI_before_attendance_delete_"
                f"{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
            )
            copy2(Path(EXCEL_FILE), backup_path)

            values = []
            for value in row.tolist():
                if pd.isna(value):
                    values.append(None)
                elif hasattr(value, "to_pydatetime"):
                    values.append(value.to_pydatetime())
                elif hasattr(value, "item"):
                    values.append(value.item())
                else:
                    values.append(value)

            archive_entry = archive_generic_record(
                "attendance",
                "02_Attendance",
                student_id,
                student_name,
                list(self.attendance.columns),
                values,
            )

            self.attendance = self.attendance.drop(index=index).reset_index(
                drop=True
            )

            if not self._save_attendance_sheet(show_message=False):
                self.attendance = previous
                discard_recycle_bin_entry(archive_entry)
                messagebox.showerror(
                    "Archive Failed",
                    "Attendance was not removed from the active sheet. "
                    "The archive entry was cancelled.",
                    parent=self.root
                )
                return

            saved = True

        except Exception as error:
            if not saved:
                self.attendance = previous
            messagebox.showerror(
                "Recycle Bin Error",
                f"Could not archive the attendance record.\n\n{error}",
                parent=self.root
            )
            return

        log_warning = ""
        try:
            from recycle_bin import record_recycle_bin_activity
            record_recycle_bin_activity(
                "Attendance Moved to Recycle Bin",
                "Success",
                f"{student_id} - {date_text} - {student_name}",
            )
        except Exception as log_error:
            log_warning = f" Audit log warning: {log_error}"

        self._apply_month_filter()
        messagebox.showinfo(
            "Attendance Archived",
            "The attendance record was moved to the Recycle Bin."
            + log_warning,
            parent=self.root
        )

    def _export_attendance_pdf(self):
        """Export the current student's filtered attendance as a PDF."""
        if not getattr(self, "current_student_id", None):
            messagebox.showwarning(
                "Attendance PDF",
                "Open a student profile first.",
                parent=self.root
            )
            return None

        data = getattr(
            self,
            "current_attendance",
            pd.DataFrame()
        )

        if data.empty:
            messagebox.showwarning(
                "Attendance PDF",
                "There are no attendance records to export.",
                parent=self.root
            )
            return None

        default_name = (
            f"Attendance_{self.current_student_id}_"
            f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        )

        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export Attendance PDF",
            defaultextension=".pdf",
            initialfile=default_name,
            filetypes=[("PDF files", "*.pdf")]
        )

        if not output_path:
            return None

        try:
            from xml.sax.saxutils import escape

            document = SimpleDocTemplate(
                output_path,
                pagesize=(A4[1], A4[0]),
                rightMargin=24,
                leftMargin=24,
                topMargin=24,
                bottomMargin=24
            )

            styles = getSampleStyleSheet()
            story = []

            student_name = ""
            if self.current_student is not None:
                student_name = self.current_student.get("Name", "")
                if pd.isna(student_name):
                    student_name = ""

            story.append(
                Paragraph(
                    "ClassIQ AI - Attendance Report",
                    styles["Title"]
                )
            )

            story.append(
                Paragraph(
                    "Student ID: "
                    + escape(str(self.current_student_id))
                    + " &nbsp;&nbsp; Student Name: "
                    + escape(str(student_name)),
                    styles["Normal"]
                )
            )

            story.append(Spacer(1, 14))

            table_data = [[
                "Date",
                "Day",
                "Status",
                "Time",
                "Verification",
                "Remarks"
            ]]

            for _, row in data.iterrows():
                raw_date = row.get("Date", "")
                try:
                    date_value = pd.to_datetime(raw_date)
                    date_text = date_value.strftime("%Y-%m-%d")
                    day_text = date_value.strftime("%A")
                except Exception:
                    date_text = str(raw_date)
                    day_text = "-"

                cells = [
                    date_text,
                    day_text,
                    row.get("Status", ""),
                    row.get("Time", ""),
                    row.get("Verification", ""),
                    row.get("Remarks", "")
                ]

                table_data.append([
                    Paragraph(
                        escape(
                            "-" if pd.isna(value) else str(value)
                        ),
                        styles["BodyText"]
                    )
                    for value in cells
                ])

            table = Table(
                table_data,
                colWidths=[76, 78, 78, 70, 115, 355],
                repeatRows=1
            )

            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1e3a8a")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white,
                    colors.HexColor("#f1f5f9")
                ])
            ]))

            story.append(table)
            document.build(story)

            messagebox.showinfo(
                "Attendance PDF",
                f"PDF exported successfully:\n{output_path}",
                parent=self.root
            )

            return output_path

        except Exception as exc:
            messagebox.showerror(
                "Attendance PDF",
                f"Could not create the PDF:\n{exc}",
                parent=self.root
            )
            return None

    def _forward_attendance_report(self):
        """Export the PDF and open ClassIQ Connect for manual forwarding."""
        pdf_path = self._export_attendance_pdf()

        if not pdf_path:
            return

        try:
            from app.ui.classiq_connect import open_classiq_connect

            messagebox.showinfo(
                "Forward Attendance",
                "The PDF has been created.\n\n"
                "ClassIQ Connect will open next. Select the intended "
                "contact and attach the exported PDF manually. "
                "Nothing will be sent automatically.",
                parent=self.root
            )

            open_classiq_connect(self.root)

        except Exception as exc:
            messagebox.showerror(
                "ClassIQ Connect",
                f"The PDF was created, but ClassIQ Connect could not open:\n{exc}",
                parent=self.root
            )

    # --------------------------------------------------------
    # MARKS TABLE
    # --------------------------------------------------------

    def _clear_assessment_placeholder(self, event=None):

        if self.assessment_search_var.get() == "Search Assessment ID / Type...":
            self.assessment_search_var.set("")

    def _filter_assessments(self, *args):

        if not hasattr(self, "assessment_combo"):
            return

        query = self.assessment_search_var.get().strip().lower()

        if query == "search assessment id / type...":
            query = ""

        values = []
        assessment_source = getattr(self, "current_marks", self.marks)

        for _, row in assessment_source.iterrows():
            assessment_id = str(row.get("Assessment_ID", ""))
            assessment_type = str(row.get("Type", ""))

            if (
                not query
                or query in assessment_id.lower()
                or query in assessment_type.lower()
            ):
                values.append(
                    f"{assessment_id} - {assessment_type}"
                )

        self.assessment_combo["values"] = values

        if values:
            self.assessment_combo.current(0)
        else:
            self.assessment_combo.set("")


    def _assessment_selected(self, event=None):

        if not hasattr(self, "assessment_combo"):
            return

        selected = self.assessment_combo.get().strip()

        if not selected:
            return

        assessment_id = selected.split(" - ")[0].strip()

        if not hasattr(self, "marks_tree"):
            return

        for item in self.marks_tree.get_children():

            values = self.marks_tree.item(
                item,
                "values"
            )

            if values and str(values[0]).strip() == assessment_id:
                self.marks_tree.selection_set(item)
                self.marks_tree.focus(item)
                self.marks_tree.see(item)
                break


    def _build_marks_table(self):

        card = self._card(
            self.content
        )

        card.pack(
            fill="both",
            expand=True
        )

        self._section_title(
            card,
            "ASSESSMENT & GRADE DETAILS"
        )

        # ----------------------------------------------------
        # Assessment Search / Selection
        # ----------------------------------------------------

        selector_frame = tk.Frame(
            card,
            bg="white"
        )

        selector_frame.pack(
            fill="x",
            padx=16,
            pady=(0, 10)
        )

        tk.Label(
            selector_frame,
            text="Select Assessment",
            bg="white",
            fg="#64748b",
            font=("Segoe UI Semibold", 9)
        ).pack(
            side="left",
            padx=(0, 8)
        )

        self.assessment_search_var = tk.StringVar()

        self.assessment_search_entry = tk.Entry(
            selector_frame,
            textvariable=self.assessment_search_var,
            width=32,
            bg="#FFFFFF",
            fg="#172033",
            insertbackground="#172033",
            relief="solid",
            bd=1
        )

        self.assessment_search_entry.pack(
            side="left",
            padx=(0, 8)
        )

        self.assessment_search_entry.insert(
            0,
            "Search Assessment ID / Type..."
        )

        self.assessment_search_entry.bind(
            "<FocusIn>",
            self._clear_assessment_placeholder
        )

        self.assessment_combo = ttk.Combobox(
            selector_frame,
            state="normal",
            width=34
        )

        self.assessment_combo.pack(
            side="left"
        )

        self.assessment_search_var.trace_add(
            "write",
            self._filter_assessments
        )

        self.assessment_combo.bind(
            "<<ComboboxSelected>>",
            self._assessment_selected
        )

        action_frame = tk.Frame(
            card,
            bg="white"
        )

        action_frame.pack(
            fill="x",
            padx=16,
            pady=(0, 10)
        )

        tk.Button(
            action_frame,
            text="+ Add Assessment",
            command=self._add_assessment, bg="#15803d", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(
            side="left",
            padx=(0, 8)
        )

        tk.Button(
            action_frame,
            text="Edit Selected",
            command=self._edit_selected_assessment, bg="#2563eb", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(
            side="left",
            padx=(0, 8)
        )

        tk.Button(
            action_frame,
            text="Delete Selected",
            command=self._delete_selected_assessment, bg="#dc2626", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(
            side="left"
        )

        table_frame = tk.Frame(
            card,
            bg="white"
        )

        table_frame.pack(
            fill="both",
            expand=True,
            padx=16,
            pady=(0, 12)
        )

        columns = (
            "Assessment ID",
            "Subject",
            "Topic",
            "Total Marks",
            "Obtained Marks",
            "Percentage",
            "Grade",
            "Assessment Date",
            "Teacher Remarks"
        )

        self.marks_tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings"
        )

        widths = {
            "Assessment ID": 145,
            "Subject": 155,
            "Topic": 190,
            "Total Marks": 100,
            "Obtained Marks": 110,
            "Percentage": 100,
            "Grade": 75,
            "Assessment Date": 115,
            "Teacher Remarks": 260
        }

        for col in columns:

            self.marks_tree.heading(
                col,
                text=col
            )

            self.marks_tree.column(
                col,
                width=widths[col],
                anchor="center"
            )

        scrollbar = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.marks_tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            table_frame,
            orient="horizontal",
            command=self.marks_tree.xview
        )

        self.marks_tree.configure(
            yscrollcommand=scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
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

        self.marks_tree.tag_configure(
            "zebra",
            background="#f8fafc"
        )

        self.marks_tree.tag_configure(
            "grade_a",
            foreground="#15803d",
            background="#f0fdf4"
        )

        self.marks_tree.tag_configure(
            "grade_other",
            foreground="#172033"
        )

    # --------------------------------------------------------
    # CLEAR TABLE
    # --------------------------------------------------------

    def _clear_tree(
        self,
        tree
    ):

        for item in tree.get_children():
            tree.delete(item)

    # --------------------------------------------------------
    # CLOSE WINDOW
    # --------------------------------------------------------

    def _close_window(self):
        """Close Student 360 without destroying the Dashboard."""

        try:
            self._save_marks_sheet()
        except Exception:
            pass

        try:
            parent = self.root.master
            parent.deiconify()
            parent.lift()
            parent.focus_force()
        except Exception:
            pass

        try:
            self.root.withdraw()
        except Exception:
            pass

    # --------------------------------------------------------
    # BACK TO DASHBOARD
    # --------------------------------------------------------

    def back_to_dashboard(self):

        try:
            parent = self.root.master
            parent.deiconify()
            parent.lift()
            parent.focus_force()
        except Exception:
            pass

        try:
            self.root.withdraw()
        except Exception:
            pass

    # --------------------------------------------------------
    # MONTH FILTER
    # --------------------------------------------------------

    def _filter_by_selected_month(self, df, date_column):
        """Return rows matching the selected month."""

        if df is None or df.empty:
            return df.copy() if df is not None else df

        df = _filter_student360_year(df, date_column)

        if df.empty:
            return df

        selected_month = self.month_var.get().strip()

        if selected_month == "All Months":
            return df.copy()

        month_numbers = {
            "January": 1,
            "February": 2,
            "March": 3,
            "April": 4,
            "May": 5,
            "June": 6,
            "July": 7,
            "August": 8,
            "September": 9,
            "October": 10,
            "November": 11,
            "December": 12,
        }

        month_number = month_numbers.get(selected_month)

        if not month_number or date_column not in df.columns:
            return df.iloc[0:0].copy()

        dates = pd.to_datetime(
            df[date_column],
            errors="coerce"
        )

        return df[
            dates.dt.month == month_number
        ].copy()

    def _apply_month_filter(self):
        """Apply the selected academic month to the loaded student data."""

        if not getattr(self, "current_student_id", None):
            return

        selected_month = self.month_var.get().strip()

        month_numbers = {
            "January": 1,
            "February": 2,
            "March": 3,
            "April": 4,
            "May": 5,
            "June": 6,
            "July": 7,
            "August": 8,
            "September": 9,
            "October": 10,
            "November": 11,
            "December": 12,
        }

        month_number = month_numbers.get(selected_month)

        student_id = str(self.current_student_id)

        attendance = _filter_student360_year(
            self.attendance, "Date"
        )
        attendance = attendance[
            attendance["Student_ID"].astype(str) == student_id
        ].copy()

        marks = _filter_student360_year(
            self.marks, "Assessment_Date"
        )
        marks = marks[
            marks["Student_ID"].astype(str) == student_id
        ].copy()

        if selected_month != "All Months" and month_number:

            attendance_dates = pd.to_datetime(
                attendance["Date"],
                errors="coerce"
            )

            attendance = attendance[
                attendance_dates.dt.month == month_number
            ].copy()

            if "Assessment_Date" in marks.columns:

                assessment_dates = pd.to_datetime(
                    marks["Assessment_Date"],
                    errors="coerce"
                )

                marks = marks[
                    assessment_dates.dt.month == month_number
                ].copy()

            else:
                marks = marks.iloc[0:0].copy()

        self.current_attendance = attendance
        self.current_marks = marks

        if hasattr(self, "assessment_combo"):
            self._filter_assessments()

        self._refresh_performance_chart()

        self._clear_tree(self.attendance_tree)
        self._clear_tree(self.marks_tree)

        # Rebuild the existing Student 360 record tables
        # using the filtered datasets and existing styling.
        for position, (attendance_index, row) in enumerate(
            attendance.iterrows()
        ):

            attendance_date = row.get("Date", "")

            try:
                day_name = pd.to_datetime(
                    attendance_date
                ).strftime("%A")
            except Exception:
                day_name = "-"

            values = [
                attendance_date,
                day_name,
                row.get("Status", ""),
                row.get("Time", ""),
                row.get("Verification", ""),
                row.get("Remarks", "")
            ]

            values = [
                "-"
                if pd.isna(value)
                else str(value)
                for value in values
            ]

            status = str(
                row.get("Status", "")
            ).upper()

            if status == "PRESENT":
                tag = "present"
            elif status == "ABSENT":
                tag = "absent"
            elif status == "LATE":
                tag = "late"
            else:
                tag = (
                    "zebra"
                    if position % 2
                    else ""
                )

            self.attendance_tree.insert(
                "",
                "end",
                iid=f"att_{attendance_index}",
                values=values,
                tags=(tag,)
            )

        for position, (_, row) in enumerate(
            marks.iterrows()
        ):

            percentage = row.get("Percentage", 0)
            grade = row.get("Grade", "-")

            try:
                percentage_text = (
                    f"{float(percentage):.1f}%"
                )
            except Exception:
                percentage_text = str(percentage)

            assessment_type = str(row.get("Type", "")).strip()
            subject_value = row.get("Subject", "")

            if pd.isna(subject_value) or not str(subject_value).strip():
                subject_value = ""

                if assessment_type.lower() == "test":
                    test_id = str(row.get("Assessment_ID", "")).strip()
                    test_matches = self.tests[
                        self.tests["Test_ID"].astype(str).str.strip().eq(test_id)
                    ] if "Test_ID" in self.tests.columns else pd.DataFrame()

                    if len(test_matches) == 1:
                        subject_value = test_matches.iloc[0].get("Module", "")

            values = [
                row.get("Assessment_ID", ""),
                subject_value,
                row.get("Topic", ""),
                row.get("Total_Marks", ""),
                row.get("Obtained_Marks", ""),
                percentage_text,
                grade,
                row.get("Assessment_Date", ""),
                row.get("Remarks", "")
            ]

            values = [
                "-"
                if pd.isna(value)
                else str(value)
                for value in values
            ]

            if str(grade).upper() == "A":
                grade_tag = "grade_a"
            else:
                grade_tag = (
                    "grade_other"
                    if position % 2 == 0
                    else "zebra"
                )

            self.marks_tree.insert(
                "",
                "end",
                values=values,
                tags=(grade_tag,)
            )

        self._populate_tests()
        self._populate_assignments()
        self._populate_presentations()
        self._populate_exams()

    # --------------------------------------------------------
    # LOAD PROFILE
    # --------------------------------------------------------

    def load_profile(self):

        selected = self.student_combo.get().strip()

        if not selected:

            messagebox.showwarning(
                "Student Required",
                "Please select a student."
            )

            return

        student_id = selected.split(" - ", 1)[0].strip()

        student_rows = self.students[
            self.students["Student_ID"].astype(str)
            == str(student_id)
        ]

        if student_rows.empty:

            messagebox.showerror(
                "Student Not Found",
                "Selected student could not be found."
            )

            return

        student = student_rows.iloc[0]

        self.current_student_id = str(
            student_id
        )

        self.current_student = student

        self._update_profile_photo(
            student_id
        )

        column_map = {
            "Student ID": "Student_ID",
            "Name": "Name",
            "Father / Guardian": "Father_Guardian",
            "Course": "Course",
            "Batch": "Batch",
            "Section": "Section",
            "Joining Date": "Joining_Date",
            "Face Registered": "Face_Registered",
            "Active": "Active"
        }

        for field, label in self.info_labels.items():

            value = student.get(
                column_map[field],
                "-"
            )

            if pd.isna(value):
                value = "-"

            label.config(
                text=str(value)
            )

        attendance = self.attendance[
            self.attendance["Student_ID"].astype(str)
            == str(student_id)
        ].copy()

        marks = self.marks[
            self.marks["Student_ID"].astype(str)
            == str(student_id)
        ].copy()

        self.current_attendance = attendance
        self.current_marks = marks

        # Apply the selected academic month.
        # All Months keeps the complete yearly record.
        self._apply_month_filter()

        attendance = self.current_attendance
        marks = self.current_marks

        self.assessment_search_var.set("")

        self._filter_assessments()

        self._clear_tree(
            self.attendance_tree
        )

        self._clear_tree(
            self.marks_tree
        )

        # ----------------------------------------------------
               # Attendance Records
        # ----------------------------------------------------

        for position, (attendance_index, row) in enumerate(
            attendance.iterrows()
        ):

            attendance_date = row.get(
                "Date",
                ""
            )

            try:
                day_name = pd.to_datetime(
                    attendance_date
                ).strftime("%A")
            except Exception:
                day_name = "-"

            values = [
                attendance_date,
                day_name,
                row.get("Status", ""),
                row.get("Time", ""),
                row.get("Verification", ""),
                row.get("Remarks", "")
            ]

            values = [
                "-"
                if pd.isna(value)
                else str(value)
                for value in values
            ]

            status = str(
                row.get(
                    "Status",
                    ""
                )
            ).upper()

            if status == "PRESENT":
                tag = "present"

            elif status == "ABSENT":
                tag = "absent"

            elif status == "LATE":
                tag = "late"

            else:
                tag = (
                    "zebra"
                    if position % 2
                    else ""
                )

            self.attendance_tree.insert(
                "",
                "end",
                iid=f"att_{attendance_index}",
                values=values,
                tags=(tag,)
            )
        # ----------------------------------------------------
        # Marks Records
        # ----------------------------------------------------

        for position, (_, row) in enumerate(
            marks.iterrows()
        ):

            percentage = row.get(
                "Percentage",
                0
            )

            grade = row.get(
                "Grade",
                "-"
            )

            try:

                percentage_text = (
                    f"{float(percentage):.1f}%"
                )

            except Exception:

                percentage_text = str(
                    percentage
                )

            assessment_type = str(row.get("Type", "")).strip()
            subject_value = row.get("Subject", "")

            if pd.isna(subject_value) or not str(subject_value).strip():
                subject_value = ""
                if assessment_type.lower() == "test":
                    test_id = str(row.get("Assessment_ID", "")).strip()
                    test_matches = self.tests[
                        self.tests["Test_ID"].astype(str).str.strip().eq(test_id)
                    ] if "Test_ID" in self.tests.columns else pd.DataFrame()
                    if len(test_matches) == 1:
                        subject_value = test_matches.iloc[0].get("Module", "")

            assessment_date = row.get("Assessment_Date", "")
            if not pd.isna(assessment_date):
                try:
                    assessment_date = pd.to_datetime(
                        assessment_date, errors="coerce"
                    )
                    assessment_date = (
                        assessment_date.strftime("%Y-%m-%d")
                        if not pd.isna(assessment_date) else ""
                    )
                except Exception:
                    assessment_date = ""

            values = [
                row.get("Assessment_ID", ""),
                subject_value,
                row.get("Topic", ""),
                row.get("Total_Marks", ""),
                row.get("Obtained_Marks", ""),
                percentage_text,
                grade,
                assessment_date,
                row.get("Remarks", "")
            ]

            values = [
                "-"
                if pd.isna(value)
                else str(value)
                for value in values
            ]

            if str(grade).upper() == "A":

                grade_tag = "grade_a"

            else:

                grade_tag = (
                    "grade_other"
                    if position % 2 == 0
                    else "zebra"
                )

            self.marks_tree.insert(
                "",
                "end",
                values=values,
                tags=(grade_tag,)
            )

        # ----------------------------------------------------

        # ----------------------------------------------------
        # ANNUAL ATTENDANCE
        # ----------------------------------------------------
        annual_ok, annual_data = get_annual_attendance(str(student_id), _selected_academic_year())

        # KPI CALCULATIONS
        # ----------------------------------------------------

        attendance_count = len(
            attendance
        )

        present_count = len(
            attendance[
                attendance["Status"]
                .astype(str)
                .str.upper()
                == "PRESENT"
            ]
        )

        attendance_percentage = (
            float(annual_data.get(
                "attendance_percentage",
                0
            ))
            if annual_ok
            else 0
        )

        assessment_count = len(
            marks
        )

        if assessment_count > 0:

            avg_performance = pd.to_numeric(
                marks["Percentage"],
                errors="coerce"
            ).mean()

        else:

            avg_performance = 0

        grades = (
            marks["Grade"]
            .dropna()
            .astype(str)
        )

        overall_grade = (
            grades.mode().iloc[0]
            if not grades.empty
            else "-"
       )
        self.kpi_values[
            "ATTENDANCE"
        ].config(
            text=f"{attendance_percentage:.1f}%"
        )
        self.attendance_progress_var.set(
            max(
                0,
                min(
                    100,
                    attendance_percentage
                )
            )
        )

        self.attendance_progress_label.config(
            text=f"{attendance_percentage:.1f}%"
        )

        self.kpi_values[
            "ASSESSMENTS"
        ].config(
            text=str(
                assessment_count
            )
        )

        self.kpi_values[
            "AVG PERFORMANCE"
        ].config(
            text=f"{avg_performance:.1f}%"
        )
        self.kpi_values[
            "OVERALL GRADE"
        ].config(
            text=str(
                overall_grade
            )
        )

        # ----------------------------------------------------
        # AI PERFORMANCE SUMMARY
        # Based only on actual attendance and marks
        # ----------------------------------------------------

        if (
            assessment_count == 0
            and attendance_count == 0
        ):

            summary = (
                "No attendance or assessment records are available "
                "for this student yet."
            )

            recommendation = (
                "Recommendation: Continue recording attendance and "
                "assessment results to generate meaningful performance insights."
            )

        else:

            if avg_performance >= 80:

                performance_text = (
                    f"strong academic performance with an average of "
                    f"{avg_performance:.1f}%"
                )

            elif avg_performance >= 60:

                performance_text = (
                    f"moderate academic performance with an average of "
                    f"{avg_performance:.1f}%"
                )

            else:

                performance_text = (
                    f"an academic performance area that may need attention, "
                    f"with an average of {avg_performance:.1f}%"
                )

            if attendance_percentage >= 90:

                attendance_text = (
                    f"attendance is excellent at "
                    f"{attendance_percentage:.1f}%"
                )

            elif attendance_percentage >= 75:

                attendance_text = (
                    f"attendance is satisfactory at "
                    f"{attendance_percentage:.1f}%"
                )

            else:

                attendance_text = (
                    f"attendance may need improvement at "
                    f"{attendance_percentage:.1f}%"
                )

            summary = (
                f"Academic insight: The student shows "
                f"{performance_text}. "
                f"The overall recorded grade is "
                f"{overall_grade}. "
                f"Current {attendance_text}."
            )

            if (
                avg_performance >= 80
                and attendance_percentage >= 90
            ):

                recommendation = (
                    "Recommendation: Maintain the current study consistency "
                    "and attendance level. Continue regular assessments to "
                    "track progress."
                )

            elif avg_performance < 60:

                recommendation = (
                    "Recommendation: Focus on strengthening subject concepts "
                    "and review assessment results regularly."
                )

            elif attendance_percentage < 75:

                recommendation = (
                    "Recommendation: Improve attendance consistency while "
                    "maintaining regular assessment preparation."
                )

            else:

                recommendation = (
                    "Recommendation: Continue regular study and attendance, "
                    "and focus on improving weaker assessment areas."
                )

        self.ai_summary_label.config(
            text=summary
        )

        self.ai_recommendation_label.config(
            text=recommendation
        )

        self._refresh_institution_exam_results()

    # --------------------------------------------------------
    # EXPORT PDF
    # --------------------------------------------------------

    def export_pdf(self):

        if self.current_student is None:

            messagebox.showwarning(
                "Profile Required",
                "Please load a student profile before exporting."
            )

            return

        student = self.current_student

        student_id = str(
            student.get(
                "Student_ID",
                "UNKNOWN"
            )
        )

        student_name = str(
            student.get(
                "Name",
                "Student"
            )
        )

        REPORTS_DIR.mkdir(
            parents=True,
            exist_ok=True
        )

        safe_name = "".join(
            c
            if c.isalnum() or c in " _-"
            else "_"
            for c in student_name
        ).strip()

        default_name = f"Student_360_{student_id}_{safe_name}.pdf"
        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save Student 360 PDF",
            defaultextension=".pdf",
            initialdir=str(REPORTS_DIR),
            initialfile=default_name,
            filetypes=[("PDF files", "*.pdf")]
        )

        if not output_path:
            return

        output_path = Path(output_path)

        try:

            doc = SimpleDocTemplate(
                str(output_path),
                pagesize=A4,
                rightMargin=32,
                leftMargin=32,
                topMargin=32,
                bottomMargin=32
            )

            styles = getSampleStyleSheet()

            title_style = ParagraphStyle(
                "ProfileTitle",
                parent=styles["Title"],
                fontName="Helvetica-Bold",
                fontSize=20,
                textColor=colors.HexColor(
                    "#172554"
                ),
                alignment=TA_CENTER,
                spaceAfter=8
            )

            subtitle_style = ParagraphStyle(
                "ProfileSubtitle",
                parent=styles["Normal"],
                fontSize=10,
                textColor=colors.HexColor(
                    "#64748b"
                ),
                alignment=TA_CENTER,
                spaceAfter=18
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
                    "Student 360 Profile",
                    subtitle_style
                )
            )

            # ------------------------------------------------
            # Student Information
            # ------------------------------------------------

            info_data = [
                [
                    "Student ID",
                    student_id,
                    "Name",
                    student_name
                ],
                [
                    "Father / Guardian",
                    str(
                        student.get(
                            "Father_Guardian",
                            "-"
                        )
                    ),
                    "Course",
                    str(
                        student.get(
                            "Course",
                            "-"
                        )
                    )
                ],
                [
                    "Batch",
                    str(
                        student.get(
                            "Batch",
                            "-"
                        )
                    ),
                    "Section",
                    str(
                        student.get(
                            "Section",
                            "-"
                        )
                    )
                ],
                [
                    "Joining Date",
                    str(
                        student.get(
                            "Joining_Date",
                            "-"
                        )
                    ),
                    "Face Registered",
                    str(
                        student.get(
                            "Face_Registered",
                            "-"
                        )
                    )
                ],
                [
                    "Active",
                    str(
                        student.get(
                            "Active",
                            "-"
                        )
                    ),
                    "",
                    ""
                ]
            ]

            info_table = Table(
                info_data,
                colWidths=[
                    90,
                    145,
                    90,
                    145
                ]
            )

            info_table.setStyle(
                TableStyle([
                    (
                        "BACKGROUND",
                        (0, 0),
                        (-1, -1),
                        colors.white
                    ),
                    (
                        "TEXTCOLOR",
                        (0, 0),
                        (-1, -1),
                        colors.HexColor(
                            "#172033"
                        )
                    ),
                    (
                        "FONTNAME",
                        (0, 0),
                        (-1, -1),
                        "Helvetica"
                    ),
                    (
                        "FONTNAME",
                        (0, 0),
                        (0, -1),
                        "Helvetica-Bold"
                    ),
                    (
                        "FONTNAME",
                        (2, 0),
                        (2, -1),
                        "Helvetica-Bold"
                    ),
                    (
                        "GRID",
                        (0, 0),
                        (-1, -1),
                        0.5,
                        colors.HexColor(
                            "#dbe2ea"
                        )
                    ),
                    (
                        "VALIGN",
                        (0, 0),
                        (-1, -1),
                        "MIDDLE"
                    ),
                    (
                        "PADDING",
                        (0, 0),
                        (-1, -1),
                        7
                    )
                ])
            )

            story.append(
                Paragraph(
                    "STUDENT INFORMATION",
                    styles["Heading2"]
                )
            )

            story.append(
                info_table
            )

            story.append(
                Spacer(1, 16)
            )

            # ------------------------------------------------
            # KPI Calculations
            # ------------------------------------------------

            attendance_count = len(
                self.current_attendance
            )

            present_count = len(
                self.current_attendance[
                    self.current_attendance["Status"]
                    .astype(str)
                    .str.upper()
                    == "PRESENT"
                ]
            )

            attendance_percentage = (
                present_count
                / attendance_count
                * 100
                if attendance_count
                else 0
            )

            assessment_count = len(
                self.current_marks
            )

            avg_performance = (
                pd.to_numeric(
                    self.current_marks["Percentage"],
                    errors="coerce"
                ).mean()
                if assessment_count
                else 0
            )

            grades = (
                self.current_marks["Grade"]
                .dropna()
                .astype(str)
            )

            overall_grade = (
                grades.mode().iloc[0]
                if not grades.empty
                else "-"
            )

            # ------------------------------------------------
            # Performance Summary
            # ------------------------------------------------

            kpi_data = [
                [
                    "ATTENDANCE",
                    f"{attendance_percentage:.1f}%",
                    "ASSESSMENTS",
                    str(assessment_count),
                    "AVG PERFORMANCE",
                    f"{avg_performance:.1f}%",
                    "GRADE",
                    str(overall_grade)
                ]
            ]

            kpi_table = Table(
                kpi_data,
                colWidths=[
                    60,
                    55,
                    60,
                    55,
                    78,
                    60,
                    40,
                    35
                ]
            )

            kpi_table.setStyle(
                TableStyle([
                    (
                        "BACKGROUND",
                        (0, 0),
                        (-1, -1),
                        colors.HexColor(
                            "#f8fafc"
                        )
                    ),
                    (
                        "TEXTCOLOR",
                        (0, 0),
                        (-1, -1),
                        colors.HexColor(
                            "#172033"
                        )
                    ),
                    (
                        "FONTNAME",
                        (0, 0),
                        (-1, 0),
                        "Helvetica-Bold"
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
                        "BOX",
                        (0, 0),
                        (-1, -1),
                        0.7,
                        colors.HexColor(
                            "#dbe2ea"
                        )
                    ),
                    (
                        "INNERGRID",
                        (0, 0),
                        (-1, -1),
                        0.4,
                        colors.HexColor(
                            "#dbe2ea"
                        )
                    ),
                    (
                        "PADDING",
                        (0, 0),
                        (-1, -1),
                        6
                    )
                ])
            )

            story.append(
                Paragraph(
                    "PERFORMANCE SUMMARY",
                    styles["Heading2"]
                )
            )

            story.append(
                kpi_table
            )

            story.append(
                Spacer(1, 16)
            )

            # ------------------------------------------------
            # Attendance Details
            # ------------------------------------------------

            story.append(
                Paragraph(
                    "ATTENDANCE DETAILS",
                    styles["Heading2"]
                )
            )

            attendance_data = [
                [
                    "Date",
            "Day",
            "Status",
            "Time",
            "Verification",
            "Remarks"
                ]
            ]

            for _, row in self.current_attendance.iterrows():

                attendance_data.append([
                    str(
                        row.get(
                            "Date",
                            "-"
                        )
                    ),
                    str(
                        row.get(
                            "Status",
                            "-"
                        )
                    ),
                    str(
                        row.get(
                            "Time",
                            "-"
                        )
                    ),
                    str(
                        row.get(
                            "Verification",
                            "-"
                        )
                    ),
                    str(
                        row.get(
                            "Remarks",
                            "-"
                        )
                    )
                ])

            if len(attendance_data) == 1:

                attendance_data.append(
                    [
                        "-",
                        "-",
                        "-",
                        "-",
                        "No attendance records"
                    ]
                )

            attendance_table = Table(
                attendance_data,
                colWidths=[
                    70,
                    60,
                    60,
                    85,
                    180
                ],
                repeatRows=1
            )

            attendance_table.setStyle(
                TableStyle([
                    (
                        "BACKGROUND",
                        (0, 0),
                        (-1, 0),
                        colors.HexColor(
                            "#172554"
                        )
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
                        "FONTSIZE",
                        (0, 0),
                        (-1, -1),
                        8
                    ),
                    (
                        "GRID",
                        (0, 0),
                        (-1, -1),
                        0.4,
                        colors.HexColor(
                            "#dbe2ea"
                        )
                    ),
                    (
                        "VALIGN",
                        (0, 0),
                        (-1, -1),
                        "MIDDLE"
                    ),
                    (
                        "PADDING",
                        (0, 0),
                        (-1, -1),
                        5
                    )
                ])
            )

            story.append(
                attendance_table
            )

            story.append(
                Spacer(1, 16)
            )

            # ------------------------------------------------
            # Assessment Details
            # ------------------------------------------------

            story.append(
                Paragraph(
                    "ASSESSMENT & GRADE DETAILS",
                    styles["Heading2"]
                )
            )

            marks_data = [
                [
                    "Assessment ID",
                    "Type",
                    "Total",
                    "Obtained",
                    "Percentage",
                    "Grade"
                ]
            ]

            for _, row in self.current_marks.iterrows():

                percentage = row.get(
                    "Percentage",
                    "-"
                )

                try:

                    percentage = (
                        f"{float(percentage):.1f}%"
                    )

                except Exception:

                    percentage = str(
                        percentage
                    )

                marks_data.append([
                    str(
                        row.get(
                            "Assessment_ID",
                            "-"
                        )
                    ),
                    str(
                        row.get(
                            "Type",
                            "-"
                        )
                    ),
                    str(
                        row.get(
                            "Total_Marks",
                            "-"
                        )
                    ),
                    str(
                        row.get(
                            "Obtained_Marks",
                            "-"
                        )
                    ),
                    percentage,
                    str(
                        row.get(
                            "Grade",
                            "-"
                        )
                    )
                ])

            if len(marks_data) == 1:

                marks_data.append(
                    [
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "No marks records"
                    ]
                )

            marks_table = Table(
                marks_data,
                colWidths=[
                    105,
                    65,
                    45,
                    55,
                    65,
                    45
                ],
                repeatRows=1
            )

            marks_table.setStyle(
                TableStyle([
                    (
                        "BACKGROUND",
                        (0, 0),
                        (-1, 0),
                        colors.HexColor(
                            "#172554"
                        )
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
                        "FONTSIZE",
                        (0, 0),
                        (-1, -1),
                        8
                    ),
                    (
                        "GRID",
                        (0, 0),
                        (-1, -1),
                        0.4,
                        colors.HexColor(
                            "#dbe2ea"
                        )
                    ),
                    (
                        "ALIGN",
                        (2, 1),
                        (-1, -1),
                        "CENTER"
                    ),
                    (
                        "TEXTCOLOR",
                        (-1, 1),
                        (-1, -1),
                        colors.HexColor(
                            "#15803d"
                        )
                    ),
                    (
                        "FONTNAME",
                        (-1, 1),
                        (-1, -1),
                        "Helvetica-Bold"
                    ),
                    (
                        "PADDING",
                        (0, 0),
                        (-1, -1),
                        5
                    )
                ])
            )

            story.append(
                marks_table
            )

            story.append(
                Spacer(1, 18)
            )

            # ------------------------------------------------
            # ------------------------------------------------
            # Dedicated Academic Sections
            # ------------------------------------------------

            def pdf_value(value, fallback="-"):
                try:
                    if pd.isna(value):
                        return fallback
                except (TypeError, ValueError):
                    pass
                text = str(value).replace("\r", " ").replace("\n", " ").strip()
                return text if text and text.lower() != "nan" else fallback

            def pdf_date(value):
                if value is None:
                    return "-"
                try:
                    if pd.isna(value):
                        return "-"
                except (TypeError, ValueError):
                    pass
                try:
                    return pd.to_datetime(value).strftime("%Y-%m-%d")
                except Exception:
                    return pdf_value(value)

            def find_student_result(item_id, accepted_types):
                if self.current_marks.empty:
                    return None
                if "Assessment_ID" not in self.current_marks.columns:
                    return None
                matches = self.current_marks[
                    self.current_marks["Assessment_ID"].astype(str).str.strip().eq(
                        str(item_id).strip()
                    )
                ]
                if "Type" in matches.columns:
                    matches = matches[
                        matches["Type"].astype(str).str.strip().str.lower().isin(
                            accepted_types
                        )
                    ]
                return matches.iloc[0] if not matches.empty else None

            def add_academic_pdf_section(title, rows):
                story.append(Paragraph(title.upper(), styles["Heading2"]))
                headers = [
                    "Record ID", "Title / Topic", "Date",
                    "Total", "Obtained", "Grade / Status"
                ]
                table_data = [headers] + (rows or [[
                    "-", "No records available", "-", "-", "-", "-"
                ]])

                table = Table(
                    table_data,
                    colWidths=[65, 135, 65, 42, 52, 78],
                    repeatRows=1,
                    hAlign="LEFT"
                )
                table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 7),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#dbe2ea")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("ALIGN", (3, 1), (-1, -1), "CENTER"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]))
                story.append(table)
                story.append(Spacer(1, 12))

            # Tests: catalog entries matched only to this student's marks.
            test_rows = []
            for _, item in self.tests.iterrows():
                item_id = pdf_value(item.get("Test_ID"), "")
                if not item_id:
                    continue
                result = find_student_result(item_id, {"test", "tests"})
                test_rows.append([
                    item_id,
                    pdf_value(item.get("Title")),
                    pdf_date(item.get("Test_Date")),
                    pdf_value(item.get("Total_Marks")),
                    pdf_value(result.get("Obtained_Marks")) if result is not None else "?",
                    pdf_value(result.get("Grade")) if result is not None else "No result recorded",
                ])
            add_academic_pdf_section("Tests", test_rows)

            # Assignments: status is specific to both assignment and student.
            assignment_rows = []
            statuses = self.assignment_status
            for _, item in self.assignments.iterrows():
                item_id = pdf_value(item.get("Assignment_ID"), "")
                if not item_id:
                    continue

                status_text = "No status recorded"
                if not statuses.empty and {"Assignment_ID", "Student_ID"}.issubset(statuses.columns):
                    matched_status = statuses[
                        statuses["Assignment_ID"].astype(str).str.strip().eq(item_id)
                        & statuses["Student_ID"].astype(str).str.strip().str.upper().eq(
                            str(self.current_student_id).strip().upper()
                        )
                    ]
                    if not matched_status.empty:
                        status_text = pdf_value(matched_status.iloc[0].get("Status"), status_text)

                result = find_student_result(item_id, {"assignment", "assignments"})
                if result is not None:
                    obtained = pdf_value(result.get("Obtained_Marks"))
                    grade_status = pdf_value(result.get("Grade"), status_text)
                elif not statuses.empty and {"Assignment_ID", "Student_ID"}.issubset(statuses.columns):
                    matched_status = statuses[
                        statuses["Assignment_ID"].astype(str).str.strip().eq(item_id)
                        & statuses["Student_ID"].astype(str).str.strip().str.upper().eq(
                            str(self.current_student_id).strip().upper()
                        )
                    ]
                    obtained = pdf_value(matched_status.iloc[0].get("Obtained_Marks")) if not matched_status.empty else "?"
                    grade_status = status_text
                else:
                    obtained, grade_status = "?", status_text

                assignment_rows.append([
                    item_id,
                    pdf_value(item.get("Title")),
                    pdf_date(item.get("Due_Date")),
                    pdf_value(item.get("Total_Marks")),
                    obtained,
                    grade_status,
                ])
            add_academic_pdf_section("Assignments", assignment_rows)

            # Presentations are recorded as student-specific marks entries.
            presentation_rows = []
            if not self.current_marks.empty and "Type" in self.current_marks.columns:
                presentations = self.current_marks[
                    self.current_marks["Type"].astype(str).str.strip().str.lower().eq("presentation")
                ]
                for _, result in presentations.iterrows():
                    presentation_rows.append([
                        pdf_value(result.get("Assessment_ID")),
                        pdf_value(result.get("Topic")),
                        pdf_date(result.get("Assessment_Date")),
                        pdf_value(result.get("Total_Marks")),
                        pdf_value(result.get("Obtained_Marks")),
                        pdf_value(result.get("Grade")),
                    ])
            add_academic_pdf_section("Presentations", presentation_rows)

            # Exams: show exam details without fabricating a student result.
            exam_rows = []
            for _, item in self.exams.iterrows():
                item_id = pdf_value(item.get("Exam_ID"), "")
                if not item_id:
                    continue
                result = find_student_result(item_id, {"exam", "exams", "examination"})
                exam_rows.append([
                    item_id,
                    pdf_value(item.get("Title")),
                    pdf_date(item.get("Exam_Date")),
                    pdf_value(item.get("Total_Marks")),
                    pdf_value(result.get("Obtained_Marks")) if result is not None else "?",
                    pdf_value(result.get("Grade")) if result is not None else "No result recorded",
                ])
            add_academic_pdf_section("Exams", exam_rows)

            # Footer
            # ------------------------------------------------

            story.append(
                Paragraph(
                    "Generated by ClassIQ AI Student 360 Profile",
                    ParagraphStyle(
                        "Footer",
                        parent=styles["Normal"],
                        fontSize=8,
                        textColor=colors.HexColor(
                            "#64748b"
                        ),
                        alignment=TA_CENTER
                    )
                )
            )

            doc.build(
                story
            )

            messagebox.showinfo(
                "PDF Export Successful",
                f"Student 360 PDF generated successfully:\n\n{output_path}"
            )

        except Exception as exc:

            messagebox.showerror(
                "PDF Export Error",
                f"Could not generate PDF:\n\n{exc}"
            )


    # --------------------------------------------------------
    # ASSESSMENT CRUD
    # --------------------------------------------------------

    def _calculate_assessment_grade(self, percentage):
        percentage = float(percentage)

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

    def _save_marks_sheet_atomically(self):
        """Safely save 08_Marks using a staged workbook and atomic replacement."""
        import os
        import tempfile
        from shutil import copy2
        from datetime import datetime
        from openpyxl import load_workbook

        workbook_path = Path(EXCEL_FILE).resolve()
        if not workbook_path.is_file():
            raise FileNotFoundError(f"Workbook not found: {workbook_path}")

        source_book = None
        check_book = None
        staged_path = None

        try:
            source_book = load_workbook(
                workbook_path, read_only=True, data_only=False
            )
            original_sheet_names = list(source_book.sheetnames)
            source_book.close()
            source_book = None

            if "08_Marks" not in original_sheet_names:
                raise ValueError("Required 08_Marks worksheet is missing.")

            fd, temp_name = tempfile.mkstemp(
                prefix="classiq_marks_delete_",
                suffix=".xlsx",
                dir=str(workbook_path.parent),
            )
            os.close(fd)
            staged_path = Path(temp_name)
            copy2(workbook_path, staged_path)

            with pd.ExcelWriter(
                staged_path,
                engine="openpyxl",
                mode="a",
                if_sheet_exists="replace",
            ) as writer:
                self.marks.to_excel(
                    writer, sheet_name="08_Marks", index=False
                )

            check_book = load_workbook(
                staged_path, read_only=True, data_only=True
            )
            if list(check_book.sheetnames) != original_sheet_names:
                raise ValueError(
                    "Workbook sheet structure changed during Marks save."
                )

            check_sheet = check_book["08_Marks"]
            rows = check_sheet.iter_rows(values_only=True)
            saved_headers = list(next(rows, ()))
            expected_headers = [str(column) for column in self.marks.columns]

            if saved_headers != expected_headers:
                raise ValueError("Saved Marks headers failed verification.")

            saved_count = sum(1 for _ in rows)
            if saved_count != len(self.marks):
                raise ValueError(
                    f"Saved Marks row count mismatch: expected {len(self.marks)}, "
                    f"found {saved_count}."
                )

            check_book.close()
            check_book = None

            # The calling delete flow already made a workbook safety backup.
            # Keep this helper scoped to save verification and atomic replacement.
            os.replace(staged_path, workbook_path)
            staged_path = None

        finally:
            if source_book is not None:
                source_book.close()
            if check_book is not None:
                check_book.close()
            if staged_path is not None:
                try:
                    staged_path.unlink(missing_ok=True)
                except OSError:
                    pass

    def _save_marks_sheet(self):
        """Save the current marks dataframe back to Excel."""

        with pd.ExcelWriter(
            EXCEL_FILE,
            engine="openpyxl",
            mode="a",
            if_sheet_exists="replace"
        ) as writer:
            self.marks.to_excel(
                writer,
                sheet_name="08_Marks",
                index=False
            )

    def _refresh_after_assessment_change(self):
        """Reload marks data and refresh the current profile."""

        self.marks = pd.read_excel(
            EXCEL_FILE,
            sheet_name="08_Marks"
        )

        if getattr(self, "current_student_id", None):
            selected_student = (
                f"{self.current_student_id} - "
                f"{self.current_student.get('Name', '')}"
            )

            self.student_combo.set(selected_student)
            self.load_profile()

    def _open_assessment_dialog(self, mode="add", row_data=None, forced_type=None):
        """Open the Add/Edit Assessment dialog."""

        dialog = tk.Toplevel(self.root)
        dialog.title(
            "Add Assessment"
            if mode == "add"
            else "Edit Assessment"
        )
        dialog.geometry("470x650")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        dialog.configure(bg="#f8fafc")

        card = tk.Frame(
            dialog,
            bg="white",
            bd=0
        )
        card.pack(
            fill="both",
            expand=True,
            padx=18,
            pady=18
        )

        title = (
            "ADD ASSESSMENT"
            if mode == "add"
            else "EDIT ASSESSMENT"
        )

        tk.Label(
            card,
            text=title,
            bg="white",
            fg="#172033",
            font=("Segoe UI Semibold", 14)
        ).pack(
            anchor="w",
            padx=20,
            pady=(20, 4)
        )

        tk.Label(
            card,
            text="Enter assessment details below.",
            bg="white",
            fg="#64748b",
            font=("Segoe UI", 9)
        ).pack(
            anchor="w",
            padx=20,
            pady=(0, 18)
        )

        form = tk.Frame(
            card,
            bg="white"
        )
        form.pack(
            fill="x",
            padx=20
        )

        is_presentation = (
            str(forced_type or "").strip().lower() == "presentation"
        )

        fields = [
            ("Assessment ID", "Assessment_ID"),
            ("Type", "Type"),
            ("Topic", "Topic"),
            ("Total Marks", "Total_Marks"),
            ("Obtained Marks", "Obtained_Marks"),
            ("Assessment Date", "Assessment_Date"),
            ("Teacher Remarks", "Remarks")
        ] if is_presentation else [
            ("Assessment ID", "Assessment_ID"),
            ("Subject", "Subject"),
            ("Topic", "Topic"),
            ("Total Marks", "Total_Marks"),
            ("Obtained Marks", "Obtained_Marks"),
            ("Assessment Date", "Assessment_Date"),
            ("Teacher Remarks", "Remarks")
        ]

        entries = {}

        for label_text, key in fields:

            tk.Label(
                form,
                text=label_text,
                bg="white",
                fg="#475569",
                font=("Segoe UI Semibold", 9)
            ).pack(
                anchor="w",
                pady=(0, 4)
            )

            if key == "Remarks":
                entry = ttk.Combobox(
                    form,
                    width=40,
                    values=(
                        "Weak",
                        "Needs Improvement",
                        "Good",
                        "Nice",
                        "Very Good",
                        "Excellent"
                    )
                )
            else:
                entry = ttk.Entry(
                    form,
                    width=42
                )

            entry.pack(
                fill="x",
                pady=(0, 11)
            )

            entries[key] = entry

        if row_data is not None and (
            mode == "edit" or forced_type is not None
        ):

            for key, entry in entries.items():

                value = row_data.get(key, "")

                if pd.isna(value):
                    value = ""

                if key == "Assessment_Date":
                    try:
                        value = pd.to_datetime(
                            value
                        ).strftime("%Y-%m-%d")
                    except Exception:
                        value = ""

                entry.insert(
                    0,
                    str(value)
                )

        elif self.current_student is not None:

            entries["Assessment_ID"].focus_set()

        if forced_type is not None and is_presentation:
            type_entry = entries["Type"]
            type_entry.configure(state="normal")
            type_entry.delete(0, "end")
            type_entry.insert(0, str(forced_type))
            type_entry.configure(state="readonly")

        def save_record():

            assessment_id = (
                entries["Assessment_ID"].get().strip()
            )

            if is_presentation:
                assessment_type = entries["Type"].get().strip()
                subject = ""
            else:
                subject = entries["Subject"].get().strip()
                if forced_type is not None:
                    assessment_type = str(forced_type).strip()
                elif mode == "edit" and row_data is not None:
                    assessment_type = str(row_data.get("Type", "Assessment")).strip()
                else:
                    assessment_type = "Assessment"

            topic = entries["Topic"].get().strip()

            total_text = (
                entries["Total_Marks"].get().strip()
            )

            obtained_text = (
                entries["Obtained_Marks"].get().strip()
            )

            assessment_date = (
                entries["Assessment_Date"].get().strip()
            )

            remarks = entries["Remarks"].get().strip()

            if not assessment_id:
                messagebox.showwarning(
                    "Assessment ID Required",
                    "Please enter an Assessment ID.",
                    parent=dialog
                )
                return

            if is_presentation and not assessment_type:
                messagebox.showwarning(
                    "Type Required",
                    "Presentation type is required.",
                    parent=dialog
                )
                return

            if not is_presentation and not subject:
                messagebox.showwarning(
                    "Subject Required",
                    "Please enter the subject.",
                    parent=dialog
                )
                return

            if not topic:
                messagebox.showwarning(
                    "Topic Required",
                    "Please enter the assessment topic.",
                    parent=dialog
                )
                return

            try:
                total_marks = float(total_text)
                obtained_marks = float(obtained_text)
            except ValueError:
                messagebox.showwarning(
                    "Invalid Marks",
                    "Total Marks and Obtained Marks must be numbers.",
                    parent=dialog
                )
                return

            if total_marks <= 0:
                messagebox.showwarning(
                    "Invalid Total Marks",
                    "Total Marks must be greater than zero.",
                    parent=dialog
                )
                return

            if obtained_marks < 0:
                messagebox.showwarning(
                    "Invalid Obtained Marks",
                    "Obtained Marks cannot be negative.",
                    parent=dialog
                )
                return

            if obtained_marks > total_marks:
                messagebox.showwarning(
                    "Invalid Marks",
                    "Obtained Marks cannot exceed Total Marks.",
                    parent=dialog
                )
                return

            if assessment_date:

                parsed_date = pd.to_datetime(
                    assessment_date,
                    errors="coerce"
                )

                if pd.isna(parsed_date):
                    messagebox.showwarning(
                        "Invalid Date",
                        "Use date format YYYY-MM-DD.",
                        parent=dialog
                    )
                    return

                assessment_date = parsed_date.strftime(
                    "%Y-%m-%d"
                )

            else:
                assessment_date = pd.NaT

            student_id = str(
                self.current_student_id
            )

            duplicate = self.marks[
                (
                    self.marks["Assessment_ID"]
                    .astype(str)
                    .str.upper()
                    == assessment_id.upper()
                )
                &
                (
                    self.marks["Student_ID"]
                    .astype(str)
                    .str.upper()
                    == student_id.upper()
                )
            ]

            if mode == "edit" and row_data is not None:

                old_id = str(
                    row_data.get("Assessment_ID", "")
                ).strip()

                target_mask = (
                    self.marks["Assessment_ID"].astype(str).str.strip().eq(old_id)
                    & self.marks["Student_ID"].astype(str).str.strip().eq(student_id.strip())
                )

                if forced_type is not None:
                    target_mask &= (
                        self.marks["Type"].astype(str).str.strip().str.lower()
                        == str(forced_type).strip().lower()
                    )

                target_indices = self.marks.index[target_mask]
                duplicate = duplicate.loc[
                    ~duplicate.index.isin(target_indices)
                ]

            if not duplicate.empty:
                messagebox.showwarning(
                    "Duplicate Assessment",
                    "This Assessment ID already exists for this student.",
                    parent=dialog
                )
                return

            percentage = round(
                (obtained_marks / total_marks) * 100,
                2
            )

            grade = self._calculate_assessment_grade(
                percentage
            )

            # Preserve in-memory data so a failed save can be rolled back.
            original_marks = self.marks.copy(deep=True)

            # Keep older workbooks compatible with the Remarks field.
            if "Remarks" not in self.marks.columns:
                self.marks["Remarks"] = ""

            if mode == "add":

                new_record = {
                    "Assessment_ID": assessment_id,
                    "Student_ID": student_id,
                    "Name": self.current_student["Name"],
                    "Type": assessment_type,
                    "Subject": subject if not is_presentation else "",
                    "Topic": topic,
                    "Total_Marks": total_marks,
                    "Obtained_Marks": obtained_marks,
                    "Percentage": percentage,
                    "Grade": grade,
                    "Assessment_Date": assessment_date,
                    "Remarks": remarks
                }

                self.marks = pd.concat(
                    [
                        self.marks,
                        pd.DataFrame([new_record])
                    ],
                    ignore_index=True
                )

            else:

                old_id = str(row_data.get("Assessment_ID", "")).strip()
                mask = (
                    self.marks["Assessment_ID"].astype(str).str.strip().eq(old_id)
                    & self.marks["Student_ID"].astype(str).str.strip().eq(student_id.strip())
                )

                if forced_type is not None:
                    mask &= (
                        self.marks["Type"].astype(str).str.strip().str.lower()
                        == str(forced_type).strip().lower()
                    )

                if int(mask.sum()) != 1:
                    messagebox.showerror(
                        "Record Selection Error",
                        "The selected assessment could not be matched to exactly one record. No changes were saved.",
                        parent=dialog
                    )
                    return

                self.marks.loc[mask, "Assessment_ID"] = assessment_id
                if is_presentation:
                    self.marks.loc[mask, "Type"] = assessment_type
                else:
                    if "Subject" not in self.marks.columns:
                        self.marks["Subject"] = ""
                    self.marks.loc[mask, "Subject"] = subject

                self.marks.loc[mask, "Topic"] = topic
                self.marks.loc[mask, "Total_Marks"] = total_marks
                self.marks.loc[mask, "Obtained_Marks"] = obtained_marks
                self.marks.loc[mask, "Percentage"] = percentage
                self.marks.loc[mask, "Grade"] = grade
                self.marks.loc[mask, "Assessment_Date"] = assessment_date

                # Do not erase existing remarks if the edit form did not
                # provide them (for example, an older selection payload).
                if remarks:
                    self.marks.loc[mask, "Remarks"] = remarks

            try:

                self._save_marks_sheet()

            except Exception as exc:

                self.marks = original_marks

                messagebox.showerror(
                    "Save Error",
                    f"Could not save assessment. In-memory changes were rolled back:\n\n{exc}",
                    parent=dialog
                )
                return

            dialog.destroy()

            messagebox.showinfo(
                "Assessment Saved",
                f"{assessment_id} saved successfully.\n\n"
                f"Result: {obtained_marks:g}/{total_marks:g} "
                f"({percentage:.2f}%) - Grade {grade}"
            )

            self._refresh_after_assessment_change()

        button_frame = tk.Frame(
            card,
            bg="white"
        )
        button_frame.pack(
            fill="x",
            padx=20,
            pady=(8, 20)
        )

        tk.Button(
            button_frame,
            text="Save Assessment",
            command=save_record, bg="#0f766e", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(
            side="left",
            padx=(0, 8)
        )

        tk.Button(
            button_frame,
            text="Cancel",
            command=dialog.destroy, bg="#475569", fg="white", activeforeground="white", relief="flat", cursor="hand2", padx=12, pady=7, font=("Segoe UI", 9, "bold")
        ).pack(
            side="left"
        )

    def _add_assessment(self):

        if not getattr(self, "current_student_id", None):
            messagebox.showwarning(
                "Student Required",
                "Please load a student profile first."
            )
            return

        self._open_assessment_dialog(
            mode="add"
        )

    def _get_selected_assessment_row(self):

        selection = self.marks_tree.selection()

        if not selection:
            messagebox.showwarning(
                "Assessment Required",
                "Please select an assessment row first."
            )
            return None

        values = self.marks_tree.item(
            selection[0],
            "values"
        )

        if not values:
            return None

        assessment_id = str(
            values[0]
        ).strip()

        rows = self.marks[
            (
                self.marks["Assessment_ID"]
                .astype(str)
                .str.strip()
                == assessment_id
            )
            &
            (
                self.marks["Student_ID"]
                .astype(str)
                .str.strip()
                == str(self.current_student_id)
            )
        ]

        if rows.empty:
            messagebox.showerror(
                "Assessment Not Found",
                "The selected assessment could not be found."
            )
            return None

        return rows.iloc[0].copy()

    def _edit_selected_assessment(self):

        row = self._get_selected_assessment_row()

        if row is None:
            return

        self._open_assessment_dialog(
            mode="edit",
            row_data=row
        )

    def _delete_selected_assessment(self):
        """Archive the selected assessment before removing its marks row."""
        row = self._get_selected_assessment_row()
        if row is None:
            return

        assessment_id = str(row.get("Assessment_ID", "") or "").strip()
        student_value = row.get("Student_ID", "")
        if pd.isna(student_value) or not str(student_value).strip():
            student_value = getattr(self, "current_student_id", "")
        student_id = str(student_value or "").strip().upper()

        name_value = row.get("Name", "")
        student_name = "" if pd.isna(name_value) else str(name_value)

        confirmed = messagebox.askyesno(
            "Move Assessment to Recycle Bin",
            f"Move assessment '{assessment_id}' for "
            f"{student_name or student_id} to the Recycle Bin?\n\n"
            "The archived record can be restored later.",
            icon="warning",
            parent=self.root
        )
        if not confirmed:
            return

        previous = self.marks.copy(deep=True)
        archive_entry = None

        mask = (
            self.marks["Assessment_ID"].astype(str).str.strip()
            == assessment_id
        ) & (
            self.marks["Student_ID"].astype(str).str.strip().str.upper()
            == student_id
        )

        match_count = int(mask.sum())
        if match_count != 1:
            messagebox.showerror(
                "Assessment Match Error",
                f"Expected exactly one matching assessment row; found {match_count}. "
                "No record was deleted. Resolve duplicate records first.",
                parent=self.root
            )
            return

        archive_entry = None
        try:
            from shutil import copy2
            from recycle_bin import (
                archive_generic_record,
                record_recycle_bin_activity,
            )

            project_root = Path(__file__).resolve().parents[2]
            backup_dir = project_root / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            backup_path = backup_dir / (
                f"SMARTCLASS_AI_before_assessment_delete_"
                f"{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
            )
            copy2(Path(EXCEL_FILE), backup_path)

            source_row = self.marks.loc[mask].iloc[0]
            values = []
            for value in source_row.tolist():
                if pd.isna(value):
                    values.append(None)
                elif hasattr(value, "to_pydatetime"):
                    values.append(value.to_pydatetime())
                elif hasattr(value, "item"):
                    values.append(value.item())
                else:
                    values.append(value)

            archive_entry = archive_generic_record(
                "marks",
                "08_Marks",
                student_id,
                student_name,
                list(self.marks.columns),
                values,
            )

            self.marks = self.marks.loc[~mask].copy()
            self._save_marks_sheet_atomically()

        except Exception as error:
            try:
                _discard_profile_archive(archive_entry)
            except Exception:
                pass
            self.marks = previous
            messagebox.showerror(
                "Marks Save Failed",
                "The active workbook was not replaced, so the assessment remains active. "
                "Temporary archive cleanup was attempted.\n\n"
                f"{error}",
                parent=self.root
            )
            return

        log_warning = ""
        try:
            record_recycle_bin_activity(
                "Assessment Moved to Recycle Bin",
                "Success",
                f"{student_id} - {assessment_id} - {student_name}",
            )
        except Exception as log_error:
            log_warning = f" Audit log warning: {log_error}"

        messagebox.showinfo(
            "Assessment Archived",
            f"{assessment_id} was moved to the Recycle Bin."
            + log_warning,
            parent=self.root
        )
        self._refresh_after_assessment_change()




# ------------------------------------------------------------
# OPEN STUDENT PROFILE
# ------------------------------------------------------------



def _archive_profile_record(record_type, sheet_name, row, student_id="", student_name=""):
    """Create a workbook backup and archive one row before deletion."""
    from pathlib import Path
    from shutil import copy2
    from datetime import datetime
    from recycle_bin import archive_generic_record

    workbook_path = Path(EXCEL_FILE).resolve()
    if not workbook_path.is_file():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    project_root = Path(__file__).resolve().parents[2]
    backup_dir = project_root / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup_path = backup_dir / (
        f"SMARTCLASS_AI_before_{record_type}_delete_{timestamp}.xlsx"
    )
    copy2(workbook_path, backup_path)

    headers = [str(column) for column in row.index]
    values = []

    for value in row.tolist():
        try:
            if pd.isna(value):
                values.append(None)
                continue
        except (TypeError, ValueError):
            pass

        if hasattr(value, "to_pydatetime"):
            value = value.to_pydatetime()
        elif hasattr(value, "item"):
            try:
                value = value.item()
            except (ValueError, TypeError):
                pass

        values.append(value)

    entry = archive_generic_record(
        record_type,
        sheet_name,
        str(student_id or ""),
        str(student_name or ""),
        headers,
        values,
    )
    return entry, backup_path.name


def _discard_profile_archive(entry):
    """Remove an archive only when the active-sheet save explicitly failed."""
    if entry:
        from recycle_bin import discard_recycle_bin_entry
        discard_recycle_bin_entry(entry)


def _log_profile_recycle_action(action, details):
    """Log a completed operation without hiding a successful data save."""
    try:
        from recycle_bin import record_recycle_bin_activity
        record_recycle_bin_activity(action, "Success", details)
        return ""
    except Exception as error:
        return f" Audit-log warning: {error}"




class ExaminationCenterWindow(StudentProfileWindow):
    """Independent Examination Center reusing the existing exam workflows."""

    def _build_ui(self):
        header = tk.Frame(self.root, bg="#172554", height=100)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header, text="ClassIQ AI", bg="#172554", fg="white",
            font=("Segoe UI", 21, "bold")
        ).pack(side="left", padx=28, pady=20)

        tk.Label(
            header, text="Examination Center", bg="#172554", fg="#cbd5e1",
            font=("Segoe UI", 12)
        ).pack(side="left", padx=5, pady=25)

        selector = tk.Frame(self.root, bg="#f4f6f8")
        selector.pack(fill="x", padx=20, pady=12)

        tk.Label(
            selector, text="Student Results:", bg="#f4f6f8",
            fg="#172033", font=("Segoe UI Semibold", 10)
        ).pack(side="left")

        student_values = [
            f"{str(row.get('Student_ID', '')).strip()} - "
            f"{str(row.get('Name', '')).strip()}"
            for _, row in self.students.iterrows()
        ]

        self.student_combo = ttk.Combobox(
            selector, state="readonly", width=35,
            values=student_values
        )
        self.student_combo.pack(side="left", padx=10)
        self.student_combo.bind(
            "<<ComboboxSelected>>",
            self._on_exam_student_selected
        )

        tk.Button(
            selector,
            text="Load Student Results",
            command=self._load_exam_student_results,
            bg="#0f766e", fg="white",
            activeforeground="white",
            relief="flat", cursor="hand2",
            padx=14, pady=7,
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(8, 0))

        self.exam_student_status = tk.Label(
            selector, text="Select a student and load results.",
            bg="#f4f6f8", fg="#64748b",
            font=("Segoe UI", 9)
        )
        self.exam_student_status.pack(side="left", padx=10)

        tk.Label(
            selector, text="Exam Month:", bg="#f4f6f8",
            fg="#172033", font=("Segoe UI Semibold", 10)
        ).pack(side="left", padx=(15, 5))

        months = [
            "All Months", "January", "February", "March",
            "April", "May", "June", "July", "August",
            "September", "October", "November", "December"
        ]
        self.month_var = tk.StringVar(value="All Months")
        self.month_combo = ttk.Combobox(
            selector, textvariable=self.month_var,
            state="readonly", width=16, values=months
        )
        self.month_combo.pack(side="left")
        self.month_combo.bind(
            "<<ComboboxSelected>>",
            lambda event: self._populate_exams()
        )

        content_shell = tk.Frame(self.root, bg="#f4f6f8")
        content_shell.pack(fill="both", expand=True, padx=18, pady=(0, 15))

        self.content_canvas = tk.Canvas(
            content_shell, bg="#f4f6f8",
            highlightthickness=0, borderwidth=0
        )
        content_scroll = ttk.Scrollbar(
            content_shell, orient="vertical",
            command=self.content_canvas.yview
        )
        self.content_canvas.configure(
            yscrollcommand=content_scroll.set
        )

        content_scroll.pack(side="right", fill="y")
        self.content_canvas.pack(side="left", fill="both", expand=True)

        self.content = tk.Frame(self.content_canvas, bg="#f4f6f8")
        self.content_window = self.content_canvas.create_window(
            (0, 0), window=self.content, anchor="nw"
        )

        self.content.bind(
            "<Configure>",
            lambda event: self.content_canvas.configure(
                scrollregion=self.content_canvas.bbox("all")
            )
        )
        self.content_canvas.bind(
            "<Configure>",
            lambda event: self.content_canvas.itemconfigure(
                self.content_window, width=event.width
            )
        )

        def _wheel_scroll(event):
            if getattr(event, "delta", 0):
                self.content_canvas.yview_scroll(
                    int(-event.delta / 120), "units"
                )
            elif getattr(event, "num", None) == 4:
                self.content_canvas.yview_scroll(-3, "units")
            elif getattr(event, "num", None) == 5:
                self.content_canvas.yview_scroll(3, "units")
            return "break"

        def _enable_wheel(event=None):
            self.content_canvas.bind_all("<MouseWheel>", _wheel_scroll)
            self.content_canvas.bind_all("<Button-4>", _wheel_scroll)
            self.content_canvas.bind_all("<Button-5>", _wheel_scroll)

        def _disable_wheel(event=None):
            self.content_canvas.unbind_all("<MouseWheel>")
            self.content_canvas.unbind_all("<Button-4>")
            self.content_canvas.unbind_all("<Button-5>")

        self.content_canvas.bind("<Enter>", _enable_wheel)
        self.content_canvas.bind("<Leave>", _disable_wheel)
        self.content.bind("<Enter>", _enable_wheel)
        self.content.bind("<Leave>", _disable_wheel)

        self._build_exams_section()
        self._populate_exams()

    def _on_exam_student_selected(self, event=None):
        # Clear old student's rows immediately; loading is explicit.
        if hasattr(self, "exam_results_tree"):
            self.exam_results_tree.delete(
                *self.exam_results_tree.get_children()
            )
        self.current_student_id = None
        self.current_student = None

        if hasattr(self, "exam_student_status"):
            self.exam_student_status.config(
                text="Press Load Student Results."
            )

    def _load_exam_student_results(self):
        selected = self.student_combo.get().strip()
        student_id = selected.split(" - ", 1)[0].strip()

        matches = self.students[
            self.students["Student_ID"].fillna("").astype(str).str.strip().eq(student_id)
        ]

        if matches.empty:
            self.current_student_id = None
            self.current_student = None
            self.exam_results_tree.delete(
                *self.exam_results_tree.get_children()
            )
            self.exam_student_status.config(
                text="Please select a valid student."
            )
            return

        self.current_student_id = student_id
        self.current_student = matches.iloc[0].to_dict()

        self._refresh_institution_exam_results()

        count = len(self.exam_results_tree.get_children())
        student_name = str(self.current_student.get("Name", student_id))
        self.exam_student_status.config(
            text=f"{student_name}: {count} exam result(s) loaded."
        )

    def _close_window(self):
        try:
            parent = self.root.master
            if parent is not None:
                parent.deiconify()
                parent.lift()
                parent.focus_force()
        except Exception:
            pass
        try:
            self.root.destroy()
        except tk.TclError:
            pass


class ReportCardCenterWindow(StudentProfileWindow):
    """Independent Report Card Center reusing the existing marksheet generator."""

    def _build_ui(self):
        from pathlib import Path

        theme_file = Path(__file__).resolve().parents[2] / "data" / "classiq_theme.txt"
        try:
            current_theme = theme_file.read_text(encoding="utf-8").strip().lower()
        except Exception:
            current_theme = "light"

        if current_theme not in ("light", "dark"):
            current_theme = "light"

        if current_theme == "dark":
            window_bg = "#0B1220"
            header_bg = "#111C2E"
            header_fg = "#E2E8F0"
            muted_fg = "#A7B4C8"
            panel_bg = "#111C2E"
            border_color = "#334155"
        else:
            window_bg = "#F1F5F9"
            header_bg = "#F8FAFC"
            header_fg = "#172033"
            muted_fg = "#64748B"
            panel_bg = "#FFFFFF"
            border_color = "#DBE2EA"

        self.root.configure(bg=window_bg)

        header = tk.Frame(self.root, bg=header_bg, height=105)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header, text="ClassIQ AI", bg=header_bg, fg=header_fg,
            font=("Segoe UI", 21, "bold")
        ).pack(side="left", padx=28, pady=20)

        tk.Label(
            header, text="Report Card / Marksheet Center",
            bg=header_bg, fg=muted_fg, font=("Segoe UI", 12)
        ).pack(side="left", padx=5, pady=25)

        panel = tk.Frame(
            self.root, bg=panel_bg,
            highlightbackground=border_color, highlightthickness=1
        )
        panel.pack(fill="x", padx=35, pady=30)

        tk.Label(
            panel, text="SELECT STUDENT",
            bg=panel_bg, fg=header_fg,
            font=("Segoe UI", 13, "bold")
        ).pack(anchor="w", padx=22, pady=(22, 12))

        student_values = [
            f"{str(row.get('Student_ID', '')).strip()} - "
            f"{str(row.get('Name', '')).strip()}"
            for _, row in self.students.iterrows()
        ]

        self.student_combo = ttk.Combobox(
            panel, state="readonly", width=48,
            values=student_values
        )
        self.student_combo.pack(anchor="w", padx=22, pady=(0, 18))

        tk.Button(
            panel, text="Generate Report Card / Marksheet",
            command=self._generate_selected_report_card,
            bg="#7c3aed", fg="white",
            activebackground="#6d28d9", activeforeground="white",
            relief="flat", cursor="hand2",
            font=("Segoe UI", 10, "bold"),
            padx=20, pady=11
        ).pack(anchor="w", padx=22, pady=(0, 22))

    def _generate_selected_report_card(self):
        selected = self.student_combo.get().strip()
        if not selected or " - " not in selected:
            messagebox.showwarning(
                "Select Student",
                "Please select a student first.",
                parent=self.root
            )
            return

        student_id = selected.split(" - ", 1)[0].strip()
        matches = self.students[
            self.students["Student_ID"].fillna("").astype(str).str.strip().eq(student_id)
        ]
        if matches.empty:
            messagebox.showerror(
                "Student Not Found",
                "The selected student could not be found.",
                parent=self.root
            )
            return

        self.current_student_id = student_id
        self.current_student = matches.iloc[0].to_dict()
        self._open_exam_report_card()

    def _close_window(self):
        try:
            parent = self.root.master
            if parent is not None:
                parent.deiconify()
                parent.lift()
                parent.focus_force()
        except Exception:
            pass
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def open_exam_center(root=None):
    window = tk.Toplevel(root) if root is not None else tk.Tk()
    ExaminationCenterWindow(window)
    return window


def open_report_card_center(root=None):
    window = tk.Toplevel(root) if root is not None else tk.Tk()
    ReportCardCenterWindow(window)
    return window


def open_student_profile(root=None, student_id=None):
    """Open Student 360, optionally selecting a specific Student ID."""

    def select_requested_student(profile):
        if student_id is None:
            return

        target_id = str(student_id).strip()
        if "Student_ID" not in profile.students.columns:
            raise ValueError(
                "Student 360 data does not contain a Student_ID column."
            )

        identifiers = (
            profile.students["Student_ID"]
            .astype(str)
            .str.strip()
            .str.lower()
        )
        matched_rows = profile.students.loc[
            identifiers.eq(target_id.lower())
        ]

        if matched_rows.empty:
            raise ValueError(
                f"Student ID '{target_id}' was not found in Student 360 data."
            )

        selected = matched_rows.iloc[0]
        actual_id = str(selected.get("Student_ID", "")).strip()
        raw_name = selected.get("Name", "")

        try:
            if pd.isna(raw_name):
                raw_name = ""
        except (TypeError, ValueError):
            pass

        student_name = str(raw_name).strip()
        profile.student_combo.set(f"{actual_id} - {student_name}")
        profile.load_profile()

    if root is not None:
        profile_window = tk.Toplevel(root)
        try:
            profile = StudentProfileWindow(profile_window)
            select_requested_student(profile)
        except Exception:
            try:
                profile_window.destroy()
            except tk.TclError:
                pass
            raise
        return profile_window

    root = tk.Tk()
    try:
        profile = StudentProfileWindow(root)
        select_requested_student(profile)
        root.mainloop()
    except Exception:
        try:
            root.destroy()
        except tk.TclError:
            pass
        raise




