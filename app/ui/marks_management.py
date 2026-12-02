import sys
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, filedialog
from datetime import date
from tkcalendar import DateEntry

# Project root ko Python path mein add karna
PROJECT_ROOT = Path(__file__).resolve().parents[2]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import marks_manager
import student_manager


APP_TITLE = "ClassIQ AI - Marks Management"


class MarksManagement:

    def __init__(self, parent=None, current_user=None):
        self.parent = parent
        self.current_user = current_user

        if parent:
            self.window = tk.Toplevel(parent)
        else:
            self.window = tk.Tk()

        self.window.title(APP_TITLE)
        self.window.geometry("1180x720")
        self.window.minsize(1050, 650)
        self.window.configure(bg="#0f172a")

        self.setup_style()
        self.create_header()
        self.create_scrollable_content()
        self.create_form()
        self.create_summary()
        self.create_table()

        self.load_students()
        self.load_marks()


        self.window.protocol(
            "WM_DELETE_WINDOW",
            self.close_window
        )
        self.window.bind("<Map>", self._on_window_restore)
        self.window.after(150, lambda: self.window.state("zoomed"))

        if not parent:
            self.window.mainloop()

    # =========================================================
    # STYLE
    # =========================================================

    def setup_style(self):

        style = ttk.Style()

        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            "TFrame",
            background="#0f172a"
        )

        style.configure(
            "Card.TFrame",
            background="#1e293b"
        )

        style.configure(
            "Title.TLabel",
            background="#0f172a",
            foreground="#ffffff",
            font=("Segoe UI", 22, "bold")
        )

        style.configure(
            "Subtitle.TLabel",
            background="#0f172a",
            foreground="#94a3b8",
            font=("Segoe UI", 10)
        )

        style.configure(
            "CardTitle.TLabel",
            background="#1e293b",
            foreground="#ffffff",
            font=("Segoe UI", 12, "bold")
        )

        style.configure(
            "Form.TLabel",
            background="#1e293b",
            foreground="#cbd5e1",
            font=("Segoe UI", 9, "bold")
        )

        style.configure(
            "TEntry",
            fieldbackground="#334155",
            foreground="#ffffff",
            insertcolor="#ffffff",
            padding=8
        )

        style.configure(
            "TCombobox",
            fieldbackground="#334155",
            foreground="#ffffff",
            padding=7
        )

        style.map(
            "TCombobox",
            fieldbackground=[
                ("readonly", "#334155")
            ],
            foreground=[
                ("readonly", "#ffffff")
            ]
        )

        style.configure(
            "Primary.TButton",
            background="#2563eb",
            foreground="#ffffff",
            font=("Segoe UI", 10, "bold"),
            padding=(15, 9)
        )

        style.configure(
            "Secondary.TButton",
            background="#334155",
            foreground="#ffffff",
            font=("Segoe UI", 10, "bold"),
            padding=(15, 9)
        )

        style.configure(
            "Treeview",
            background="#1e293b",
            foreground="#e2e8f0",
            fieldbackground="#1e293b",
            rowheight=32,
            font=("Segoe UI", 9)
        )

        style.configure(
            "Treeview.Heading",
            background="#334155",
            foreground="#ffffff",
            font=("Segoe UI", 9, "bold"),
            padding=8
        )

        style.map(
            "Treeview",
            background=[
                ("selected", "#2563eb")
            ],
            foreground=[
                ("selected", "#ffffff")
            ]
        )

    # =========================================================
    # HEADER
    # =========================================================

    def create_header(self):

        header = tk.Frame(
            self.window,
            bg="#0f172a"
        )

        header.pack(
            fill="x",
            padx=25,
            pady=(20, 5)
        )

        left = tk.Frame(
            header,
            bg="#0f172a"
        )

        left.pack(
            side="left"
        )

        ttk.Label(
            left,
            text="Marks Management",
            style="Title.TLabel"
        ).pack(anchor="w")

        ttk.Label(
            left,
            text="Manage assessments, marks, percentages and grades",
            style="Subtitle.TLabel"
        ).pack(
            anchor="w",
            pady=(4, 0)
        )

        tk.Label(
            header,
            text="ClassIQ AI",
            bg="#0f172a",
            fg="#38bdf8",
            font=("Segoe UI", 14, "bold")
        ).pack(
            side="right"
        )

    def create_scrollable_content(self):
        """Create a scrollable content area below the fixed header."""
        self.content_area = tk.Frame(self.window, bg="#0f172a")
        self.content_area.pack(fill="both", expand=True)

        self.content_canvas = tk.Canvas(
            self.content_area,
            bg="#0f172a",
            highlightthickness=0
        )
        self.content_scrollbar = ttk.Scrollbar(
            self.content_area,
            orient="vertical",
            command=self.content_canvas.yview
        )
        self.content_canvas.configure(
            yscrollcommand=self.content_scrollbar.set
        )

        self.content_scrollbar.pack(side="right", fill="y")
        self.content_canvas.pack(side="left", fill="both", expand=True)

        self.content_frame = tk.Frame(
            self.content_canvas,
            bg="#0f172a"
        )
        self._content_window = self.content_canvas.create_window(
            (0, 0),
            window=self.content_frame,
            anchor="nw"
        )

        self.content_frame.bind(
            "<Configure>",
            lambda event: self.content_canvas.configure(
                scrollregion=self.content_canvas.bbox("all")
            )
        )
        self.content_canvas.bind(
            "<Configure>",
            lambda event: self.content_canvas.itemconfigure(
                self._content_window,
                width=event.width
            )
        )

        def _on_content_mousewheel(event):
            try:
                if event.widget.winfo_toplevel() != self.window:
                    return

                # Detect the widget actually under the mouse pointer.
                px, py = self.window.winfo_pointerxy()
                hovered = self.window.winfo_containing(px, py)

                widget = hovered
                while widget is not None:
                    if isinstance(widget, ttk.Treeview):
                        target = widget
                        break
                    if widget == self.content_canvas:
                        target = self.content_canvas
                        break
                    widget = getattr(widget, "master", None)
                else:
                    target = self.content_canvas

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

                target.yview_scroll(units, "units")
                return "break"

            except (tk.TclError, AttributeError):
                return

        self.content_canvas.bind_all("<MouseWheel>", _on_content_mousewheel, add="+")
        self.content_canvas.bind_all("<Button-4>", _on_content_mousewheel, add="+")
        self.content_canvas.bind_all("<Button-5>", _on_content_mousewheel, add="+")

    # =========================================================
    # FORM
    # =========================================================


    def create_form(self):
        card = ttk.Frame(self.content_frame, style="Card.TFrame")
        card.pack(fill="x", padx=25, pady=4)

        ttk.Label(
            card, text="Add Assessment Marks",
            style="CardTitle.TLabel"
        ).grid(row=0, column=0, columnspan=4, sticky="w",
               padx=20, pady=(5, 4))

        fields = [
            ("Assessment ID", "assessment_id", "entry", 20),
            ("Student ID", "student_id", "student", 18),
            ("Student Name", "student_name", "name", 22),
            ("Assessment Type", "assessment_type", "type", 18),
            ("Topic", "topic", "entry", 22),
            ("Total Marks", "total_marks", "entry", 14),
            ("Obtained Marks", "obtained_marks", "entry", 14),
            ("Assessment Date (YYYY-MM-DD)", "assessment_date", "date", 18),
        ]

        for index, (label, attr, kind, width) in enumerate(fields):
            row = 1 if index < 4 else 3
            col = index if index < 4 else index - 4
            ttk.Label(card, text=label, style="Form.TLabel").grid(
                row=row, column=col, sticky="w",
                padx=(20, 8) if col == 0 else 8, pady=2
            )

            if kind == "student":
                widget = ttk.Combobox(card, width=width, state="readonly")
                widget.bind("<<ComboboxSelected>>", self.student_selected)
            elif kind == "name":
                widget = ttk.Entry(card, width=width, state="readonly")
            elif kind == "type":
                widget = ttk.Combobox(
                    card, width=width, state="readonly",
                    values=[
                        "Quiz", "Assignment", "Midterm", "Final",
                        "Test", "Practical", "Project", "Presentation"
                    ]
                )
            elif kind == "date":
                widget = DateEntry(
                    card, width=width, date_pattern="yyyy-mm-dd"
                )
            else:
                widget = ttk.Entry(card, width=width)

            widget.grid(row=row + 1, column=col, sticky="ew",
                        padx=(20, 8) if col == 0 else 8, pady=(0, 4))
            setattr(self, attr, widget)

        ttk.Label(card, text="Teacher Remarks", style="Form.TLabel").grid(
            row=5, column=0, sticky="w", padx=20, pady=(0, 2)
        )
        self.remarks = ttk.Entry(card, width=80)
        self.remarks.grid(
            row=6, column=0, columnspan=4, sticky="ew",
            padx=20, pady=(0, 4)
        )

        button_frame = tk.Frame(card, bg="#1e293b")
        button_frame.grid(
            row=7, column=0, columnspan=4, sticky="e",
            padx=20, pady=(0, 6)
        )

        is_admin = bool(
            self.current_user and self.current_user.get("role") == "admin"
        )

        for text, command, style in [
            ("Save Marks", self.add_marks, "Primary.TButton"),
            ("Edit Selected", self.edit_selected, "Secondary.TButton"),
            ("Delete Selected", self.delete_selected, "Secondary.TButton"),
            ("Export PDF", self.export_pdf, "Secondary.TButton"),
            ("Clear", self.clear_form, "Secondary.TButton"),
            ("Refresh", self.load_marks, "Secondary.TButton"),
            ("? Back to Dashboard", self.back_to_dashboard, "Secondary.TButton"),
        ]:
            if text in ("Edit Selected", "Delete Selected") and not is_admin:
                continue

            ttk.Button(
                button_frame, text=text, command=command, style=style
            ).pack(side="left", padx=5)

        for col in range(4):
            card.columnconfigure(col, weight=1)

    def create_summary(self):

        frame = tk.Frame(
            self.content_frame,
            bg="#0f172a"
        )

        frame.pack(
            fill="x",
            padx=25,
            pady=5
        )

        self.summary_total = self.create_summary_card(
            frame,
            "Total Marks",
            "0"
        )

        self.summary_obtained = self.create_summary_card(
            frame,
            "Obtained Marks",
            "0"
        )

        self.summary_percentage = self.create_summary_card(
            frame,
            "Percentage",
            "0%"
        )

        self.summary_grade = self.create_summary_card(
            frame,
            "Grade",
            "-"
        )

    def create_summary_card(
        self,
        parent,
        title,
        value
    ):

        card = tk.Frame(
            parent,
            bg="#1e293b"
        )

        card.pack(
            side="left",
            fill="x",
            expand=True,
            padx=5
        )

        tk.Label(
            card,
            text=title,
            bg="#1e293b",
            fg="#94a3b8",
            font=("Segoe UI", 9, "bold")
        ).pack(
            anchor="w",
            padx=15,
            pady=(10, 0)
        )

        value_label = tk.Label(
            card,
            text=value,
            bg="#1e293b",
            fg="#38bdf8",
            font=("Segoe UI", 19, "bold")
        )

        value_label.pack(
            anchor="w",
            padx=15,
            pady=(2, 8)
        )

        return value_label

    # =========================================================
    # TABLE
    # =========================================================

    def create_table(self):

        container = ttk.Frame(
            self.content_frame,
            style="Card.TFrame"
        )

        container.pack(
            fill="both",
            expand=True,
            padx=25,
            pady=(10, 20)
        )

        top = tk.Frame(
            container,
            bg="#1e293b"
        )

        top.pack(
            fill="x",
            padx=15,
            pady=(12, 5)
        )

        tk.Label(
            top,
            text="Marks Records",
            bg="#1e293b",
            fg="#ffffff",
            font=("Segoe UI", 12, "bold")
        ).pack(
            side="left"
        )

        tk.Label(
            top,
            text="Search:",
            bg="#1e293b",
            fg="#cbd5e1",
            font=("Segoe UI", 9, "bold")
        ).pack(
            side="left",
            padx=(30, 5)
        )

        self.search_var = tk.StringVar()

        search_entry = ttk.Entry(
            top,
            textvariable=self.search_var,
            width=25
        )

        search_entry.pack(
            side="left"
        )

        self.search_var.trace_add(
            "write",
            lambda *args: self.filter_table()
        )

        table_frame = tk.Frame(
            container,
            bg="#1e293b"
        )

        table_frame.pack(
            fill="both",
            expand=True,
            padx=15,
            pady=10
        )

        columns = (
            "Assessment_ID", "Student_ID", "Name", "Type", "Topic",
            "Total", "Obtained", "Percentage", "Grade", "Date"
        )

        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings"
        )

        headings = {
            "Assessment_ID": "Assessment ID",
            "Student_ID": "Student ID",
            "Name": "Student Name",
            "Type": "Type",
            "Topic": "Topic",
            "Total": "Total",
            "Obtained": "Obtained",
            "Percentage": "Percentage",
            "Grade": "Grade",
            "Date": "Assessment Date"
        }

        widths = {
            "Assessment_ID": 125,
            "Student_ID": 90,
            "Name": 160,
            "Type": 100,
            "Topic": 150,
            "Total": 75,
            "Obtained": 85,
            "Percentage": 100,
            "Grade": 70,
            "Date": 110
        }

        for column in columns:

            self.tree.heading(
                column,
                text=headings[column]
            )

            self.tree.column(
                column,
                width=widths[column],
                anchor="center"
            )

        self.tree.column(
            "Name",
            anchor="w"
        )

        vertical_scrollbar = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.tree.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            table_frame,
            orient="horizontal",
            command=self.tree.xview
        )

        self.tree.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical_scrollbar.grid(row=0, column=1, sticky="ns")
        horizontal_scrollbar.grid(row=1, column=0, sticky="ew")

        self.tree.bind(
            "<<TreeviewSelect>>",
            self.table_selected
        )



    def _get_allowed_students(self):
        students = student_manager.load_students()

        if self.current_user and self.current_user.get("role") == "admin":
            return students

        from app.security.teacher_access import filter_students_for_user
        return filter_students_for_user(students, self.current_user)

    def _get_allowed_student_ids(self):
        students = self._get_allowed_students()

        if hasattr(students, "columns") and "Student_ID" in students.columns:
            return {
                str(value).strip().upper()
                for value in students["Student_ID"].tolist()
                if str(value).strip()
            }

        if isinstance(students, list):
            return {
                str(row.get("Student_ID", "")).strip().upper()
                for row in students
                if isinstance(row, dict) and str(row.get("Student_ID", "")).strip()
            }

        return set()

    # =========================================================
    # LOAD STUDENTS
    # =========================================================

    def load_students(self):

        try:

            students = self._get_allowed_students()

            student_ids = []

            if hasattr(students, "iterrows"):

                for _, row in students.iterrows():

                    student_id = str(
                        row.get(
                            "Student_ID",
                            ""
                        )
                    ).strip()

                    if student_id:
                        student_ids.append(
                            student_id
                        )

            elif isinstance(students, list):

                for student in students:

                    if isinstance(student, dict):

                        student_id = str(
                            student.get(
                                "Student_ID",
                                ""
                            )
                        ).strip()

                        if student_id:
                            student_ids.append(
                                student_id
                            )

            student_ids = sorted(
                list(
                    dict.fromkeys(
                        student_ids
                    )
                )
            )

            self.student_id["values"] = student_ids

            print(
                f"Loaded {len(student_ids)} students into Marks Management."
            )

        except Exception as e:

            messagebox.showerror(
                "Student Data Error",
                f"Unable to load students.\n\n{e}"
            )

    # =========================================================
    # LOAD MARKS
    # =========================================================

    def load_marks(self):

        try:

            marks = marks_manager.load_marks()

            if self.current_user and self.current_user.get("role") != "admin":
                allowed_ids = self._get_allowed_student_ids()

                if marks is not None and "Student_ID" in marks.columns:
                    marks = marks[
                        marks["Student_ID"]
                        .astype(str)
                        .str.strip()
                        .str.upper()
                        .isin(allowed_ids)
                    ].copy()
                else:
                    marks = marks.iloc[0:0].copy() if marks is not None else marks

            elif not self.current_user:
                marks = marks.iloc[0:0].copy() if marks is not None else marks

            # Apply Dashboard's global Academic Year before table and summary.
            marks = marks_manager.get_selected_year_marks(marks)

            self.all_marks = marks

            self.filter_table()

            self.update_overall_summary(marks)

        except Exception as e:

            messagebox.showerror(
                "Marks Data Error",
                f"Unable to load marks.\n\n{e}"
            )

    # =========================================================
    # REFRESH TABLE
    # =========================================================


    def refresh_tree(self, marks):
        for item in self.tree.get_children():
            self.tree.delete(item)

        if marks is None:
            return

        try:
            records = marks.to_dict("records")
        except AttributeError:
            records = []

        def display(value):
            if value is None:
                return ""
            try:
                if value != value:
                    return ""
            except Exception:
                pass
            return str(value)

        for row in records:
            percentage = row.get("Percentage", "")
            try:
                percentage = f"{float(percentage):.2f}%"
            except (ValueError, TypeError):
                percentage = display(percentage)

            self.tree.insert("", "end", values=(
                display(row.get("Assessment_ID", "")),
                display(row.get("Student_ID", "")),
                display(row.get("Name", "")),
                display(row.get("Type", "")),
                display(row.get("Topic", "")),
                display(row.get("Total_Marks", "")),
                display(row.get("Obtained_Marks", "")),
                percentage,
                display(row.get("Grade", "")),
                display(row.get("Assessment_Date", "")),
            ))

    def filter_table(self):
        import pandas as pd

        if not hasattr(self, "all_marks") or self.all_marks is None:
            return

        filtered = self.all_marks.copy()


        # Search within the already year-filtered records.
        search_text = self.search_var.get().strip().lower()
        if search_text:
            records = filtered.to_dict("records")
            matched = []
            for row in records:
                row_text = " ".join(
                    str(value).lower() for value in row.values()
                )
                if search_text in row_text:
                    matched.append(row)

            filtered = pd.DataFrame(
                matched, columns=self.all_marks.columns
            )

        self.refresh_tree(filtered)

    def student_selected(
        self,
        event=None
    ):

        student_id = (
            self.student_id
            .get()
            .strip()
        )

        if not student_id:
            return

        try:

            student = student_manager.get_student(
                student_id
            )

            if student:

                name = str(
                    student.get(
                        "Name",
                        ""
                    )
                )

                self.set_entry_value(
                    self.student_name,
                    name
                )

        except Exception as e:

            messagebox.showerror(
                "Student Error",
                str(e)
            )

    def set_entry_value(
        self,
        entry,
        value
    ):

        entry.config(
            state="normal"
        )

        entry.delete(
            0,
            tk.END
        )

        entry.insert(
            0,
            value
        )

        entry.config(
            state="readonly"
        )

    # =========================================================
    # ADD MARKS
    # =========================================================


    def add_marks(self):
        assessment_id = self.assessment_id.get().strip()
        student_id = self.student_id.get().strip()
        student_name = self.student_name.get().strip()

        role = self.current_user.get("role") if self.current_user else None

        if role not in ("admin", "teacher"):
            messagebox.showwarning(
                "Access Denied",
                "A valid Admin or Teacher login is required.",
                parent=self.window
            )
            return

        if role == "teacher" and student_id.strip().upper() not in self._get_allowed_student_ids():
            messagebox.showwarning(
                "Access Denied",
                "You can only save marks for students in your assigned classes.",
                parent=self.window
            )
            return
        assessment_type = self.assessment_type.get().strip()
        topic = self.topic.get().strip()
        date_text = self.assessment_date.get().strip()
        remarks = self.remarks.get().strip()
        total_text = self.total_marks.get().strip()
        obtained_text = self.obtained_marks.get().strip()

        if not assessment_id or not student_id or not assessment_type:
            messagebox.showwarning(
                "Missing Information",
                "Assessment ID, Student ID, and Assessment Type are required."
            )
            return

        if not topic:
            messagebox.showwarning("Missing Information", "Please enter the Topic.")
            self.topic.focus_set()
            return

        if not total_text or not obtained_text:
            messagebox.showwarning(
                "Missing Information", "Enter Total Marks and Obtained Marks."
            )
            return

        try:
            total_marks = float(total_text)
            obtained_marks = float(obtained_text)
        except ValueError:
            messagebox.showerror("Invalid Marks", "Marks must be numeric.")
            return

        if total_marks <= 0 or obtained_marks < 0 or obtained_marks > total_marks:
            messagebox.showerror(
                "Invalid Marks",
                "Total must be greater than zero; obtained marks must be from zero to total."
            )
            return

        try:
            if getattr(self, "_editing_key", None):
                old_assessment_id, old_student_id = self._editing_key

                if (
                    assessment_id.strip().upper() != old_assessment_id
                    or student_id.strip().upper() != old_student_id
                ):
                    messagebox.showwarning(
                        "Record IDs Cannot Change",
                        "While editing, keep the original Assessment ID and Student ID unchanged. "
                        "Clear the form to add a different record."
                    )
                    return

                result = marks_manager.edit_marks(
                    old_assessment_id,
                    old_student_id,
                    assessment_type,
                    topic,
                    total_marks,
                    obtained_marks,
                    date_text or None,
                    remarks
                )
            else:
                result = marks_manager.add_marks(
                    assessment_id,
                    student_id,
                    assessment_type,
                    topic,
                    total_marks,
                    obtained_marks,
                    date_text or None,
                    remarks
                )

            success = result[0] if isinstance(result, tuple) else bool(result)
            message = result[1] if isinstance(result, tuple) and len(result) > 1 else ""

            if not success:
                messagebox.showwarning(
                    "Unable to Add Marks", message or "Marks could not be saved."
                )
                return

            percentage = obtained_marks / total_marks * 100
            grade = marks_manager.calculate_grade(percentage)
            messagebox.showinfo(
                "Success",
                f"Marks saved for {student_name or student_id}: "
                f"{obtained_marks:g}/{total_marks:g} "
                f"({percentage:.2f}%) - Grade {grade}"
            )
            self._editing_key = None
            self.clear_form()
            self.load_marks()
        except Exception as exc:
            messagebox.showerror("Error", f"Unable to add marks.\n\n{exc}")


    def export_pdf(self):
        rows = []
        columns = list(self.tree["columns"])

        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            if values:
                rows.append([str(value) for value in values])

        if not rows:
            messagebox.showinfo(
                "Export PDF",
                "There are no visible records to export."
            )
            return

        output_path = filedialog.asksaveasfilename(
            parent=self.window,
            title="Save Marks Report as PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="ClassIQ_AI_Marks_Report.pdf"
        )
        if not output_path:
            return

        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib.units import mm
            from reportlab.platypus import (
                SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
            )

            headings = [
                str(self.tree.heading(column, "text") or column)
                for column in columns
            ]

            doc = SimpleDocTemplate(
                output_path,
                pagesize=landscape(A4),
                rightMargin=10 * mm,
                leftMargin=10 * mm,
                topMargin=12 * mm,
                bottomMargin=12 * mm
            )

            styles = getSampleStyleSheet()
            content = [
                Paragraph("ClassIQ AI ? Marks Report", styles["Title"]),
                Paragraph(
                    f"Records included: {len(rows)}",
                    styles["Normal"]
                ),
                Spacer(1, 8 * mm)
            ]

            table_data = [headings] + rows
            table = Table(table_data, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f172a")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("LEADING", (0, 0), (-1, -1), 9),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white, colors.HexColor("#f1f5f9")
                ]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))

            content.append(table)
            doc.build(content)

            messagebox.showinfo(
                "PDF Exported",
                f"PDF report saved successfully:\n{output_path}",
                parent=self.window
            )

        except Exception as exc:
            messagebox.showerror(
                "PDF Export Failed",
                f"Could not create the PDF report.\n\n{exc}",
                parent=self.window
            )

    def _get_selected_record(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo(
                "Select a Record",
                "Please select a marks record from the table first.",
                parent=self.window
            )
            return None

        values = self.tree.item(selected[0], "values")
        if not values or len(values) < 10:
            messagebox.showwarning(
                "Invalid Selection",
                "The selected table row is incomplete.",
                parent=self.window
            )
            return None
        return values

    def edit_selected(self):
        if not (self.current_user and self.current_user.get("role") == "admin"):
            messagebox.showwarning(
                "Access Denied", "Only Admin can edit marks.", parent=self.window
            )
            return

        values = self._get_selected_record()
        if values is None:
            return

        assessment_id, student_id = str(values[0]), str(values[1])

        try:
            records = self.all_marks.to_dict("records")
            record = next(
                (
                    row for row in records
                    if str(row.get("Assessment_ID", "")).strip().upper()
                    == assessment_id.strip().upper()
                    and str(row.get("Student_ID", "")).strip().upper()
                    == student_id.strip().upper()
                ),
                None
            )
        except Exception:
            record = None

        if record is None:
            messagebox.showerror(
                "Record Not Found",
                "Could not locate the selected record in the loaded data. Refresh and try again.",
                parent=self.window
            )
            return

        self._editing_key = (
            assessment_id.strip().upper(),
            student_id.strip().upper()
        )

        self.assessment_id.delete(0, tk.END)
        self.assessment_id.insert(0, assessment_id)

        self.student_id.set(student_id)
        self.set_entry_value(self.student_name, str(values[2]))
        self.assessment_type.set(str(values[3]))

        self.topic.delete(0, tk.END)
        self.topic.insert(0, str(values[4]))

        self.total_marks.delete(0, tk.END)
        self.total_marks.insert(0, str(values[5]))

        self.obtained_marks.delete(0, tk.END)
        self.obtained_marks.insert(0, str(values[6]))

        date_text = str(values[9]).strip()
        if date_text:
            try:
                self.assessment_date.set_date(date_text[:10])
            except Exception:
                self.assessment_date.delete(0, tk.END)
                self.assessment_date.insert(0, date_text)

        self.remarks.delete(0, tk.END)
        self.remarks.insert(0, str(record.get("Remarks", "") or ""))

        self.assessment_id.focus_set()

        messagebox.showinfo(
            "Edit Mode",
            "Record loaded into the form. Edit the details and click Save Marks to update it. "
            "Keep Assessment ID and Student ID unchanged.",
            parent=self.window
        )

    def delete_selected(self):
        if not (self.current_user and self.current_user.get("role") == "admin"):
            messagebox.showwarning(
                "Access Denied", "Only Admin can delete marks.", parent=self.window
            )
            return

        values = self._get_selected_record()
        if values is None:
            return

        assessment_id, student_id = str(values[0]), str(values[1])
        student_name = str(values[2])

        confirmed = messagebox.askyesno(
            "Move Marks to Recycle Bin",
            f"Move marks record for {student_name} ({student_id}) to the Recycle Bin?\n\n"
            f"Assessment ID: {assessment_id}\n\n"
            "Only this marks record will be deleted. The student record will not be deleted.",
            icon="warning",
            parent=self.window
        )
        if not confirmed:
            return

        try:
            success, message = marks_manager.delete_marks(
                assessment_id, student_id
            )
            if not success:
                messagebox.showerror(
                    "Delete Failed", message, parent=self.window
                )
                return

            self._editing_key = None
            self.clear_form()
            self.load_marks()
            messagebox.showinfo(
                "Record Deleted", message, parent=self.window
            )
        except Exception as exc:
            messagebox.showerror(
                "Delete Failed",
                f"Could not delete the selected marks record.\n\n{exc}",
                parent=self.window
            )

    def clear_form(self):
        self._editing_key = None
        for attr in (
            "assessment_id", "topic", "total_marks",
            "obtained_marks", "assessment_date", "remarks"
        ):
            widget = getattr(self, attr, None)
            if widget is not None:
                widget.delete(0, tk.END)

        self.student_id.set("")
        self.assessment_type.set("")
        self.set_entry_value(self.student_name, "")
        self.assessment_id.focus_set()

    def table_selected(
        self,
        event=None
    ):

        selected = self.tree.selection()

        if not selected:
            return

        values = self.tree.item(
            selected[0],
            "values"
        )

        if not values:
            return

        student_id = values[1]

        try:

            summary = marks_manager.get_marks_summary(
                student_id
            )

            if summary:

                total = summary.get(
                    "Total_Marks",
                    0
                )

                obtained = summary.get(
                    "Obtained_Marks",
                    0
                )

                percentage = summary.get(
                    "Percentage",
                    0
                )

                grade = summary.get(
                    "Grade",
                    "-"
                )

                self.summary_total.config(
                    text=str(total)
                )

                self.summary_obtained.config(
                    text=str(obtained)
                )

                self.summary_percentage.config(
                    text=f"{float(percentage):.2f}%"
                )

                self.summary_grade.config(
                    text=str(grade)
                )

        except Exception:
            pass

    # =========================================================
    # OVERALL SUMMARY
    # =========================================================

    def update_overall_summary(
        self,
        marks
    ):

        if marks is None:
            return

        try:

            if len(marks) == 0:

                self.summary_total.config(
                    text="0"
                )

                self.summary_obtained.config(
                    text="0"
                )

                self.summary_percentage.config(
                    text="0%"
                )

                self.summary_grade.config(
                    text="-"
                )

                return

            total = marks[
                "Total_Marks"
            ].sum()

            obtained = marks[
                "Obtained_Marks"
            ].sum()

            if total > 0:

                percentage = (
                    obtained / total
                ) * 100

            else:

                percentage = 0

            grade = marks_manager.calculate_grade(
                percentage
            )

            self.summary_total.config(
                text=str(total)
            )

            self.summary_obtained.config(
                text=str(obtained)
            )

            self.summary_percentage.config(
                text=f"{percentage:.2f}%"
            )

            self.summary_grade.config(
                text=str(grade)
            )

        except Exception:
            pass

    # =========================================================
    # CLOSE
    # =========================================================

    def back_to_dashboard(self):

        self.window.destroy()

        if self.parent is not None:
            self.parent.deiconify()
            self.parent.lift()
            self.parent.focus_force()

    def back_to_dashboard(self):

        self.window.destroy()

        if self.parent is not None:
            self.parent.deiconify()
            self.parent.lift()
            self.parent.focus_force()

    def _on_window_restore(self, event=None):
        if event is not None and event.widget is not self.window:
            return
        try:
            self.window.after_idle(self._refresh_table_after_restore)
        except tk.TclError:
            pass

    def _refresh_table_after_restore(self):
        try:
            if self.window.winfo_exists() and hasattr(self, "tree") and hasattr(self, "all_marks"):
                self.filter_table()
                self.window.update_idletasks()
        except tk.TclError:
            pass

    def close_window(self):

        self.window.destroy()


def open_marks_management(parent=None, current_user=None):

    return MarksManagement(parent, current_user=current_user)

if __name__ == "__main__":

    from app.ui.login_window import open_login_window

    login_root = tk.Tk()
    login_root.withdraw()

    def launch_marks_after_login(user):
        login_root.destroy()
        MarksManagement(current_user=user)

    def cancel_standalone_login():
        login_root.destroy()

    open_login_window(
        login_root,
        on_success=launch_marks_after_login,
        on_cancel=cancel_standalone_login
    )

    login_root.mainloop()





