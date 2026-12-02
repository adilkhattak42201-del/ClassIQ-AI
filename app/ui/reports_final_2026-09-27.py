import sys
from pathlib import Path

import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox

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
    TableStyle
)


PROJECT_ROOT = Path(__file__).resolve().parents[2]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


EXCEL_FILE = PROJECT_ROOT / "data" / "SMARTCLASS_AI.xlsx"


def load_data():
    """Load students, attendance and marks from Excel."""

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

    return students, attendance, marks


class ReportsWindow:

    def __init__(self, root):

        self.root = root

        self.root.title(
            "SMARTCLASS AI - Student Reports"
        )

        self.root.geometry("1050x700")
        self.root.resizable(False, False)
        self.root.configure(bg="#f4f6f8")
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(
            "Treeview",
            font=("Segoe UI", 10),
            rowheight=32,
            background="white",
            fieldbackground="white",
            borderwidth=0
        )

        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            padding=10
        )

        style.map(
            "Treeview",
            background=[("selected", "#dbeafe")],
            foreground=[("selected", "#111827")]
        )

        style.configure(
            "TCombobox",
            font=("Segoe UI", 10),
            padding=6
        )

        self.create_ui()
        self.load_students_list()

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

        tk.Label(
            title_frame,
            text="SMARTCLASS AI",
            font=("Segoe UI", 22, "bold"),
            bg="#172554",
            fg="white"
        ).pack(anchor="w")

        tk.Label(
            title_frame,
            text="Student Performance Reports",
            font=("Segoe UI", 10),
            bg="#172554",
            fg="#cbd5e1"
        ).pack(anchor="w")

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
            text=" REPORT SYSTEM ONLINE",
            font=("Segoe UI", 9, "bold"),
            bg="#172554",
            fg="#e2e8f0"
        ).pack(side="left")

        # ----------------------------------------------------
        # Selection area
        # ----------------------------------------------------

        selection = tk.Frame(
            self.root,
            bg="#f4f6f8"
        )

        selection.pack(
            fill="x",
            padx=20,
            pady=15
        )

        tk.Label(
            selection,
            text="Select Student:",
            font=("Segoe UI", 11, "bold"),
            bg="#f4f6f8"
        ).pack(side="left")

        self.student_var = tk.StringVar()

        self.student_combo = ttk.Combobox(
            selection,
            textvariable=self.student_var,
            width=35,
            state="readonly"
        )

        self.student_combo.pack(
            side="left",
            padx=10
        )

        button_frame = tk.Frame(
            selection,
            bg="white"
        )
        button_frame.pack(side="left")

        tk.Button(
            button_frame,
            text="Generate Report",
            font=("Segoe UI", 10, "bold"),
            width=18,
            command=self.generate_report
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
        ).pack(side="left")

        # ----------------------------------------------------
        # KPI Summary Cards
        # ----------------------------------------------------

        self.kpi_frame = tk.Frame(
            self.root,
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
        # Summary
        # ----------------------------------------------------

        summary_frame = tk.LabelFrame(
            self.root,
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
            self.root,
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
            "Total": "Total Marks",
            "Obtained": "Obtained",
            "Percentage": "Percentage",
            "Grade": "Grade"
        }

        widths = {
            "Assessment_ID": 180,
            "Type": 100,
            "Total": 100,
            "Obtained": 100,
            "Percentage": 110,
            "Grade": 80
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

        self.marks_tree.configure(
            yscrollcommand=scrollbar.set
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

        # ----------------------------------------------------
        # Footer
        # ----------------------------------------------------

        tk.Label(
            self.root,
            text="SMARTCLASS AI - Student Report System",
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
                "SMARTCLASS AI - Performance Chart"
            )

            chart_window.geometry("900x600")
            chart_window.configure(
                bg="#f4f6f8"
            )

            tk.Label(
                chart_window,
                text=f"{student_id} - Performance Progress",
                font=("Segoe UI", 16, "bold"),
                bg="#f4f6f8",
                fg="#111827"
            ).pack(
                pady=(18, 4)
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
                pady=(6, 10)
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
                    pady=8
                )

                tk.Label(
                    card,
                    text=label,
                    font=("Segoe UI", 9, "bold"),
                    bg="white",
                    fg="#6b7280"
                ).pack()

                tk.Label(
                    card,
                    text=value,
                    font=("Segoe UI", 13, "bold"),
                    bg="white",
                    fg="#111827"
                ).pack(
                    pady=(3, 0)
                )

                stats_frame.grid_columnconfigure(
                    index,
                    weight=1
                )

            from matplotlib.figure import Figure
            from matplotlib.backends.backend_tkagg import (
                FigureCanvasTkAgg
            )

            figure = Figure(
                figsize=(8.5, 4.8),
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
                (highest_assessment, highest_score),
                xytext=(0, 14),
                textcoords="offset points",
                ha="center",
                fontweight="bold"
            )

            axis.set_title(
                "Assessment Performance"
            )

            axis.set_xlabel(
                "Assessment"
            )

            axis.set_ylabel(
                "Percentage (%)"
            )

            axis.set_ylim(
                0,
                100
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

                axis.legend()

            axis.grid(
                True,
                alpha=0.25
            )

            figure.tight_layout()

            canvas = FigureCanvasTkAgg(
                figure,
                master=chart_window
            )

            canvas.draw()

            canvas.get_tk_widget().pack(
                fill="both",
                expand=True,
                padx=20,
                pady=10
            )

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

            student_values = []

            for _, student in students.iterrows():

                student_id = str(
                    student.get("Student_ID", "")
                ).strip()

                name = str(
                    student.get("Name", "")
                ).strip()

                if student_id:

                    student_values.append(
                        f"{student_id} - {name}"
                    )

            self.student_combo["values"] = (
                student_values
            )

            if student_values:

                self.student_combo.current(0)

        except Exception as error:

            messagebox.showerror(
                "Report Error",
                f"Could not load students.\n\n{error}"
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
            # Clear marks table
            # ------------------------------------------------

            for item in self.marks_tree.get_children():

                self.marks_tree.delete(item)

            # ------------------------------------------------
            # Add marks
            # ------------------------------------------------

            for _, row in student_marks.iterrows():

                self.marks_tree.insert(
                    "",
                    "end",
                    values=(
                        row.get(
                            "Assessment_ID",
                            ""
                        ),
                        row.get(
                            "Type",
                            ""
                        ),
                        row.get(
                            "Total_Marks",
                            ""
                        ),
                        row.get(
                            "Obtained_Marks",
                            ""
                        ),
                        f"{float(row.get('Percentage', 0)):.2f}%",
                        row.get(
                            "Grade",
                            ""
                        )
                    )
                )

        except Exception as error:

            messagebox.showerror(
                "Report Error",
                f"Could not generate report.\n\n{error}"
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

            pdf_path = (
                reports_dir
                / f"Student_Report_{student_id}_{safe_name}.pdf"
            )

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
                    "SMARTCLASS AI",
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
                    "Total",
                    "Obtained",
                    "Percentage",
                    "Grade"
                ]
            ]

            for _, row in student_marks.iterrows():

                marks_data.append([
                    str(row.get("Assessment_ID", "")),
                    str(row.get("Type", "")),
                    str(row.get("Total_Marks", "")),
                    str(row.get("Obtained_Marks", "")),
                    f"{float(row.get('Percentage', 0)):.2f}%",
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
                        ""
                    ]
                )

            marks_table = Table(
                marks_data,
                colWidths=[
                    35 * mm,
                    23 * mm,
                    20 * mm,
                    24 * mm,
                    29 * mm,
                    20 * mm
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

            story.append(Spacer(1, 12))

            story.append(
                Paragraph(
                    "SMARTCLASS AI - Student Report System",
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


def open_reports():

    window = tk.Toplevel()

    ReportsWindow(window)


def main():

    root = tk.Tk()

    ReportsWindow(root)

    root.mainloop()


if __name__ == "__main__":
    main()






