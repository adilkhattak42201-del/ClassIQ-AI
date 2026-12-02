import sys
from pathlib import Path

import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox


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
        style.configure("Treeview", font=("Segoe UI", 10), rowheight=30)
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), padding=8)
        style.configure("TCombobox", font=("Segoe UI", 10), padding=6)

        self.create_ui()
        self.load_students_list()

    # ========================================================
    # UI
    # ========================================================

    def create_ui(self):

        header = tk.Frame(
            self.root,
            bg="#1f2937",
            height=80
        )

        header.pack(fill="x")

        tk.Label(
            header,
            text="SMARTCLASS AI",
            font=("Segoe UI", 25, "bold"),
            bg="#1f2937",
            fg="white"
        ).pack(pady=(10, 0))

        tk.Label(
            header,
            text="Student Performance Reports",
            font=("Segoe UI", 11, "bold"),
            bg="#1f2937",
            fg="white"
        ).pack()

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

        tk.Button(
            selection,
            text="Generate Report",
            font=("Segoe UI", 10, "bold"),
            width=18,
            command=self.generate_report
        ).pack(side="left")

        # ----------------------------------------------------
        # Summary
        # ----------------------------------------------------

        summary_frame = tk.LabelFrame(
            self.root,
            text="Student Summary",
            font=("Segoe UI", 11, "bold"),
            bg="white",
            padx=10,
            pady=10
        )

        summary_frame.pack(
            fill="x",
            padx=20,
            pady=5
        )

        summary_grid = tk.Frame(
            summary_frame,
            bg="#f4f6f8"
        )
        summary_grid.pack(fill="x")

        self.summary_vars = {}

        def create_summary_card(row, column, key, title):
            card = tk.Frame(
                summary_grid,
                bg="white",
                bd=1,
                relief="solid",
                padx=10,
                pady=8
            )
            card.grid(
                row=row,
                column=column,
                padx=5,
                pady=5,
                sticky="nsew"
            )

            summary_grid.grid_columnconfigure(
                column,
                weight=1
            )

            tk.Label(
                card,
                text=title,
                font=("Segoe UI", 9, "bold"),
                bg="white",
                fg="#6b7280"
            ).pack(anchor="w")

            self.summary_vars[key] = tk.StringVar(value="-")

            tk.Label(
                card,
                textvariable=self.summary_vars[key],
                font=("Segoe UI", 11, "bold"),
                bg="white",
                fg="#111827"
            ).pack(
                anchor="w",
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
            # ------------------------------------------------
            # Update Summary Cards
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

            summary = (
                f"Student ID        : {student_id}\n"
                f"Name              : {name}\n"
                f"Course            : {course}\n"
                f"Batch             : {batch}\n"
                f"Section           : {section}\n"
                f"\n"
                f"Attendance        : "
                f"{present_count}/{total_attendance} "
                f"({attendance_percentage:.2f}%)\n"
                f"Assessments       : "
                f"{assessment_count}\n"
                f"Average Marks     : "
                f"{average_percentage:.2f}%"
            )

                state="normal"
            )

                "1.0",
                tk.END
            )

                tk.END,
                summary
            )

                state="disabled"
            )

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


def open_reports():

    window = tk.Toplevel()

    ReportsWindow(window)


def main():

    root = tk.Tk()

    ReportsWindow(root)

    root.mainloop()


if __name__ == "__main__":
    main()



