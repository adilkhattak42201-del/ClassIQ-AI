import tkinter as tk
from tkinter import messagebox
import subprocess
import sys
import os
import pandas as pd

from app.ui.student_management import open_student_management
from app.ui.marks_management import open_marks_management
from app.ui.reports import open_reports


EXCEL_FILE = os.path.join(
    os.path.dirname(os.path.dirname(os.path.dirname(__file__))),
    "data",
    "SMARTCLASS_AI.xlsx"
)


class Dashboard:

    def __init__(self, root):
        self.root = root

        self.root.title("SMARTCLASS AI - Dashboard")
        self.root.geometry("1000x760")
        self.root.resizable(False, False)
        self.root.configure(bg="#f4f6f8")

        self.create_header()
        self.create_statistics()
        self.create_cards()
        self.create_footer()

    def create_header(self):
        header = tk.Frame(
            self.root,
            bg="#1f2937",
            height=110
        )
        header.pack(fill="x")
        header.pack_propagate(False)

        title = tk.Label(
            header,
            text="SMARTCLASS AI",
            font=("Segoe UI", 28, "bold"),
            bg="#1f2937",
            fg="white"
        )
        title.pack(pady=(18, 0))

        subtitle = tk.Label(
            header,
            text="Classroom Management System",
            font=("Segoe UI", 12),
            bg="#1f2937",
            fg="#d1d5db"
        )
        subtitle.pack()

    def load_statistics(self):
        try:
            students_df = pd.read_excel(
                EXCEL_FILE,
                sheet_name="01_Students"
            )

            attendance_df = pd.read_excel(
                EXCEL_FILE,
                sheet_name="02_Attendance"
            )

            marks_df = pd.read_excel(
                EXCEL_FILE,
                sheet_name="08_Marks"
            )

            total_students = len(students_df)
            attendance_records = len(attendance_df)
            total_assessments = len(marks_df)

            if not marks_df.empty and "Percentage" in marks_df.columns:
                average_marks = pd.to_numeric(
                    marks_df["Percentage"],
                    errors="coerce"
                ).mean()

                if pd.isna(average_marks):
                    average_marks = 0
            else:
                average_marks = 0

            return (
                total_students,
                attendance_records,
                total_assessments,
                average_marks
            )

        except Exception as e:
            messagebox.showerror(
                "Dashboard Statistics Error",
                str(e)
            )
            return (0, 0, 0, 0)

    def create_statistics(self):
        stats_frame = tk.Frame(
            self.root,
            bg="#f4f6f8"
        )
        stats_frame.pack(
            fill="x",
            padx=25,
            pady=(18, 8)
        )

        (
            total_students,
            attendance_records,
            total_assessments,
            average_marks
        ) = self.load_statistics()

        self.create_stat_card(
            stats_frame,
            0,
            "TOTAL STUDENTS",
            str(total_students)
        )

        self.create_stat_card(
            stats_frame,
            1,
            "ATTENDANCE RECORDS",
            str(attendance_records)
        )

        self.create_stat_card(
            stats_frame,
            2,
            "ASSESSMENTS",
            str(total_assessments)
        )

        self.create_stat_card(
            stats_frame,
            3,
            "AVERAGE MARKS",
            f"{average_marks:.2f}%"
        )

    def create_stat_card(self, parent, column, title, value):
        card = tk.Frame(
            parent,
            bg="white",
            width=215,
            height=95,
            highlightbackground="#d1d5db",
            highlightthickness=1
        )

        card.grid(
            row=0,
            column=column,
            padx=8
        )

        card.grid_propagate(False)

        title_label = tk.Label(
            card,
            text=title,
            font=("Segoe UI", 9, "bold"),
            bg="white",
            fg="#6b7280"
        )
        title_label.pack(pady=(12, 2))

        value_label = tk.Label(
            card,
            text=value,
            font=("Segoe UI", 22, "bold"),
            bg="white",
            fg="#111827"
        )
        value_label.pack()

    def create_cards(self):
        cards_frame = tk.Frame(
            self.root,
            bg="#f4f6f8"
        )
        cards_frame.pack(
            expand=True,
            pady=35
        )

        self.create_card(
            cards_frame,
            0,
            0,
            "STUDENTS",
            "Manage student records\nand face registration",
            self.open_students
        )

        self.create_card(
            cards_frame,
            0,
            1,
            "ATTENDANCE",
            "AI face recognition\nattendance system",
            self.open_attendance
        )

        self.create_card(
            cards_frame,
            1,
            0,
            "MARKS",
            "Manage tests, quizzes\nand student marks",
            self.open_marks
        )

        self.create_card(
            cards_frame,
            1,
            1,
            "REPORTS",
            "View student performance\nand attendance reports",
            self.open_reports
        )

    def create_card(
        self,
        parent,
        row,
        column,
        title,
        description,
        command
    ):
        card = tk.Frame(
            parent,
            bg="white",
            width=320,
            height=150,
            highlightbackground="#d1d5db",
            highlightthickness=1
        )

        card.grid(
            row=row,
            column=column,
            padx=20,
            pady=15
        )

        card.grid_propagate(False)

        title_label = tk.Label(
            card,
            text=title,
            font=("Segoe UI", 17, "bold"),
            bg="white",
            fg="#111827"
        )
        title_label.pack(pady=(18, 5))

        description_label = tk.Label(
            card,
            text=description,
            font=("Segoe UI", 10),
            bg="white",
            fg="#6b7280",
            justify="center"
        )
        description_label.pack()

        button = tk.Button(
            card,
            text="OPEN",
            command=command,
            font=("Segoe UI", 10, "bold"),
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            activeforeground="white",
            relief="flat",
            cursor="hand2",
            width=12
        )
        button.pack(pady=12)

    def open_students(self):
        try:
            open_student_management(self.root)
        except Exception as e:
            messagebox.showerror(
                "Student Management Error",
                str(e)
            )

    def open_attendance(self):
        try:
            subprocess.Popen(
                [sys.executable, "attendance_camera.py"]
            )
        except Exception as e:
            messagebox.showerror(
                "Attendance Error",
                str(e)
            )

    def open_marks(self):
        try:
            open_marks_management()
        except Exception as e:
            messagebox.showerror(
                "Marks Management Error",
                str(e)
            )

    def open_reports(self):
        try:
            open_reports()
        except Exception as e:
            messagebox.showerror(
                "Reports Error",
                str(e)
            )

    def create_footer(self):
        footer = tk.Label(
            self.root,
            text="SMARTCLASS AI - Classroom Management System",
            font=("Segoe UI", 9),
            bg="#f4f6f8",
            fg="#6b7280"
        )
        footer.pack(pady=(0, 12))


def main():
    root = tk.Tk()
    Dashboard(root)
    root.mainloop()


if __name__ == "__main__":
    main()