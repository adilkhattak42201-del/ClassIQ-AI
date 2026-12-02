import tkinter as tk
from tkinter import messagebox
import subprocess
import sys
import os
import pandas as pd

from app.ui.student_management import open_student_management
from app.ui.marks_management import open_marks_management
from app.ui.reports import open_reports
from app.ui.student_profile import open_student_profile

from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.ticker import MaxNLocator


EXCEL_FILE = os.path.join(
    os.path.dirname(os.path.dirname(os.path.dirname(__file__))),
    "data",
    "SMARTCLASS_AI.xlsx"
)


class Dashboard:

    def __init__(self, root):
        self.root = root

        self.root.title("SMARTCLASS AI - Intelligent Analytics Dashboard")
        self.root.geometry("1200x820")
        self.root.resizable(False, False)
        self.root.configure(bg="#eef2f7")

        self.students_df = pd.DataFrame()
        self.attendance_df = pd.DataFrame()
        self.marks_df = pd.DataFrame()

        self.load_data()

        self.create_header()
        self.create_statistics()
        self.create_analytics()
        self.create_modules()
        self.create_footer()

    # =========================================================
    # DATA
    # =========================================================

    def load_data(self):
        try:
            self.students_df = pd.read_excel(
                EXCEL_FILE,
                sheet_name="01_Students"
            )

            self.attendance_df = pd.read_excel(
                EXCEL_FILE,
                sheet_name="02_Attendance"
            )

            self.marks_df = pd.read_excel(
                EXCEL_FILE,
                sheet_name="08_Marks"
            )

        except Exception as e:
            messagebox.showerror(
                "Dashboard Data Error",
                str(e)
            )

    # =========================================================
    # HEADER
    # =========================================================

    def create_header(self):

        header = tk.Frame(
            self.root,
            bg="#172554",
            height=105
        )
        header.pack(fill="x")
        header.pack_propagate(False)

        left = tk.Frame(
            header,
            bg="#172554"
        )
        left.pack(
            side="left",
            padx=35,
            pady=17
        )

        title = tk.Label(
            left,
            text="SMARTCLASS AI",
            font=("Segoe UI", 25, "bold"),
            bg="#172554",
            fg="white"
        )
        title.pack(anchor="w")

        subtitle = tk.Label(
            left,
            text="Intelligent Classroom Analytics Platform",
            font=("Segoe UI", 10),
            bg="#172554",
            fg="#bfdbfe"
        )
        subtitle.pack(anchor="w")

        status = tk.Label(
            header,
            text="● SYSTEM ONLINE",
            font=("Segoe UI", 10, "bold"),
            bg="#172554",
            fg="#86efac"
        )
        status.pack(
            side="right",
            padx=35
        )

    # =========================================================
    # KPI STATISTICS
    # =========================================================

    def get_statistics(self):

        total_students = len(self.students_df)

        attendance_records = len(self.attendance_df)

        total_assessments = len(self.marks_df)

        average_marks = 0

        if (
            not self.marks_df.empty
            and "Percentage" in self.marks_df.columns
        ):
            percentages = pd.to_numeric(
                self.marks_df["Percentage"],
                errors="coerce"
            )

            if percentages.notna().any():
                average_marks = percentages.mean()

        return (
            total_students,
            attendance_records,
            total_assessments,
            average_marks
        )

    def create_statistics(self):

        frame = tk.Frame(
            self.root,
            bg="#eef2f7"
        )
        frame.pack(
            fill="x",
            padx=30,
            pady=(18, 10)
        )

        (
            total_students,
            attendance_records,
            total_assessments,
            average_marks
        ) = self.get_statistics()

        cards = [
            (
                "TOTAL STUDENTS",
                str(total_students),
                "Enrolled learners"
            ),
            (
                "ATTENDANCE RECORDS",
                str(attendance_records),
                "Recorded sessions"
            ),
            (
                "ASSESSMENTS",
                str(total_assessments),
                "Recorded assessments"
            ),
            (
                "AVERAGE PERFORMANCE",
                f"{average_marks:.2f}%",
                "Marks average"
            )
        ]

        for i, (title, value, description) in enumerate(cards):

            card = tk.Frame(
                frame,
                bg="white",
                width=265,
                height=92,
                highlightbackground="#d6deea",
                highlightthickness=1
            )

            card.grid(
                row=0,
                column=i,
                padx=5
            )

            card.grid_propagate(False)

            accent = tk.Frame(
                card,
                bg="#2563eb",
                width=5
            )
            accent.pack(
                side="left",
                fill="y"
            )

            title_label = tk.Label(
                card,
                text=title,
                font=("Segoe UI", 8, "bold"),
                bg="white",
                fg="#64748b"
            )
            title_label.pack(
                anchor="w",
                padx=(17, 0),
                pady=(9, 0)
            )

            value_label = tk.Label(
                card,
                text=value,
                font=("Segoe UI", 20, "bold"),
                bg="white",
                fg="#172554"
            )
            value_label.pack(
                anchor="w",
                padx=(17, 0)
            )

            description_label = tk.Label(
                card,
                text=description,
                font=("Segoe UI", 8),
                bg="white",
                fg="#94a3b8"
            )
            description_label.pack(
                anchor="w",
                padx=(17, 0)
            )

    # =========================================================
    # ANALYTICS
    # =========================================================

    def create_analytics(self):

        section = tk.Frame(
            self.root,
            bg="#eef2f7"
        )
        section.pack(
            fill="x",
            padx=30,
            pady=(4, 6)
        )

        heading = tk.Label(
            section,
            text="Data Science Analytics",
            font=("Segoe UI", 15, "bold"),
            bg="#eef2f7",
            fg="#172033"
        )
        heading.pack(anchor="w")

        subheading = tk.Label(
            section,
            text="Visual insights generated directly from SMARTCLASS AI records",
            font=("Segoe UI", 9),
            bg="#eef2f7",
            fg="#64748b"
        )
        subheading.pack(
            anchor="w",
            pady=(1, 6)
        )

        charts_frame = tk.Frame(
            section,
            bg="#eef2f7"
        )
        charts_frame.pack(fill="x")

        self.create_attendance_chart(charts_frame)
        self.create_performance_chart(charts_frame)

    def create_chart_card(self, parent, title, column):

        card = tk.Frame(
            parent,
            bg="white",
            width=560,
            height=205,
            highlightbackground="#d6deea",
            highlightthickness=1
        )

        card.grid(
            row=0,
            column=column,
            padx=5
        )

        card.grid_propagate(False)

        title_label = tk.Label(
            card,
            text=title,
            font=("Segoe UI", 11, "bold"),
            bg="white",
            fg="#172554"
        )
        title_label.pack(
            anchor="w",
            padx=15,
            pady=(9, 0)
        )

        return card

    def create_attendance_chart(self, parent):

        card = self.create_chart_card(
            parent,
            "Attendance Trend",
            0
        )

        fig = Figure(
            figsize=(5.35, 1.55),
            dpi=90
        )

        ax = fig.add_subplot(111)

        if (
            not self.attendance_df.empty
            and "Date" in self.attendance_df.columns
        ):

            data = self.attendance_df.copy()

            data["Date"] = pd.to_datetime(
                data["Date"],
                errors="coerce"
            )

            data = data.dropna(subset=["Date"])

            if not data.empty:

                if "Status" in data.columns:

                    data["Present"] = (
                        data["Status"]
                        .astype(str)
                        .str.upper()
                        .eq("PRESENT")
                    )

                    trend = (
                        data.groupby(data["Date"].dt.date)["Present"]
                        .sum()
                    )

                    if len(trend) > 0:

                        x_pos = list(range(len(trend)))

                        ax.plot(
                            x_pos,
                            trend.values,
                            marker="o",
                            linewidth=2
                        )

                        ax.fill_between(
                            x_pos,
                            trend.values,
                            alpha=0.08
                        )

                        ax.set_xticks(x_pos)
                        ax.set_xticklabels(
                            [str(d)[5:] for d in trend.index]
                        )

                        ax.set_ylim(bottom=0)
                        ax.yaxis.set_major_locator(
                            MaxNLocator(integer=True)
                        )

                        ax.set_ylabel(
                            "Present Students",
                            fontsize=8
                        )

                        ax.set_xlabel(
                            "Date",
                            fontsize=8
                        )

                        ax.tick_params(
                            axis="both",
                            labelsize=7
                        )

                        ax.grid(
                            axis="y",
                            alpha=0.2
                        )

                    else:
                        self.show_no_data(
                            ax,
                            "No attendance data available"
                        )

                else:
                    self.show_no_data(
                        ax,
                        "Status column not available"
                    )

            else:
                self.show_no_data(
                    ax,
                    "No valid attendance dates"
                )

        else:
            self.show_no_data(
                ax,
                "No attendance data available"
            )

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(
            fig,
            master=card
        )

        canvas.draw()

        canvas.get_tk_widget().pack(
            fill="both",
            expand=True,
            padx=8,
            pady=3
        )

    def create_performance_chart(self, parent):

        card = self.create_chart_card(
            parent,
            "Performance Distribution",
            1
        )

        fig = Figure(
            figsize=(5.35, 1.55),
            dpi=90
        )

        ax = fig.add_subplot(111)

        if (
            not self.marks_df.empty
            and "Grade" in self.marks_df.columns
        ):

            grades = (
                self.marks_df["Grade"]
                .astype(str)
                .str.upper()
                .str.strip()
            )

            grade_counts = grades.value_counts()

            if not grade_counts.empty:

                bars = ax.bar(
                    grade_counts.index,
                    grade_counts.values,
                    width=0.40
                )

                for bar in bars:
                    height = bar.get_height()

                    ax.annotate(
                        str(int(height)),
                        (
                            bar.get_x() + bar.get_width() / 2,
                            height
                        ),
                        xytext=(0, 4),
                        textcoords="offset points",
                        ha="center",
                        va="bottom",
                        fontsize=8,
                        fontweight="bold"
                    )

                ax.set_ylabel(
                    "Assessments",
                    fontsize=8
                )

                ax.set_xlabel(
                    "Grade",
                    fontsize=8
                )

                ax.tick_params(
                    axis="both",
                    labelsize=7
                )

                ax.grid(
                    axis="y",
                    alpha=0.2
                )

            else:
                self.show_no_data(
                    ax,
                    "No grade data available"
                )

        else:
            self.show_no_data(
                ax,
                "No grade data available"
            )

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(
            fig,
            master=card
        )

        canvas.draw()

        canvas.get_tk_widget().pack(
            fill="both",
            expand=True,
            padx=8,
            pady=3
        )

    def show_no_data(self, ax, message):

        ax.text(
            0.5,
            0.5,
            message,
            ha="center",
            va="center",
            fontsize=9
        )

        ax.set_xticks([])
        ax.set_yticks([])

    # =========================================================
    # SMART INSIGHTS + MODULES
    # =========================================================

    def create_quick_insights(self):

        total_students = len(self.students_df)
        attendance_records = len(self.attendance_df)
        assessment_count = len(self.marks_df)

        average_marks = None

        if (
            not self.marks_df.empty
            and "Percentage" in self.marks_df.columns
        ):
            percentages = pd.to_numeric(
                self.marks_df["Percentage"],
                errors="coerce"
            )
            average_marks = percentages.mean()

        common_grade = "N/A"

        if (
            not self.marks_df.empty
            and "Grade" in self.marks_df.columns
        ):
            grades = self.marks_df["Grade"].dropna()

            if not grades.empty:
                common_grade = str(
                    grades.mode().iloc[0]
                )

        takeaways = tk.Frame(
            self.root,
            bg="white",
            highlightbackground="#d6deea",
            highlightthickness=1
        )

        takeaways.pack(
            fill="x",
            padx=30,
            pady=(3, 7)
        )

        tk.Label(
            takeaways,
            text="AI KEY TAKEAWAYS",
            font=("Segoe UI", 9, "bold"),
            bg="white",
            fg="#172554"
        ).pack(
            side="left",
            padx=(14, 10),
            pady=9
        )

        items = [
            f"Students: {total_students}",
            f"Attendance Records: {attendance_records}",
            f"Assessments: {assessment_count}",
            (
                f"Avg Performance: {average_marks:.1f}%"
                if pd.notna(average_marks)
                else "Avg Performance: N/A"
            ),
            f"Common Grade: {common_grade}"
        ]

        for index, item in enumerate(items):

            if index > 0:
                tk.Label(
                    takeaways,
                    text="  |  ",
                    font=("Segoe UI", 8),
                    bg="white",
                    fg="#cbd5e1"
                ).pack(
                    side="left"
                )

            tk.Label(
                takeaways,
                text=item,
                font=("Segoe UI", 8, "bold"),
                bg="white",
                fg="#475569"
            ).pack(
                side="left",
                pady=9
            )

    def create_modules(self):

        self.create_quick_insights()

        section = tk.Frame(
            self.root,
            bg="#eef2f7"
        )

        section.pack(
            fill="x",
            padx=30,
            pady=(5, 0)
        )

        heading = tk.Label(
            section,
            text="SMARTCLASS AI Modules",
            font=("Segoe UI", 13, "bold"),
            bg="#eef2f7",
            fg="#172033"
        )

        heading.pack(anchor="w")

        modules = tk.Frame(
            section,
            bg="#eef2f7"
        )

        modules.pack(
            fill="x",
            pady=(5, 0)
        )

        self.create_module(
            modules,
            0,
            "STUDENTS",
            "Student profiles &\nface registration",
            self.open_students
        )

        self.create_module(
            modules,
            1,
            "ATTENDANCE",
            "AI face-recognition\nattendance",
            self.open_attendance
        )

        self.create_module(
            modules,
            2,
            "MARKS",
            "Tests, quizzes,\nassignments & marks",
            self.open_marks
        )

        self.create_module(
            modules,
            3,
            "REPORTS",
            "Performance &\nattendance reports",
            self.open_reports
        )

        # -----------------------------------------------------
        # STUDENT 360
        # -----------------------------------------------------

        self.create_module(
            modules,
            4,
            "STUDENT 360",
            "Complete student\nprofile & analytics",
            self.open_student_profile
        )

    def create_module(
        self,
        parent,
        column,
        title,
        description,
        command
    ):

        card = tk.Frame(
            parent,
            bg="white",
            width=265,
            height=100,
            highlightbackground="#d6deea",
            highlightthickness=1
        )

        card.grid(
            row=0,
            column=column,
            padx=5
        )

        card.grid_propagate(False)

        title_label = tk.Label(
            card,
            text=title,
            font=("Segoe UI", 11, "bold"),
            bg="white",
            fg="#172554"
        )

        title_label.pack(
            anchor="w",
            padx=14,
            pady=(9, 1)
        )

        description_label = tk.Label(
            card,
            text=description,
            font=("Segoe UI", 8),
            bg="white",
            fg="#64748b",
            justify="left"
        )

        description_label.pack(
            anchor="w",
            padx=14
        )

        button = tk.Button(
            card,
            text="OPEN",
            command=command,
            font=("Segoe UI", 8, "bold"),
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            activeforeground="white",
            relief="flat",
            bd=0,
            cursor="hand2",
            width=12
        )

        button.pack(
            anchor="w",
            padx=14,
            pady=7
        )

    # =========================================================
    # MODULE ACTIONS
    # =========================================================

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
            attendance_file = os.path.join(
                os.path.dirname(
                    os.path.dirname(
                        os.path.dirname(__file__)
                    )
                ),
                "attendance_camera.py"
            )

            subprocess.Popen(
                [sys.executable, attendance_file]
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

    def open_student_profile(self):

        try:
            open_student_profile()

        except Exception as e:
            messagebox.showerror(
                "Student 360 Error",
                str(e)
            )

    # =========================================================
    # FOOTER
    # =========================================================

    def create_footer(self):

        footer = tk.Label(
            self.root,
            text="SMARTCLASS AI  •  Data-driven classroom intelligence",
            font=("Segoe UI", 8),
            bg="#eef2f7",
            fg="#94a3b8"
        )

        footer.pack(
            side="bottom",
            pady=7
        )


def main():

    root = tk.Tk()

    Dashboard(root)

    root.mainloop()


if __name__ == "__main__":
    main()