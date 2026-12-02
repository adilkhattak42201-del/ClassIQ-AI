from pathlib import Path
from datetime import datetime, date
import tkinter as tk
from tkinter import messagebox
import subprocess
import sys
import os
import shutil
import pandas as pd
from app.analytics.academic_analytics import analyze_class
from holiday_manager import get_holidays

from app.ui.student_management import open_student_management
from app.ui.marks_management import open_marks_management
# ASSESSMENTS_CENTER_WIRED
try:
    from app.ui.assessments_center import open_assessments_center
except Exception:
    open_assessments_center = None
from app.ui.reports import open_reports
from app.ui.student_profile import (
    open_student_profile,
    open_exam_center,
    open_report_card_center,
)
from app.ui.attendance_management import open_attendance_management
from app.ui.ai_attendance_center import open_ai_attendance_center
from app.ui.classiq_connect import open_classiq_connect as launch_classiq_connect
from app.ui.teacher_management import open_teacher_management
from app.ui.fee_management import open_fee_management

from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.ticker import MaxNLocator
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.pagesizes import A4


EXCEL_FILE = os.path.abspath(os.environ.get(
    "CLASSIQ_EXCEL_FILE",
    os.path.join(
        os.path.dirname(os.path.dirname(os.path.dirname(__file__))),
        "data",
        "SMARTCLASS_AI.xlsx"
    )
))


# CARD_LAYOUT_FIX_APPLIED
class Dashboard:

    def __init__(self, root):
        self.root = root
        self.current_user = {
            "teacher_id": "LOCAL_OPEN_ACCESS",
            "full_name": "Local User",
            "role": "admin",
            "assigned_classes": []
        }
        self.root.dashboard_instance = self

        self.root.title("ClassIQ AI - Intelligent Analytics Dashboard")
        self.root.geometry("1200x820")
        self.root.resizable(True, True)
        self.root.after(150, lambda: self.root.state("zoomed"))
        # Restore the last selected theme across application launches.
        self.theme_settings_file = Path(__file__).resolve().parents[2] / "data" / "classiq_theme.txt"
        try:
            saved_theme = self.theme_settings_file.read_text(encoding="utf-8").strip().lower()
            self.current_theme = saved_theme if saved_theme in ("light", "dark") else "light"
        except OSError:
            self.current_theme = "light"
        self._theme_color_pairs = {
            "#f1f5f9": "#0b1220",
            "white": "#111c2e",
            "#f8fafc": "#111c2e",
            "#d6deea": "#334155",
            "#cbd5e1": "#334155",
            "#172033": "#e2e8f0",
            "#172554": "#172554",
            "#64748b": "#a7b4c8",
            "#475569": "#cbd5e1",
            "#334155": "#e2e8f0",
        }
        self.root.configure(bg="#f1f5f9")
        self.root.configure(bg="#f1f5f9")

        # Scrollable dashboard content; root remains the real Tk window.
        self.dashboard_scrollbar = tk.Scrollbar(self.root, orient="vertical")
        self.dashboard_canvas = tk.Canvas(
            self.root, bg="#f1f5f9", highlightthickness=0, bd=0,
            yscrollcommand=self.dashboard_scrollbar.set
        )
        self.dashboard_scrollbar.configure(command=self.dashboard_canvas.yview)
        self.dashboard_scrollbar.pack(side="right", fill="y")
        self.dashboard_canvas.pack(side="left", fill="both", expand=True)

        self.dashboard_frame = tk.Frame(self.dashboard_canvas, bg="#f1f5f9")
        self._dashboard_window = self.dashboard_canvas.create_window(
            (0, 0), window=self.dashboard_frame, anchor="nw"
        )
        self.dashboard_frame.bind(
            "<Configure>",
            lambda event: self.dashboard_canvas.configure(
                scrollregion=self.dashboard_canvas.bbox("all")
            )
        )
        self.dashboard_canvas.bind(
            "<Configure>",
            lambda event: self.dashboard_canvas.itemconfigure(
                self._dashboard_window, width=event.width
            )
        )
        # Bind to the Dashboard toplevel so its own descendants scroll
        # without competing with other windows' mouse-wheel handlers.
        self.root.bind("<MouseWheel>", self._on_dashboard_mousewheel, add="+")
        self.root.bind("<Button-4>", self._on_dashboard_mousewheel, add="+")
        self.root.bind("<Button-5>", self._on_dashboard_mousewheel, add="+")

        self.students_df = pd.DataFrame()
        self.attendance_df = pd.DataFrame()
        self.marks_df = pd.DataFrame()
        self.calendar_df = pd.DataFrame()

        self._auto_backup_workbook()

        self.load_data()

        self.create_header()
        self.create_quick_search()
        self.create_smart_alerts()
        self.create_upcoming_holidays()
        self.create_quick_export()
        self.create_modules()
        self.create_analytics()
        self.create_footer()
        self.apply_theme()

    # =========================================================
    # DATA
    # =========================================================

    def _on_dashboard_mousewheel(self, event):
        """Scroll dashboard content across Windows and Linux wheel events."""
        if getattr(event, "num", None) == 4:
            steps = -1
        elif getattr(event, "num", None) == 5:
            steps = 1
        else:
            delta = getattr(event, "delta", 0)
            if not delta:
                return "break"
            steps = int(-delta / 120)
            if steps == 0:
                steps = -1 if delta > 0 else 1

        try:
            if event.widget.winfo_toplevel() != self.dashboard_canvas.winfo_toplevel():
                return
        except Exception:
            return "break"

        self.dashboard_canvas.yview_scroll(steps, "units")
        return "break"

        # AUTO_BACKUP_APPLIED
    def _auto_backup_workbook(self, refresh=False, keep=30):
        """Daily automatic Excel backup; keeps only the newest copies."""
        # DB_AUTOBACKUP_APPLIED
        try:
            from app.security import db_backup
            project_root = Path(__file__).resolve().parents[2]
            db_backup.backup_databases(
                project_root / "data",
                project_root / "backups" / "database_copies",
                refresh=refresh, keep=keep
            )
        except Exception as error:
            print(f"Database auto-backup warning: {error}")

        try:
            source = Path(EXCEL_FILE)
            if not source.is_file():
                return
            backup_dir = Path(__file__).resolve().parents[2] / "backups" / "excel_workbooks"
            backup_dir.mkdir(parents=True, exist_ok=True)
            today = datetime.now().strftime("%Y-%m-%d")
            target = backup_dir / f"SMARTCLASS_AI_BACKUP_AUTO_{today}.xlsx"
            if refresh or not target.exists():
                shutil.copy2(source, target)
            automatic = sorted(
                backup_dir.glob("SMARTCLASS_AI_BACKUP_AUTO_*.xlsx"),
                key=lambda item: item.name,
                reverse=True
            )
            for old_file in automatic[keep:]:
                try:
                    old_file.unlink()
                except OSError:
                    pass
        except Exception as error:
            print(f"Auto-backup warning: {error}")

    def load_data(self):
        try:
            self._all_students_df = pd.read_excel(EXCEL_FILE, sheet_name="01_Students")
            self._all_attendance_df = pd.read_excel(EXCEL_FILE, sheet_name="02_Attendance")
            self._all_marks_df = pd.read_excel(EXCEL_FILE, sheet_name="08_Marks")
            self._all_calendar_df = pd.read_excel(EXCEL_FILE, sheet_name="15_Academic_Calendar")

            # Read the configured year without changing the workbook.
            configured_year = str(datetime.now().year)
            try:
                settings = pd.read_excel(EXCEL_FILE, sheet_name="13_Settings")
                setting_rows = settings.loc[
                    settings["Setting"].astype(str).str.strip().eq("Academic_Year"),
                    "Value"
                ]
                if not setting_rows.empty and pd.notna(setting_rows.iloc[0]):
                    configured_year = str(int(float(setting_rows.iloc[0])))
            except Exception:
                pass

            self._year_choice_file = Path(__file__).resolve().parents[2] / "data" / "classiq_selected_academic_year.txt"
            if not getattr(self, "selected_academic_year", None):
                try:
                    saved_year = self._year_choice_file.read_text(encoding="utf-8").strip()
                    self.selected_academic_year = saved_year or configured_year
                except OSError:
                    self.selected_academic_year = configured_year

            years = {configured_year, str(datetime.now().year)}
            years.update(str(year) for year in range(2026, 2091))
            for frame, column in (
                (self._all_attendance_df, "Date"),
                (self._all_marks_df, "Assessment_Date"),
                (self._all_calendar_df, "Date"),
            ):
                if column in frame.columns:
                    dates = pd.to_datetime(frame[column], errors="coerce").dropna()
                    years.update(str(int(y)) for y in dates.dt.year.unique())

            try:
                sessions = pd.read_excel(EXCEL_FILE, sheet_name="17_Academic_Sessions")
                for column in ("Start_Date", "End_Date"):
                    if column in sessions.columns:
                        dates = pd.to_datetime(sessions[column], errors="coerce").dropna()
                        years.update(str(int(y)) for y in dates.dt.year.unique())
            except Exception:
                pass

            self.academic_year_options = sorted(years, key=int)
            if self.selected_academic_year not in self.academic_year_options:
                self.academic_year_options.append(self.selected_academic_year)
                self.academic_year_options.sort(key=int)

            self._apply_academic_year_filter()

        except Exception as e:
            messagebox.showerror("Dashboard Data Error", str(e))

    def _apply_academic_year_filter(self):
        """Filter dashboard attendance, marks, and calendar by the selected year."""
        year = int(self.selected_academic_year)

        def filter_year(frame, column):
            if column not in frame.columns:
                return frame.copy()
            dates = pd.to_datetime(frame[column], errors="coerce")
            return frame.loc[dates.dt.year.eq(year)].copy()

        self.attendance_df = filter_year(self._all_attendance_df, "Date")
        self.marks_df = filter_year(self._all_marks_df, "Assessment_Date")
        self.calendar_df = filter_year(self._all_calendar_df, "Date")

        students = self._all_students_df.copy()
        if "Academic_Year" in students.columns:
            student_years = students["Academic_Year"].fillna("").astype(str).str.strip()
        else:
            student_years = pd.Series("", index=students.index, dtype="object")

        if "Joining_Date" in students.columns:
            joining_years = pd.to_datetime(
                students["Joining_Date"], errors="coerce"
            ).dt.year.astype("Int64").astype(str)
            missing_year = student_years.isin(["", "nan", "None"])
            student_years.loc[missing_year] = joining_years.loc[missing_year]

        self.students_df = students.loc[
            student_years.eq(str(year))
        ].copy()

    def _change_academic_year(self, selected_year):
        """Save the dashboard year choice locally and rebuild dashboard summaries."""
        selected_year = str(selected_year).strip()
        if not selected_year.isdigit() or not 2026 <= int(selected_year) <= 2090:
            messagebox.showwarning("Academic Year", "Please enter a year from 2026 to 2090.")
            self.academic_year_var.set(self.selected_academic_year)
            return
        self.selected_academic_year = selected_year
        try:
            self._year_choice_file.parent.mkdir(parents=True, exist_ok=True)
            self._year_choice_file.write_text(self.selected_academic_year, encoding="utf-8")
        except OSError as e:
            messagebox.showwarning("Academic Year", f"Could not save year preference: {e}")

        self.load_data()

        # Rebuild dashboard widgets so cards and charts use the newly filtered data.
        for widget in self.dashboard_frame.winfo_children():
            widget.destroy()
        self.create_header()
        self.create_quick_search()
        self.create_smart_alerts()
        self.create_upcoming_holidays()
        self.create_quick_export()
        self.create_modules()
        self.create_analytics()
        self.create_footer()
        self.apply_theme()

    def _consecutive_absence_alert(self, minimum_streak=3):
        """Alert only for explicitly recorded absences on consecutive working days."""
        attendance_required = {"Student_ID", "Date", "Status"}
        calendar_required = {"Date", "Working_Day"}
        student_required = {"Student_ID", "Name", "Active"}

        if not attendance_required.issubset(self.attendance_df.columns):
            return (
                "Attendance: Consecutive-absence alert unavailable; "
                "attendance columns are missing.",
                "#92400e",
            )

        if not calendar_required.issubset(self.calendar_df.columns):
            return (
                "Attendance: Consecutive-absence alert unavailable; "
                "academic calendar columns are missing.",
                "#92400e",
            )

        if not student_required.issubset(self.students_df.columns):
            return (
                "Attendance: Consecutive-absence alert unavailable; "
                "student roster columns are missing.",
                "#92400e",
            )

        today = date.today()
        calendar = self.calendar_df.copy()
        calendar["__date"] = pd.to_datetime(
            calendar["Date"], errors="coerce"
        ).dt.date

        working_flags = (
            calendar["Working_Day"].fillna("").astype(str).str.strip().str.upper()
        )

        if "Holiday" in calendar.columns:
            holiday_flags = (
                calendar["Holiday"].fillna("").astype(str).str.strip().str.upper()
            )
            not_holiday = ~holiday_flags.isin({"YES", "TRUE", "1"})
        else:
            not_holiday = pd.Series(True, index=calendar.index)

        working_dates = sorted({
            day
            for day in calendar.loc[
                calendar["__date"].notna()
                & (working_flags == "YES")
                & not_holiday,
                "__date",
            ].tolist()
            if day is not None and day <= today
        })

        if not working_dates:
            return (
                "Attendance: Consecutive-absence alert unavailable; "
                "no valid working dates were found in the academic calendar.",
                "#92400e",
            )

        working_index = {
            day: index for index, day in enumerate(working_dates)
        }

        active_names = {}
        for _, row in self.students_df.iterrows():
            raw_active = row.get("Active", "")
            active_status = (
                "" if pd.isna(raw_active)
                else str(raw_active).strip().upper()
            )
            if active_status not in {"YES", "ACTIVE", "TRUE", "1"}:
                continue

            raw_id = row.get("Student_ID", "")
            student_id = (
                "" if pd.isna(raw_id) else str(raw_id).strip().upper()
            )
            raw_name = row.get("Name", "")
            name = "" if pd.isna(raw_name) else str(raw_name).strip()
            if student_id and student_id not in active_names:
                active_names[student_id] = name

        if not active_names:
            return (
                "Attendance: No active student records are available for alerts.",
                "#92400e",
            )

        attendance = self.attendance_df.copy()
        attendance["__id"] = (
            attendance["Student_ID"].fillna("").astype(str).str.strip().str.upper()
        )
        attendance["__date"] = pd.to_datetime(
            attendance["Date"], errors="coerce"
        ).dt.date
        attendance["__status"] = (
            attendance["Status"].fillna("").astype(str).str.strip().str.upper()
        )

        attendance = attendance[
            attendance["__id"].isin(active_names)
            & attendance["__date"].isin(working_index)
        ].copy()

        # Collapse same-student/same-date rows so duplicate entries cannot
        # artificially increase the number of consecutive absent days.
        daily_records = {}
        for (student_id, recorded_date), rows in attendance.groupby(
            ["__id", "__date"], sort=False
        ):
            statuses = {
                value
                for value in rows["__status"].tolist()
                if value and value not in {"NAN", "NONE"}
            }
            daily_status = (
                next(iter(statuses)) if len(statuses) == 1 else "UNKNOWN"
            )
            daily_records.setdefault(student_id, []).append(
                (working_index[recorded_date], recorded_date, daily_status)
            )

        current_alerts = []

        for student_id, records in daily_records.items():
            records.sort(key=lambda item: item[0])
            streak = 0
            previous_index = None
            previous_status = None
            last_date = None

            for day_index, recorded_date, status in records:
                if (
                    previous_index is None
                    or day_index != previous_index + 1
                ):
                    streak = 0
                    previous_status = None

                if status == "ABSENT":
                    streak = streak + 1 if previous_status == "ABSENT" else 1
                else:
                    # PRESENT, unknown or conflicting records break the streak.
                    streak = 0

                previous_index = day_index
                previous_status = status
                last_date = recorded_date

            # Only report a streak that is still active at the latest
            # recorded working day; older resolved streaks are not current alerts.
            if (
                records
                and records[-1][2] == "ABSENT"
                and records[-1][1] == working_dates[-1]
                and streak >= minimum_streak
            ):
                name = active_names.get(student_id) or student_id
                current_alerts.append((
                    streak,
                    f"{name} ({student_id}): {streak} consecutive recorded "
                    f"absences; last recorded {last_date.strftime('%d %b %Y')}",
                ))

        current_alerts.sort(key=lambda item: (-item[0], item[1]))

        if not current_alerts:
            return (
                f"Attendance: No confirmed current streak of {minimum_streak}+ "
                "consecutive recorded ABSENT entries. Current alerts require "
                "attendance records through the latest scheduled working day.",
                "#047857",
            )

        lines = [message for _, message in current_alerts[:4]]
        alert_text = (
            f"WARNING: {len(current_alerts)} student(s) currently have "
            f"{minimum_streak}+ consecutive recorded absences: "
            + "; ".join(lines)
        )
        if len(current_alerts) > len(lines):
            alert_text += f"; and {len(current_alerts) - len(lines)} more"

        return alert_text, "#b91c1c"

    # =========================================================
    # SMART ALERTS
    # =========================================================

    def create_smart_alerts(self):
        panel = tk.Frame(
            self.dashboard_frame,
            bg="white",
            highlightbackground="#d6deea",
            highlightthickness=1
        )
        panel.pack(fill="x", padx=30, pady=(8, 4))

        tk.Label(
            panel,
            text="SMART ALERTS",
            font=("Segoe UI", 11, "bold"),
            bg="white",
            fg="#172554"
        ).pack(anchor="w", padx=14, pady=(9, 4))

        low_count = 0
        low_lines = []

        if (
            not self.marks_df.empty
            and "Percentage" in self.marks_df.columns
        ):
            percentages = pd.to_numeric(
                self.marks_df["Percentage"],
                errors="coerce"
            )
            low_marks = self.marks_df.loc[
                percentages.notna() & (percentages < 40)
            ]

            low_count = len(low_marks)

            for _, row in low_marks.head(4).iterrows():
                name = str(row.get("Name", "Unknown")).strip()
                student_id = str(
                    row.get("Student_ID", "")
                ).strip()
                percentage = pd.to_numeric(
                    pd.Series([row.get("Percentage")]),
                    errors="coerce"
                ).iloc[0]

                identity = (
                    f"{name} ({student_id})"
                    if student_id
                    else name
                )
                low_lines.append(
                    f"{identity}: {percentage:.1f}%"
                )

        if low_count:
            alert_text = (
                f"WARNING: {low_count} assessment record(s) "
                f"below 40%: " + "; ".join(low_lines)
            )
            if low_count > len(low_lines):
                alert_text += (
                    f"; and {low_count - len(low_lines)} more"
                )
            alert_color = "#b91c1c"
        else:
            alert_text = (
                "Low marks: No recorded assessment results "
                "are below 40%."
            )
            alert_color = "#047857"

        tk.Label(
            panel,
            text=alert_text,
            font=("Segoe UI", 9, "bold"),
            bg="white",
            fg=alert_color,
            wraplength=1080,
            justify="left"
        ).pack(anchor="w", padx=14, pady=(2, 5))

        attendance_text, attendance_color = self._consecutive_absence_alert()

        tk.Label(
            panel,
            text=attendance_text,
            font=("Segoe UI", 9),
            bg="white",
            fg=attendance_color,
            wraplength=1080,
            justify="left"
        ).pack(anchor="w", padx=14, pady=(0, 10))

    # =========================================================
    # QUICK STUDENT SEARCH
    # =========================================================

    def create_quick_search(self):
        """Provide read-only student lookup from the loaded roster."""
        panel = tk.Frame(
            self.dashboard_frame,
            bg="white",
            highlightbackground="#DBEAFE",
            highlightthickness=1
        )
        panel.pack(fill="x", padx=30, pady=(12, 6))

        heading = tk.Frame(panel, bg="white")
        heading.pack(fill="x", padx=16, pady=(10, 5))

        tk.Label(
            heading,
            text="QUICK STUDENT SEARCH",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            fg="#172554"
        ).pack(side="left")

        tk.Label(
            heading,
            text="Find a student and open their Student 360 profile",
            font=("Segoe UI", 8),
            bg="white",
            fg="#64748B"
        ).pack(side="right")

        controls = tk.Frame(panel, bg="white")
        controls.pack(fill="x", padx=16, pady=(0, 10))

        self.quick_search_var = tk.StringVar(master=self.root)

        entry = tk.Entry(
            controls,
            textvariable=self.quick_search_var,
            font=("Segoe UI", 10),
            bg="#F8FAFC",
            fg="#172033",
            relief="solid",
            bd=1,
            width=32
        )
        entry.pack(side="left", ipady=5)
        entry.bind("<Return>", lambda event: self.search_student())

        tk.Button(
            controls,
            text="Search Student",
            command=self.search_student,
            font=("Segoe UI", 9, "bold"),
            bg="#DC2626",
            fg="white",
            activebackground="#B91C1C",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=14,
            pady=7,
            cursor="hand2"
        ).pack(side="left", padx=(8, 12))

        self.quick_search_status = tk.Label(
            controls,
            text="Search using a Student ID or part of a name.",
            font=("Segoe UI", 8),
            bg="white",
            fg="#64748B",
            anchor="w"
        )
        self.quick_search_status.pack(
            side="left",
            fill="x",
            expand=True
        )

    def _set_quick_search_status(self, text, color="#64748B"):
        try:
            self.quick_search_status.configure(text=text, fg=color)
        except (AttributeError, tk.TclError):
            pass

    def search_student(self):
        """Find one student safely; ask for a fuller query when ambiguous."""
        query = str(self.quick_search_var.get()).strip()

        if not query:
            self._set_quick_search_status(
                "Enter a Student ID or name.",
                "#B45309"
            )
            messagebox.showwarning(
                "Student Search",
                "Please enter a Student ID or student name.",
                parent=self.root
            )
            return

        required = {"Student_ID", "Name"}
        if not required.issubset(set(self.students_df.columns)):
            self._set_quick_search_status(
                "Student search is unavailable because roster columns are missing.",
                "#B91C1C"
            )
            messagebox.showerror(
                "Student Search Unavailable",
                "The student roster must contain Student_ID and Name columns.",
                parent=self.root
            )
            return

        def clean(value):
            try:
                if pd.isna(value):
                    return ""
            except (TypeError, ValueError):
                pass
            return str(value).strip()

        records = []
        for _, row in self.students_df.iterrows():
            student_id = clean(row.get("Student_ID", ""))
            student_name = clean(row.get("Name", ""))
            if student_id:
                records.append((student_id, student_name))

        needle = query.casefold()
        exact_ids = [
            item for item in records
            if item[0].casefold() == needle
        ]

        if exact_ids:
            matches = exact_ids
        else:
            exact_names = [
                item for item in records
                if item[1] and item[1].casefold() == needle
            ]
            if exact_names:
                matches = exact_names
            else:
                matches = [
                    item for item in records
                    if needle in item[0].casefold()
                    or needle in item[1].casefold()
                ]

        if not matches:
            self._set_quick_search_status(
                "No matching student found. Check the spelling or ID.",
                "#B45309"
            )
            messagebox.showinfo(
                "Student Not Found",
                f"No student matched '{query}'.\n\n"
                "Try the full Student ID or another part of the name.",
                parent=self.root
            )
            return

        if len(matches) > 1:
            self._set_quick_search_status(
                f"{len(matches)} students matched; enter a more specific ID or name.",
                "#B45309"
            )
            displayed = [
                f"{student_id} - {name or 'Name unavailable'}"
                for student_id, name in matches[:8]
            ]
            if len(matches) > 8:
                displayed.append(f"... and {len(matches) - 8} more")

            messagebox.showwarning(
                "Multiple Students Found",
                "More than one student matched your search:\n\n"
                + "\n".join(displayed)
                + "\n\nPlease enter a more specific query, preferably the full Student ID.",
                parent=self.root
            )
            return

        student_id, student_name = matches[0]
        self._set_quick_search_status(
            f"Opening Student 360: {student_id} - {student_name}",
            "#166534"
        )
        self.open_student_profile(student_id=student_id)

    # =========================================================
    # HEADER
    # =========================================================

    def create_header(self):

        header = tk.Frame(
            self.dashboard_frame,
            bg="#172554",
            height=140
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
            pady=8
        )

        title = tk.Label(
            left,
            text="ClassIQ AI",
            font=("Segoe UI", 25, "bold"),
            bg="#172554",
            fg="white"
        )
        title.pack(anchor="w")

        subtitle = tk.Label(
            left,
            text="AI-Powered Intelligent Classroom Management System",
            font=("Segoe UI", 10),
            bg="#172554",
            fg="#bfdbfe"
        )
        subtitle.pack(anchor="w")

        year_row = tk.Frame(left, bg="#172554")
        year_row.pack(anchor="w", pady=(3, 0))
        tk.Label(
            year_row,
            text="ACADEMIC YEAR",
            font=("Segoe UI", 8, "bold"),
            bg="#172554",
            fg="#bfdbfe"
        ).pack(side="left", padx=(0, 8))

        self.academic_year_var = tk.StringVar(value=self.selected_academic_year)
        self.academic_year_entry = tk.Entry(
            year_row, textvariable=self.academic_year_var,
            font=("Segoe UI", 9, "bold"), width=7, justify="center",
            bg="#263b68", fg="white", insertbackground="white",
            relief="flat", bd=0
        )
        self.academic_year_entry.pack(side="left", ipady=4)
        self.academic_year_entry.bind(
            "<Return>",
            lambda event: self._change_academic_year(self.academic_year_var.get().strip())
        )
        self.academic_year_refresh = tk.Button(
            year_row, text="REFRESH",
            command=lambda: self._change_academic_year(self.academic_year_var.get().strip()),
            font=("Segoe UI", 8, "bold"), bg="#0f766e", fg="white",
            activebackground="#115e59", activeforeground="white",
            relief="flat", bd=0, padx=10, pady=4, cursor="hand2"
        )
        self.academic_year_refresh.pack(side="left", padx=(6, 0))

        status = tk.Label(
            header,
            text="\u25CF SYSTEM ONLINE",
            font=("Segoe UI", 10, "bold"),
            bg="#172554",
            fg="#86efac"
        )
        status.pack(
            side="right",
            padx=35
        )

        # CLASSIQ CONNECT - parent communication shortcut
        connect_area = tk.Frame(header, bg="#172554")
        connect_area.pack(side="right", padx=(0, 20))

        connect_logo = tk.Canvas(
            connect_area,
            width=34,
            height=34,
            bg="#128c7e",
            highlightthickness=0,
            bd=0
        )
        connect_logo.pack(side="left", padx=(0, 8))
        connect_logo.create_oval(
            4, 3, 28, 27,
            fill="white",
            outline="white"
        )
        connect_logo.create_polygon(
            8, 23, 5, 31, 16, 25,
            fill="white",
            outline="white"
        )
        for dot_x in (11, 16, 21):
            connect_logo.create_oval(
                dot_x - 1.5, 13, dot_x + 1.5, 16,
                fill="#128c7e",
                outline="#128c7e"
            )

        tk.Button(
            connect_area,
            text="ClassIQ Connect",
            command=self.open_classiq_connect,
            font=("Segoe UI", 10, "bold"),
            bg="#128c7e",
            fg="white",
            activebackground="#075e54",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=13,
            pady=9,
            cursor="hand2"
        ).pack(side="left")

        self.theme_button = tk.Button(
            header,
            text="\u263e  DARK MODE",
            command=self.toggle_theme,
            font=("Segoe UI", 9, "bold"),
            bg="#263b68",
            fg="white",
            activebackground="#344d7d",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=12,
            pady=9,
            cursor="hand2"
        )
        self.theme_button.pack(side="right", padx=(0, 18))

    # =========================================================
    # THEME
    # =========================================================

    def toggle_theme(self):
        """Switch between Light Mode and Dark Mode."""
        self.current_theme = (
            "dark" if self.current_theme == "light" else "light"
        )
        try:
            self.theme_settings_file.parent.mkdir(parents=True, exist_ok=True)
            self.theme_settings_file.write_text(self.current_theme, encoding="utf-8")
        except OSError:
            pass
        self.apply_theme()

    def apply_theme(self):
        """Apply theme colors while preserving each widget's original colors."""
        dark = self.current_theme == "dark"

        # Keep the original values so switching back restores Light Mode.
        if not hasattr(self, "_theme_original_widget_options"):
            self._theme_original_widget_options = {}

        background_map = {
            "#f1f5f9": "#0b1220",
            "white": "#111c2e",
            "#ffffff": "#111c2e",
            "#f8fafc": "#111c2e",
            "#eff6ff": "#111c2e",
            "#dbeafe": "#334155",
            "#bfdbfe": "#334155",
            "#e2e8f0": "#334155",
            "#d6deea": "#334155",
            "#cbd5e1": "#334155",
        }

        foreground_map = {
            "#172033": "#e2e8f0",
            "#172554": "#e2e8f0",
            "#334155": "#e2e8f0",
            "#64748b": "#a7b4c8",
            "#667085": "#a7b4c8",
            "#475569": "#cbd5e1",
        }

        options_to_track = (
            "background", "foreground",
            "highlightbackground", "highlightcolor",
            "insertbackground",
            "activebackground", "activeforeground",
        )

        def recolor(widget):
            # Dashboard themes must never recolor separate Toplevel windows.
            try:
                if widget is not self.root and widget.winfo_toplevel() != self.root:
                    return
            except (tk.TclError, AttributeError):
                return

            try:
                widget_options = widget.configure()

                if widget not in self._theme_original_widget_options:
                    original = {}
                    for option in options_to_track:
                        if option in widget_options:
                            try:
                                original[option] = widget.cget(option)
                            except (tk.TclError, TypeError):
                                pass
                    self._theme_original_widget_options[widget] = original

                original = self._theme_original_widget_options[widget]

                for option, original_value in original.items():
                    if not isinstance(original_value, str):
                        continue

                    if not dark:
                        new_value = original_value
                    elif option in ("fg", "foreground", "activeforeground"):
                        new_value = foreground_map.get(
                            original_value.lower(), original_value
                        )
                    elif option in (
                        "bg", "background",
                        "highlightbackground", "highlightcolor",
                        "activebackground",
                    ):
                        new_value = background_map.get(
                            original_value.lower(), original_value
                        )
                    elif option == "insertbackground":
                        new_value = foreground_map.get(
                            original_value.lower(), original_value
                        )
                    else:
                        new_value = original_value

                    try:
                        widget.configure(**{option: new_value})
                    except (tk.TclError, TypeError):
                        pass

            except (tk.TclError, AttributeError):
                pass

            try:
                for child in widget.winfo_children():
                    recolor(child)
            except (tk.TclError, AttributeError):
                pass

        recolor(self.root)

        # Keep the theme control distinct and readable in both modes.
        if hasattr(self, "theme_button"):
            try:
                self.theme_button.configure(
                    text="\u2600  LIGHT MODE" if dark else "\u263e  DARK MODE",
                    bg="#334155" if dark else "#263b68",
                    fg="white",
                    activebackground="#475569" if dark else "#344d7d",
                    activeforeground="white",
                )
            except (tk.TclError, AttributeError):
                pass

        # Synchronize Matplotlib charts without changing data-series accents.
        for chart in getattr(self, "_theme_charts", []):
            try:
                fig = chart["fig"]
                ax = chart["ax"]
                chart_canvas = chart["canvas"]
                tooltip = chart.get("tooltip")

                figure_color = "#0b1220" if dark else "white"
                axes_color = "#111c2e" if dark else "white"
                text_color = "#e2e8f0" if dark else "#334155"
                tick_color = "#a7b4c8" if dark else "#64748b"
                grid_color = "#334155" if dark else "#e2e8f0"
                spine_color = "#475569" if dark else "#e2e8f0"

                fig.set_facecolor(figure_color)
                ax.set_facecolor(axes_color)

                ax.xaxis.label.set_color(
                    "#cbd5e1" if dark else "#475569"
                )
                ax.yaxis.label.set_color(
                    "#cbd5e1" if dark else "#475569"
                )
                ax.tick_params(
                    axis="both",
                    colors=tick_color,
                    labelcolor=tick_color,
                )

                for label in list(ax.get_xticklabels()) + list(ax.get_yticklabels()):
                    label.set_color(tick_color)

                for spine_name, spine in ax.spines.items():
                    if spine_name in ("top", "right", "left"):
                        # Preserve the existing hidden-spine styling.
                        continue
                    spine.set_color(spine_color)

                for gridline in ax.get_xgridlines() + ax.get_ygridlines():
                    gridline.set_color(grid_color)

                # Adapt informational text, including no-data labels.
                # Keep plotted lines, bars, markers and their accent colors intact.
                for artist in ax.texts:
                    if artist is tooltip:
                        continue
                    if artist.get_text():
                        original_color = getattr(
                            artist, "_classiq_theme_original_color", None
                        )
                        if original_color is None:
                            original_color = artist.get_color()
                            artist._classiq_theme_original_color = original_color
                        artist.set_color(
                            "#e2e8f0" if dark else original_color
                        )

                if tooltip is not None:
                    tooltip.set_color("#f8fafc" if dark else "black")
                    bbox = tooltip.get_bbox_patch()
                    if bbox is not None:
                        bbox.set_facecolor(
                            "#1e293b" if dark else "white"
                        )
                        bbox.set_edgecolor(
                            "#64748b" if dark else "#94a3b8"
                        )

                chart_canvas.get_tk_widget().configure(
                    bg=figure_color
                )
                chart_canvas.draw_idle()

            except (KeyError, tk.TclError, AttributeError, TypeError, ValueError):
                # A chart-specific theme issue must not interrupt the dashboard.
                continue

        # Explicitly synchronize the main dashboard surfaces.
        surface_color = "#0b1220" if dark else "#f1f5f9"
        try:
            self.root.configure(bg=surface_color)
            self.dashboard_canvas.configure(bg=surface_color)
            self.dashboard_frame.configure(bg=surface_color)
        except (tk.TclError, AttributeError):
            pass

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

    def create_analytics(self):

        section = tk.Frame(
            self.dashboard_frame,
            bg="#f1f5f9"
        )
        self.analytics_section = section
        section.pack(
            fill="x",
            padx=30,
            pady=(4, 6)
        )

        heading = tk.Label(
            section,
            text="Data Science Analytics",
            font=("Segoe UI", 15, "bold"),
            bg="#f1f5f9",
            fg="#172033"
        )
        heading.pack(anchor="w")

        subheading = tk.Label(
            section,
            text="Visual insights generated directly from ClassIQ AI records",
            font=("Segoe UI", 9),
            bg="#f1f5f9",
            fg="#64748b"
        )
        subheading.pack(
            anchor="w",
            pady=(1, 6)
        )

        # Evidence-based academic indicators; existing charts remain unchanged.
        self.create_academic_insights(section)

        charts_frame = tk.Frame(
            section,
            bg="#f1f5f9"
        )
        charts_frame.pack(fill="x")

        self.create_attendance_chart(charts_frame)
        self.create_performance_chart(charts_frame)


    def create_academic_insights(self, parent):
        """Show transparent class-health metrics and rule-based warnings."""
        result = analyze_class(
            self.students_df,
            self.attendance_df,
            self.marks_df,
        )

        panel = tk.Frame(
            parent,
            bg="white",
            highlightbackground="#d6deea",
            highlightthickness=1,
        )
        panel.pack(fill="x", pady=(0, 8))

        tk.Label(
            panel,
            text="CLASS HEALTH & EARLY WARNING",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            fg="#172554",
        ).pack(anchor="w", padx=12, pady=(8, 3))

        index = result["class_health_index"]
        index_text = "Unavailable" if index is None else f"{index:.1f}/100"
        average = result["class_average_percentage"]
        average_text = "Unavailable" if average is None else f"{average:.1f}%"
        attendance_rate = result["attendance_rate_percentage"]
        attendance_text = (
            "Unavailable (need PRESENT and ABSENT records)"
            if attendance_rate is None
            else f"{attendance_rate:.1f}%"
        )

        # Show today's recorded attendance separately from the historical rate.
        today_text = "Today's attendance: no records recorded yet"
        if not self.attendance_df.empty:
            if {"Date", "Status"}.issubset(self.attendance_df.columns):
                parsed_dates = pd.to_datetime(
                    self.attendance_df["Date"], errors="coerce"
                ).dt.date
                today_rows = self.attendance_df.loc[
                    parsed_dates == datetime.now().date()
                ]
                if not today_rows.empty:
                    statuses = (
                        today_rows["Status"]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                        .str.upper()
                    )
                    present_today = int((statuses == "PRESENT").sum())
                    absent_today = int((statuses == "ABSENT").sum())
                    late_today = int((statuses == "LATE").sum())
                    leave_today = int(statuses.isin(
                        ["LEAVE", "APPROVED LEAVE"]
                    ).sum())
                    valid_today = present_today + absent_today

                    if valid_today:
                        today_rate = present_today / valid_today * 100
                        today_text = (
                            f"Today's recorded rate (PRESENT/ABSENT only): "
                            f"{today_rate:.1f}%  |  Present: {present_today}, "
                            f"Absent: {absent_today}, Late: {late_today}, "
                            f"Leave: {leave_today}"
                        )
                    else:
                        today_text = (
                            "Today's attendance: no PRESENT/ABSENT entries yet"
                            f"  |  Late: {late_today}, Leave: {leave_today}"
                        )
            else:
                today_text = (
                    "Today's attendance: Date/Status fields unavailable"
                )

        summary = (
            f"Class Health Index: {index_text}  |  "
            f"Status: {result['health_status']}\n"
            f"Class average: {average_text}  |  "
            f"Attendance rate: {attendance_text}  |  "
            f"Active students: {result['active_students']}\n"
            f"{today_text}"
        )
        tk.Label(
            panel,
            text=summary,
            font=("Segoe UI", 9),
            bg="white",
            fg="#334155",
            justify="left",
            anchor="w",
            wraplength=1080,
        ).pack(fill="x", anchor="w", padx=12, pady=2)

        risk_students = result["risk_students"]
        if risk_students:
            risk_lines = []
            for student in risk_students[:3]:
                identity = student["name"] or student["student_id"]
                reason_texts = []
                for reason in student["reasons"]:
                    if reason["type"] == "Low attendance":
                        reason_texts.append(
                            f"low attendance ({reason['value']:.1f}%)"
                        )
                    elif reason["type"] == "Repeated low assessment scores":
                        reason_texts.append(
                            f"{reason['count']} assessments below "
                            f"{reason['threshold']:.0f}%"
                        )
                risk_lines.append(
                    f"{identity}: {', '.join(reason_texts)}"
                )
            risk_text = "Review flagged students: " + "; ".join(risk_lines)
            if len(risk_students) > 3:
                risk_text += f"; and {len(risk_students) - 3} more"
            risk_color = "#b91c1c"
        else:
            risk_text = (
                "No students flagged by the current rules; "
                "this does not prove that every student is risk-free."
            )
            risk_color = "#475569"

        tk.Label(
            panel,
            text=risk_text,
            font=("Segoe UI", 9),
            bg="white",
            fg=risk_color,
            justify="left",
            anchor="w",
            wraplength=1080,
        ).pack(fill="x", anchor="w", padx=12, pady=2)

        if result["quality_notes"]:
            warnings = "Data quality: " + " ".join(
                result["quality_notes"][:2]
            )
            if len(result["quality_notes"]) > 2:
                warnings += (
                    f" (+{len(result['quality_notes']) - 2} more warnings)"
                )
            warning_color = "#92400e"
        else:
            warnings = "Data quality: no warnings detected by current checks."
            warning_color = "#047857"

        tk.Label(
            panel,
            text=warnings,
            font=("Segoe UI", 8),
            bg="white",
            fg=warning_color,
            justify="left",
            anchor="w",
            wraplength=1080,
        ).pack(fill="x", anchor="w", padx=12, pady=(2, 8))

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
            padx=3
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

        hover_line = None
        hover_dates = []
        hover_values = []

        card = self.create_chart_card(parent, "Attendance Trend", 0)

        fig = Figure(figsize=(5.35, 1.55), dpi=95, facecolor="white")
        ax = fig.add_subplot(111)
        ax.set_facecolor("white")

        if not self.attendance_df.empty and "Date" in self.attendance_df.columns:
            data = self.attendance_df.copy()
            data["Date"] = pd.to_datetime(data["Date"], errors="coerce")
            data = data.dropna(subset=["Date"])

            if not data.empty and "Status" in data.columns:
                data["Present"] = (
                    data["Status"].astype(str).str.strip().str.upper().eq("PRESENT")
                )
                trend = data.groupby(data["Date"].dt.date)["Present"].sum()

                if not trend.empty:
                    x_pos = list(range(len(trend)))
                    values = trend.values

                    ax.fill_between(
                        x_pos, values, 0,
                        color="#0d9488", alpha=0.13, zorder=1
                    )
                    hover_dates = [str(day) for day in trend.index]
                    hover_values = [int(value) for value in values]

                    hover_line, = ax.plot(
                        x_pos, values,
                        color="#0f766e",
                        marker="o",
                        markersize=4.5,
                        markerfacecolor="white",
                        markeredgecolor="#0f766e",
                        markeredgewidth=1.5,
                        linewidth=2.2,
                        solid_capstyle="round",
                        zorder=3
                    )

                    # Keep date labels readable when there are many dates.
                    step = max(1, (len(trend) + 6) // 7)
                    ticks = x_pos[::step]
                    if x_pos and ticks[-1] != x_pos[-1]:
                        ticks.append(x_pos[-1])

                    ax.set_xticks(ticks)
                    ax.set_xticklabels(
                        [str(trend.index[i])[5:] for i in ticks],
                        rotation=0,
                        ha="center"
                    )
                    ax.set_ylim(bottom=0)
                    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
                    ax.set_ylabel("Present", fontsize=8, color="#475569", labelpad=5)
                    ax.set_xlabel("Date", fontsize=8, color="#475569", labelpad=2)
                    ax.tick_params(axis="both", labelsize=7, length=0, colors="#64748b")
                    ax.grid(axis="y", color="#e2e8f0", linestyle="--", linewidth=0.7)
                    ax.set_axisbelow(True)

                    for side in ("top", "right", "left"):
                        ax.spines[side].set_visible(False)
                    ax.spines["bottom"].set_color("#e2e8f0")
                else:
                    self.show_no_data(ax, "No attendance data available")
            elif not data.empty:
                self.show_no_data(ax, "Status column not available")
            else:
                self.show_no_data(ax, "No valid attendance dates")
        else:
            self.show_no_data(ax, "No attendance data available")

        fig.tight_layout(pad=1.2)
        canvas = FigureCanvasTkAgg(fig, master=card)
        canvas.draw()

        if hover_line is not None:
            tooltip = ax.annotate(
                "",
                xy=(0, 0),
                xytext=(9, 9),
                textcoords="offset points",
                bbox=dict(boxstyle="round,pad=0.35", fc="white", ec="#94a3b8"),
                fontsize=8,
                zorder=10
            )
            tooltip.set_visible(False)

            def on_attendance_hover(event):
                if event.inaxes != ax:
                    if tooltip.get_visible():
                        tooltip.set_visible(False)
                        canvas.draw_idle()
                    return

                contains, details = hover_line.contains(event)
                if contains and details.get("ind"):
                    index = details["ind"][0]
                    tooltip.xy = (index, hover_values[index])
                    tooltip.set_text(
                        f"Date: {hover_dates[index]}\\n"
                        f"Present: {hover_values[index]}"
                    )
                    tooltip.set_visible(True)
                    canvas.draw_idle()
                elif tooltip.get_visible():
                    tooltip.set_visible(False)
                    canvas.draw_idle()

            canvas.mpl_connect("motion_notify_event", on_attendance_hover)

        # Register this chart so Light/Dark Mode can update its presentation.
        if not hasattr(self, "_theme_charts"):
            self._theme_charts = []
        self._theme_charts.append({
            "fig": fig,
            "ax": ax,
            "canvas": canvas,
            "tooltip": tooltip if hover_line is not None else None,
        })

        canvas.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=3)

    def create_performance_chart(self, parent):

        hover_bars = []
        hover_grades = []
        hover_counts = []

        card = self.create_chart_card(parent, "Performance Distribution", 1)

        fig = Figure(figsize=(5.35, 1.55), dpi=95, facecolor="white")
        ax = fig.add_subplot(111)
        ax.set_facecolor("white")

        if not self.marks_df.empty and "Grade" in self.marks_df.columns:
            grades = (
                self.marks_df["Grade"].astype(str).str.upper().str.strip()
            )
            grade_counts = grades.value_counts()

            if not grade_counts.empty:
                bars = ax.bar(
                    grade_counts.index,
                    grade_counts.values,
                    width=0.56,
                    color="#6366f1",
                    edgecolor="white",
                    linewidth=1.2,
                    zorder=3
                )

                hover_bars = list(bars)
                hover_grades = [str(grade) for grade in grade_counts.index]
                hover_counts = [int(value) for value in grade_counts.values]

                for bar in bars:
                    bar.set_linewidth(1.2)
                    height = bar.get_height()
                    ax.annotate(
                        str(int(height)),
                        (bar.get_x() + bar.get_width() / 2, height),
                        xytext=(0, 4),
                        textcoords="offset points",
                        ha="center",
                        va="bottom",
                        fontsize=8,
                        fontweight="bold",
                        color="#334155"
                    )

                ax.set_ylabel("Assessments", fontsize=8, color="#475569", labelpad=5)
                ax.set_xlabel("Grade", fontsize=8, color="#475569", labelpad=2)
                ax.tick_params(axis="both", labelsize=7, length=0, colors="#64748b")
                ax.yaxis.set_major_locator(MaxNLocator(integer=True))
                ax.grid(axis="y", color="#e2e8f0", linestyle="--", linewidth=0.7)
                ax.set_axisbelow(True)
                ax.set_ylim(bottom=0)
                ax.margins(y=0.22)

                for side in ("top", "right", "left"):
                    ax.spines[side].set_visible(False)
                ax.spines["bottom"].set_color("#e2e8f0")
            else:
                self.show_no_data(ax, "No grade data available")
        else:
            self.show_no_data(ax, "No grade data available")

        fig.tight_layout(pad=1.2)
        canvas = FigureCanvasTkAgg(fig, master=card)
        canvas.draw()

        if hover_bars:
            tooltip = ax.annotate(
                "",
                xy=(0, 0),
                xytext=(0, 9),
                textcoords="offset points",
                ha="center",
                bbox=dict(boxstyle="round,pad=0.35", fc="white", ec="#94a3b8"),
                fontsize=8,
                zorder=10
            )
            tooltip.set_visible(False)

            def on_performance_hover(event):
                if event.inaxes != ax:
                    if tooltip.get_visible():
                        tooltip.set_visible(False)
                        canvas.draw_idle()
                    return

                for index, bar in enumerate(hover_bars):
                    contains, _ = bar.contains(event)
                    if contains:
                        tooltip.xy = (
                            bar.get_x() + bar.get_width() / 2,
                            bar.get_height()
                        )
                        tooltip.set_text(
                            f"Grade: {hover_grades[index]}\\n"
                            f"Assessments: {hover_counts[index]}"
                        )
                        tooltip.set_visible(True)
                        canvas.draw_idle()
                        return

                if tooltip.get_visible():
                    tooltip.set_visible(False)
                    canvas.draw_idle()

            canvas.mpl_connect("motion_notify_event", on_performance_hover)

        # Register this chart so Light/Dark Mode can update its presentation.
        if not hasattr(self, "_theme_charts"):
            self._theme_charts = []
        self._theme_charts.append({
            "fig": fig,
            "ax": ax,
            "canvas": canvas,
            "tooltip": tooltip if hover_bars else None,
        })

        canvas.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=3)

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
            self.dashboard_frame,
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


    # =========================================================
    # QUICK EXPORT
    # =========================================================

    def create_upcoming_holidays(self):
        """Display future holidays using the existing Holiday Manager."""
        panel = tk.Frame(
            self.dashboard_frame,
            bg="#EFF6FF",
            highlightbackground="#BFDBFE",
            highlightthickness=1,
        )
        panel.pack(fill="x", padx=30, pady=(4, 6))

        today = datetime.now().date()
        upcoming = []
        unavailable = False

        try:
            for holiday in get_holidays():
                raw_date = holiday.get("date")
                holiday_date = None

                if isinstance(raw_date, datetime):
                    holiday_date = raw_date.date()
                elif isinstance(raw_date, date):
                    holiday_date = raw_date
                elif raw_date:
                    value = str(raw_date).strip()
                    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"):
                        try:
                            holiday_date = datetime.strptime(
                                value[:10], fmt
                            ).date()
                            break
                        except ValueError:
                            continue

                if (
                    holiday_date
                    and holiday_date.year == int(self.selected_academic_year)
                    and holiday_date >= today
                ):
                    upcoming.append((
                        holiday_date,
                        str(holiday.get("name") or "Unnamed holiday"),
                    ))

            upcoming.sort(key=lambda item: item[0])

        except Exception:
            unavailable = True

        tk.Label(
            panel,
            text="UPCOMING HOLIDAYS",
            font=("Segoe UI", 10, "bold"),
            bg="#EFF6FF",
            fg="#1E3A8A",
        ).pack(side="left", padx=(14, 10), pady=10)

        if unavailable:
            summary = "Calendar could not be read; count unavailable."
            badge = "CHECK CALENDAR"
            badge_bg = "#FEE2E2"
            badge_fg = "#991B1B"
        elif upcoming:
            next_date, next_name = upcoming[0]
            summary = (
                f"Next: {next_date.strftime('%d %b %Y')} - {next_name}"
            )
            badge = f"{len(upcoming)} upcoming"
            badge_bg = "#DBEAFE"
            badge_fg = "#1D4ED8"
        else:
            summary = "No future holidays are registered."
            badge = "0 upcoming"
            badge_bg = "#E2E8F0"
            badge_fg = "#334155"

        tk.Label(
            panel,
            text=summary,
            font=("Segoe UI", 9),
            bg="#EFF6FF",
            fg="#334155",
            anchor="w",
        ).pack(side="left", fill="x", expand=True, padx=4, pady=10)

        tk.Label(
            panel,
            text=badge,
            font=("Segoe UI", 9, "bold"),
            bg=badge_bg,
            fg=badge_fg,
            padx=10,
            pady=5,
        ).pack(side="right", padx=12, pady=7)


    def create_quick_export(self):
        bar = tk.Frame(self.dashboard_frame, bg="#f1f5f9")
        bar.pack(fill="x", padx=30, pady=(4, 5))

        tk.Label(
            bar,
            text="QUICK EXPORT",
            font=("Segoe UI", 10, "bold"),
            bg="#f1f5f9",
            fg="#172554"
        ).pack(side="left", padx=(0, 12))

        tk.Button(
            bar,
            text="Export Excel",
            command=self.export_summary_excel,
            font=("Segoe UI", 9, "bold"),
            bg="#047857",
            fg="white",
            activebackground="#065f46",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2"
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            bar,
            text="Export PDF",
            command=self.export_summary_pdf,
            font=("Segoe UI", 9, "bold"),
            bg="#1d4ed8",
            fg="white",
            activebackground="#1e40af",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2"
        ).pack(side="left")


        tk.Button(
            bar,
            text="Activity Log",
            command=self.open_activity_log,
            font=("Segoe UI", 9, "bold"),
            bg="#475569",
            fg="white",
            activebackground="#334155",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2"
        ).pack(side="left", padx=(8, 0))

        tk.Button(
            bar,
            text="Backup & Restore",
            command=self.open_backup_restore,
            font=("Segoe UI", 9, "bold"),
            bg="#7c3aed",
            fg="white",
            activebackground="#6d28d9",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2"
        ).pack(side="left", padx=(8, 0))

    def open_backup_restore(self):
        win = tk.Toplevel(self.root)
        win.title("ClassIQ AI - Backup & Restore")
        win.geometry("720x440")
        win.minsize(600, 360)

        backup_dir = (
            Path(__file__).resolve().parents[2]
            / "backups"
            / "excel_workbooks"
        )
        backup_dir.mkdir(parents=True, exist_ok=True)

        tk.Label(
            win,
            text="Excel Workbook Backup & Restore",
            font=("Segoe UI", 15, "bold")
        ).pack(pady=(14, 5))

        tk.Label(
            win,
            text="Create backups or restore a previously saved workbook.",
            font=("Segoe UI", 9)
        ).pack(pady=(0, 10))

        list_frame = tk.Frame(win)
        list_frame.pack(fill="both", expand=True, padx=18, pady=5)

        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side="right", fill="y")

        backup_list = tk.Listbox(
            list_frame,
            font=("Consolas", 10),
            yscrollcommand=scrollbar.set,
            height=12,
            exportselection=False
        )
        backup_list.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=backup_list.yview)

        def refresh_backups():
            backup_list.delete(0, tk.END)
            files = sorted(
                backup_dir.glob("SMARTCLASS_AI_BACKUP_*.xlsx"),
                key=lambda item: item.stat().st_mtime,
                reverse=True
            )
            for item in files:
                backup_list.insert(tk.END, item.name)

            if not files:
                backup_list.insert(tk.END, "No backups found yet.")

        def create_workbook_backup():
            source_file = Path(EXCEL_FILE)

            if not source_file.is_file():
                messagebox.showerror(
                    "Backup Error",
                    f"Workbook not found:\n{source_file}",
                    parent=win
                )
                return

            timestamp = datetime.now().strftime(
                "%Y-%m-%d_%H-%M-%S_%f"
            )
            destination = backup_dir / (
                f"SMARTCLASS_AI_BACKUP_{timestamp}.xlsx"
            )

            try:
                shutil.copy2(source_file, destination)
                refresh_backups()
                messagebox.showinfo(
                    "Backup Created",
                    f"Workbook backup saved successfully:\n\n{destination}",
                    parent=win
                )
            except Exception as exc:
                messagebox.showerror(
                    "Backup Error",
                    f"Could not create backup:\n{exc}",
                    parent=win
                )

        def restore_workbook_backup():
            selected = backup_list.curselection()

            if not selected:
                messagebox.showwarning(
                    "Select Backup",
                    "Please select a backup from the list first.",
                    parent=win
                )
                return

            filename = backup_list.get(selected[0])

            if not filename.startswith("SMARTCLASS_AI_BACKUP_"):
                messagebox.showwarning(
                    "Select Backup",
                    "Please select a valid workbook backup.",
                    parent=win
                )
                return

            backup_file = (backup_dir / filename).resolve()
            expected_dir = backup_dir.resolve()

            if (
                backup_file.parent != expected_dir
                or backup_file.suffix.lower() != ".xlsx"
                or not backup_file.is_file()
            ):
                messagebox.showerror(
                    "Restore Error",
                    "The selected backup file is invalid.",
                    parent=win
                )
                return

            confirmed = messagebox.askyesno(
                "Confirm Restore",
                "Restoring will replace the current workbook and may "
                "remove newer changes.\n\n"
                "A safety backup of the current workbook will be "
                "created first.\n\n"
                "Continue?",
                parent=win
            )

            if not confirmed:
                return

            source_file = Path(EXCEL_FILE)

            import os
            import tempfile

            temp_file = None
            try:
                if not source_file.is_file():
                    raise FileNotFoundError(
                        f"Current workbook not found: {source_file}"
                    )

                # Validate the selected backup before touching the live workbook.
                required_sheets = {
                    "01_Students",
                    "02_Attendance",
                    "03_Assignments",
                    "04_Assignment_Status",
                    "05_Tests",
                    "06_Module_Papers",
                    "07_Exams",
                    "08_Marks",
                    "09_Leaves",
                    "10_Monthly_Report",
                    "11_Performance",
                    "12_Dashboard",
                    "13_Settings",
                    "14_System_Log",
                    "15_Academic_Calendar",
                }

                with pd.ExcelFile(backup_file, engine="openpyxl") as workbook:
                    missing = required_sheets.difference(workbook.sheet_names)
                    if missing:
                        raise ValueError(
                            "Backup is missing required sheets: "
                            + ", ".join(sorted(missing))
                        )

                # Stage the backup in the same directory for atomic replacement.
                fd, temp_name = tempfile.mkstemp(
                    prefix="SMARTCLASS_AI_RESTORE_",
                    suffix=".xlsx",
                    dir=str(source_file.parent)
                )
                os.close(fd)
                temp_file = Path(temp_name)
                shutil.copy2(backup_file, temp_file)

                # Add the Academic Sessions sheet to legacy backups when absent.
                # This migration only affects the staged copy, never the live workbook.
                from openpyxl import load_workbook

                session_sheet = "17_Academic_Sessions"
                session_headers = [
                    "Session_ID",
                    "Session_Name",
                    "Start_Date",
                    "End_Date",
                    "Status",
                    "Notes",
                    "Created_At",
                    "Updated_At",
                ]

                migration_wb = load_workbook(temp_file)
                try:
                    if session_sheet not in migration_wb.sheetnames:
                        session_ws = migration_wb.create_sheet(session_sheet)
                        session_ws.append(session_headers)
                        migration_wb.save(temp_file)
                    else:
                        session_ws = migration_wb[session_sheet]
                        actual_headers = [
                            cell.value for cell in session_ws[1]
                        ]
                        if actual_headers != session_headers:
                            raise ValueError(
                                "Backup ki 17_Academic_Sessions sheet ke "
                                "headers invalid hain. Restore cancel kar diya."
                            )
                finally:
                    migration_wb.close()

                # Preserve and validate Student Promotion History.
                promotion_sheet = "16_Student_Promotion_History"
                promotion_headers = [
                    "Timestamp", "Student_ID", "Name",
                    "Previous_Course", "Previous_Batch", "Previous_Section",
                    "New_Course", "New_Batch", "New_Section",
                    "Academic_Year", "Notes", "Result",
                ]

                promotion_wb = load_workbook(temp_file)
                try:
                    if promotion_sheet not in promotion_wb.sheetnames:
                        promotion_ws = promotion_wb.create_sheet(promotion_sheet)
                        promotion_ws.append(promotion_headers)
                        promotion_wb.save(temp_file)
                    else:
                        promotion_ws = promotion_wb[promotion_sheet]
                        actual_headers = [
                            promotion_ws.cell(1, c).value
                            for c in range(1, len(promotion_headers) + 1)
                        ]
                        if actual_headers != promotion_headers:
                            raise ValueError(
                                "Backup ki 16_Student_Promotion_History sheet ke "
                                "headers invalid hain. Restore cancel kar diya."
                            )
                finally:
                    promotion_wb.close()

                # Validate the staged copy as well.
                with pd.ExcelFile(temp_file) as staged:
                    missing = required_sheets.difference(staged.sheet_names)
                    if missing:
                        raise ValueError(
                            "Staged workbook is missing required sheets: "
                            + ", ".join(sorted(missing))
                        )

                timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S_%f")
                safety_file = backup_dir / (
                    f"SMARTCLASS_AI_PRE_RESTORE_{timestamp}.xlsx"
                )

                # Preserve the current workbook before replacing it.
                shutil.copy2(source_file, safety_file)

                # Atomic replacement: if this fails, the original remains in place.
                os.replace(temp_file, source_file)
                temp_file = None

                messagebox.showinfo(
                    "Restore Complete",
                    "Workbook restored successfully.\n\n"
                    f"Safety backup:\n{safety_file}",
                    parent=win
                )

                refresh_backups()
                self.load_data()

            except Exception as exc:
                if temp_file is not None:
                    try:
                        if temp_file.exists():
                            temp_file.unlink()
                    except OSError:
                        pass

                messagebox.showerror(
                    "Restore Error",
                    "Restore could not be completed. The original workbook "
                    "is preserved unless replacement had already succeeded. "
                    "If Excel has the workbook open, close it and try again.\n\n"
                    f"Details: {exc}",
                    parent=win
                )

        button_bar = tk.Frame(win)
        button_bar.pack(fill="x", padx=18, pady=14)

        tk.Button(
            button_bar,
            text="Create Backup",
            command=create_workbook_backup,
            bg="#047857",
            fg="white",
            padx=12,
            pady=7
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            button_bar,
            text="Refresh List",
            command=refresh_backups,
            padx=12,
            pady=7
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            button_bar,
            text="Restore Selected",
            command=restore_workbook_backup,
            bg="#b45309",
            fg="white",
            padx=12,
            pady=7
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            button_bar,
            text="Close",
            command=win.destroy,
            padx=12,
            pady=7
        ).pack(side="right")

        refresh_backups()

    def _get_export_summary(self):
        students = self.students_df.copy()
        attendance = self.attendance_df.copy()
        marks = self.marks_df.copy()

        summary_rows = [
            ["Metric", "Value"],
            ["Total student records", len(students)],
            ["Attendance records", len(attendance)],
            ["Assessment records", len(marks)],
        ]

        if "Percentage" in marks.columns:
            percentages = pd.to_numeric(
                marks["Percentage"], errors="coerce"
            )
            valid = percentages.dropna()
            average = round(float(valid.mean()), 2) if not valid.empty else None
            below_40 = int((valid < 40).sum())
            summary_rows.extend([
                ["Average assessment percentage",
                 average if average is not None else "N/A"],
                ["Assessment records below 40%", below_40],
            ])

        grade_rows = [["Grade", "Assessment Count"]]
        if "Grade" in marks.columns:
            grades = marks["Grade"].dropna().astype(str).str.strip()
            for grade, count in grades.value_counts().sort_index().items():
                grade_rows.append([grade, int(count)])

        attendance_rows = [["Attendance Status", "Record Count"]]
        if "Status" in attendance.columns:
            statuses = (
                attendance["Status"]
                .fillna("Unknown")
                .astype(str)
                .str.strip()
                .str.upper()
            )
            for status, count in statuses.value_counts().sort_index().items():
                attendance_rows.append([status, int(count)])

        return summary_rows, grade_rows, attendance_rows

    def export_summary_excel(self):
        try:
            output_dir = Path(__file__).resolve().parents[2] / "exports"
            output_dir.mkdir(parents=True, exist_ok=True)

            filename = output_dir / (
                "ClassIQ_School_Summary_"
                + datetime.now().strftime("%Y%m%d_%H%M%S")
                + ".xlsx"
            )

            summary, grades, attendance = self._get_export_summary()

            with pd.ExcelWriter(filename, engine="openpyxl") as writer:
                pd.DataFrame(
                    summary[1:], columns=summary[0]
                ).to_excel(writer, sheet_name="School Summary", index=False)

                pd.DataFrame(
                    grades[1:], columns=grades[0]
                ).to_excel(writer, sheet_name="Grade Distribution", index=False)

                pd.DataFrame(
                    attendance[1:], columns=attendance[0]
                ).to_excel(writer, sheet_name="Attendance Summary", index=False)

            try:
                self._log_activity(
                    "Excel Summary Export", "Success", str(filename)
                )
            except Exception as log_exc:
                print(f"Activity log warning (Excel export): {log_exc}")

            messagebox.showinfo(
                "Export Complete",
                f"School summary exported successfully:\n{filename}",
                parent=self.root
            )
        except Exception as exc:
            try:
                self._log_activity(
                    "Excel Summary Export", "Failed", str(exc)
                )
            except Exception as log_exc:
                print(f"Activity log warning (Excel failure): {log_exc}")
            messagebox.showerror(
                "Excel Export Error",
                str(exc),
                parent=self.root
            )

    def _show_pdf_export_success(self, filename):
        """Show a PDF success dialog with an option to open the generated file."""
        dialog = tk.Toplevel(self.root)
        dark = self.current_theme == "dark"
        panel_bg = "#111c2e" if dark else "#F8FAFC"
        text_fg = "#e2e8f0" if dark else "#334155"
        dialog.title("PDF Export Complete")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        dialog.configure(bg=panel_bg)

        content = tk.Frame(dialog, bg=panel_bg, padx=24, pady=20)
        content.pack(fill="both", expand=True)

        tk.Label(
            content,
            text="PDF summary exported successfully",
            font=("Segoe UI", 13, "bold"),
            bg=panel_bg,
            fg="#86efac" if dark else "#166534"
        ).pack(anchor="w", pady=(0, 10))

        tk.Label(
            content,
            text=f"Saved file:\n{filename}",
            font=("Segoe UI", 9),
            bg=panel_bg,
            fg=text_fg,
            justify="left",
            wraplength=520
        ).pack(anchor="w", pady=(0, 18))

        buttons = tk.Frame(content, bg=panel_bg)
        buttons.pack(fill="x")

        def open_pdf():
            try:
                open_file = getattr(os, "startfile", None)
                if open_file is None:
                    raise OSError(
                        "Automatic PDF opening is supported on Windows only."
                    )
                open_file(str(filename))
            except Exception as exc:
                try:
                    self._log_activity("PDF Summary Opened", "Failed", str(exc))
                except Exception as log_exc:
                    print(f"Activity log warning (PDF open failure): {log_exc}")

                messagebox.showerror(
                    "Open PDF Error",
                    f"The PDF was created, but could not be opened automatically.\n\n"
                    f"{exc}\n\nYou can open it manually:\n{filename}",
                    parent=dialog
                )
                return

            try:
                self._log_activity("PDF Summary Opened", "Success", str(filename))
            except Exception as log_exc:
                print(f"Activity log warning (PDF opened): {log_exc}")

            dialog.destroy()

        tk.Button(
            buttons,
            text="Open PDF Now",
            command=open_pdf,
            font=("Segoe UI", 9, "bold"),
            bg="#166534",
            fg="white",
            activebackground="#14532D",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=16,
            pady=8,
            cursor="hand2"
        ).pack(side="right", padx=(8, 0))

        tk.Button(
            buttons,
            text="Close",
            command=dialog.destroy,
            font=("Segoe UI", 9),
            bg="#334155" if dark else "#E2E8F0",
            fg=text_fg,
            activebackground="#475569" if dark else "#CBD5E1",
            relief="flat",
            bd=0,
            padx=16,
            pady=8,
            cursor="hand2"
        ).pack(side="right")

        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.update_idletasks()

        try:
            self.root.update_idletasks()
            x = self.root.winfo_rootx() + max(
                (self.root.winfo_width() - dialog.winfo_width()) // 2, 0
            )
            y = self.root.winfo_rooty() + max(
                (self.root.winfo_height() - dialog.winfo_height()) // 2, 0
            )
            dialog.geometry(f"+{x}+{y}")
        except tk.TclError:
            pass

        try:
            dialog.grab_set()
            dialog.focus_force()
        except tk.TclError:
            pass
    def export_summary_pdf(self):
        try:
            output_dir = Path(__file__).resolve().parents[2] / "exports"
            output_dir.mkdir(parents=True, exist_ok=True)

            filename = output_dir / (
                "ClassIQ_School_Summary_"
                + datetime.now().strftime("%Y%m%d_%H%M%S")
                + ".pdf"
            )

            summary, grades, attendance = self._get_export_summary()
            styles = getSampleStyleSheet()
            story = [
                Paragraph("ClassIQ AI - School Summary", styles["Title"]),
                Paragraph(
                    "Generated: " + datetime.now().strftime("%d %B %Y, %I:%M %p"),
                    styles["Normal"]
                ),
                Spacer(1, 16),
                Paragraph("School Overview", styles["Heading2"]),
            ]

            for title, rows in [
                ("School Overview", summary),
                ("Grade Distribution", grades),
                ("Attendance Summary", attendance),
            ]:
                if title != "School Overview":
                    story.append(Spacer(1, 12))
                    story.append(Paragraph(title, styles["Heading2"]))

                table = Table(rows, repeatRows=1, hAlign="LEFT")
                table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                    ("PADDING", (0, 0), (-1, -1), 7),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]))
                story.append(table)

            SimpleDocTemplate(
                str(filename),
                pagesize=A4,
                title="ClassIQ AI School Summary"
            ).build(story)

            try:
                self._log_activity(
                    "PDF Summary Export", "Success", str(filename)
                )
            except Exception as log_exc:
                print(f"Activity log warning (PDF export): {log_exc}")

            self._show_pdf_export_success(filename)
        except Exception as exc:
            try:
                self._log_activity(
                    "PDF Summary Export", "Failed", str(exc)
                )
            except Exception as log_exc:
                print(f"Activity log warning (PDF failure): {log_exc}")
            messagebox.showerror(
                "PDF Export Error",
                str(exc),
                parent=self.root
            )


    def _log_activity(self, action, result, details=""):
        """Append one activity to the existing Excel system log."""
        from openpyxl import load_workbook

        workbook_path = Path(EXCEL_FILE)
        if not workbook_path.exists():
            raise FileNotFoundError(f"Workbook not found: {workbook_path}")

        wb = load_workbook(workbook_path)
        try:
            sheet_name = "14_System_Log"
            if sheet_name not in wb.sheetnames:
                raise ValueError(
                    "Existing 14_System_Log sheet was not found; "
                    "the workbook structure was left unchanged."
                )

            ws = wb[sheet_name]
            expected = ["Timestamp", "User", "Action", "Result", "Details"]
            existing = [
                str(ws.cell(row=1, column=i).value or "").strip()
                for i in range(1, 6)
            ]

            if existing != expected:
                raise ValueError(
                    "System Log column headers do not match the expected "
                    "structure. No row was added."
                )

            ws.append([
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "Admin",
                str(action),
                str(result),
                str(details)
            ])
            wb.save(workbook_path)
        finally:
            wb.close()

    def open_activity_log(self):
        import tkinter as tk
        from tkinter import ttk, messagebox
        from datetime import datetime

        win = tk.Toplevel(self.root)
        win.title("SYSTEM ACTIVITY LOG")
        win.geometry("1100x620")
        win.minsize(800, 450)

        filters = ttk.Frame(win, padding=10)
        filters.pack(fill="x")

        ttk.Label(filters, text="Search:").grid(row=0, column=0, padx=4, pady=4, sticky="w")
        search_var = tk.StringVar()
        search_entry = tk.Entry(filters, textvariable=search_var, width=25, bg="white", fg="#111827", insertbackground="#111827", relief="solid", bd=1)
        search_entry.grid(row=0, column=1, padx=4, pady=4)

        ttk.Label(filters, text="Start Date (YYYY-MM-DD):").grid(row=0, column=2, padx=4, pady=4, sticky="w")
        start_var = tk.StringVar()
        ttk.Entry(filters, textvariable=start_var, width=13).grid(row=0, column=3, padx=4, pady=4)

        ttk.Label(filters, text="End Date (YYYY-MM-DD):").grid(row=0, column=4, padx=4, pady=4, sticky="w")
        end_var = tk.StringVar()
        ttk.Entry(filters, textvariable=end_var, width=13).grid(row=0, column=5, padx=4, pady=4)

        count_var = tk.StringVar(value="Loading activity...")
        ttk.Label(win, textvariable=count_var, padding=(10, 0)).pack(anchor="w")

        columns = ("Timestamp", "User", "Action", "Result", "Details")
        table_frame = ttk.Frame(win, padding=10)
        table_frame.pack(fill="both", expand=True)

        tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        widths = (155, 100, 180, 90, 450)
        for col, width in zip(columns, widths):
            tree.heading(col, text=col)
            tree.column(col, width=width, minwidth=70, stretch=True)

        ybar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        xbar = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ybar.grid(row=0, column=1, sticky="ns")
        xbar.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        def load_rows():
            try:
                import openpyxl
                workbook = openpyxl.load_workbook(EXCEL_FILE, data_only=True, read_only=True)
                try:
                    if "14_System_Log" not in workbook.sheetnames:
                        messagebox.showerror("Activity Log", "System Log sheet was not found.", parent=win)
                        return
                    sheet = workbook["14_System_Log"]
                    all_rows = list(sheet.iter_rows(values_only=True))
                finally:
                    workbook.close()

                if not all_rows:
                    headers = []
                    records = []
                else:
                    headers = [str(value).strip() if value is not None else "" for value in all_rows[0]]
                    records = all_rows[1:]

                required_headers = ["Timestamp", "User", "Action", "Result", "Details"]
                missing = [header for header in required_headers if header not in headers]
                if missing:
                    messagebox.showerror("Activity Log", "Missing columns: " + ", ".join(missing), parent=win)
                    return

                indexes = {name: headers.index(name) for name in required_headers}
                rows = []
                for record in records:
                    values = []
                    for name in required_headers:
                        idx = indexes[name]
                        values.append(record[idx] if idx < len(record) else "")
                    rows.append(values)

                rows.sort(key=lambda row: str(row[0] or ""), reverse=True)
                query = search_var.get().strip().casefold()
                start_text = start_var.get().strip()
                end_text = end_var.get().strip()

                try:
                    start_date = datetime.strptime(start_text, "%Y-%m-%d").date() if start_text else None
                    end_date = datetime.strptime(end_text, "%Y-%m-%d").date() if end_text else None
                except ValueError:
                    messagebox.showwarning("Invalid Date", "Use YYYY-MM-DD for start and end dates.", parent=win)
                    return

                if start_date and end_date and start_date > end_date:
                    messagebox.showwarning("Invalid Date Range", "Start Date must not be after End Date.", parent=win)
                    return

                filtered = []
                for row in rows:
                    searchable = " ".join(str(value or "") for value in (row[1], row[2], row[3], row[4])).casefold()
                    if query and query not in searchable:
                        continue

                    timestamp = str(row[0] or "").strip()
                    row_date = None
                    if timestamp:
                        try:
                            row_date = datetime.fromisoformat(timestamp).date()
                        except ValueError:
                            try:
                                row_date = datetime.strptime(timestamp[:10], "%Y-%m-%d").date()
                            except ValueError:
                                row_date = None

                    if start_date and (row_date is None or row_date < start_date):
                        continue
                    if end_date and (row_date is None or row_date > end_date):
                        continue
                    filtered.append(row)

                tree.delete(*tree.get_children())
                for row in filtered:
                    tree.insert("", "end", values=tuple("" if value is None else str(value) for value in row))
                count_var.set(f"Showing {len(filtered)} of {len(rows)} activity records")
            except Exception as exc:
                messagebox.showerror("Activity Log Error", str(exc), parent=win)

        def clear_filters():
            search_var.set("")
            start_var.set("")
            end_var.set("")
            load_rows()

        buttons = ttk.Frame(filters)
        buttons.grid(row=1, column=0, columnspan=6, sticky="w", padx=4, pady=6)
        ttk.Button(buttons, text="Filter", command=load_rows).pack(side="left", padx=3)
        ttk.Button(buttons, text="Refresh", command=load_rows).pack(side="left", padx=3)
        ttk.Button(buttons, text="Clear Filters", command=clear_filters).pack(side="left", padx=3)
        ttk.Button(buttons, text="Close", command=win.destroy).pack(side="left", padx=3)
        ttk.Button(buttons, text="Back to Dashboard", command=win.destroy).pack(side="left", padx=3)
       
        search_entry.bind("<Return>", lambda event: load_rows())
        load_rows()

    def create_modules(self):


        section = tk.Frame(
            self.dashboard_frame,
            bg="#f1f5f9"
        )

        section.pack(
            fill="x",
            padx=30,
            pady=(5, 0)
        )

        student_count = len(self.students_df)

        count_label = tk.Label(
            section,
            text=f"Total Students: {student_count}",
            font=("Segoe UI", 10, "bold"),
            bg="#f1f5f9",
            fg="#2563eb"
        )

        count_label.pack(anchor="e", pady=(0, 2))

        heading = tk.Label(
            section,
            text="ClassIQ AI Modules",
            font=("Segoe UI", 13, "bold"),
            bg="#f1f5f9",
            fg="#172033"
        )

        heading.pack(anchor="w")

        modules = tk.Frame(
            section,
            bg="#f1f5f9"
        )

        modules.pack(
            fill="x",
            pady=(5, 0)
        )

        # Keep all five dashboard module columns equally spaced.
        for column_index in range(5):
            modules.grid_columnconfigure(
                column_index,
                weight=1,
                uniform="module_cards"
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
            "Tests, quizzes, assignments\n& presentations",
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

        # Teacher Management is placed on a separate row
        # so the existing five module cards keep their positions.
        self.create_module(
            modules,
            0,
            "TEACHER MANAGEMENT",
            "Manage teacher profiles\nand records",
            self.open_teacher_portal,
            row=1
        )

        self.create_module(
            modules,
            1,
            "FEE MANAGEMENT",
            "Monthly fees, payments\n& complete fee history",
            self.open_fee_portal,
            row=1
        )

        self.create_module(
            modules,
            2,
            "EXAMINATION",
            "Manage exams &\nsubject results",
            self.open_examination_center,
            row=1
        )

        self.create_module(
            modules,
            3,
            "REPORT CARD",
            "Generate student\nreport cards",
            self.open_report_card_center,
            row=1
        )

        

    def create_module(
        self,
        parent,
        column,
        title,
        description,
        command,
        row=0
    ):

        module_colors = {
            "STUDENTS": "#2563eb",
            "ATTENDANCE": "#059669",
            "MARKS": "#7c3aed",
            "REPORTS": "#4f46e5",
            "STUDENT 360": "#0891b2",
            "TEACHER MANAGEMENT": "#B45309",
            "FEE MANAGEMENT": "#0F766E",
            "EXAMINATION": "#0f766e",
            "REPORT CARD": "#7c3aed",
            "ANALYTICS & CHARTS": "#0F766E"
        }

        module_color = module_colors.get(
            title,
            "#2563eb"
        )

        card = tk.Frame(
            parent,
            bg="white",
            width=235,
            height=140,
            highlightbackground="#cbd5e1",
            highlightthickness=1
        )

        card.grid(
            row=row,
            column=column,
            padx=4,
            pady=4,
            sticky="n"
        )

        card.grid_propagate(False)

        accent = tk.Frame(
            card,
            bg=module_color,
            width=5
        )

        accent.pack(
            side="left",
            fill="y"
        )

        content = tk.Frame(
            card,
            bg="white"
        )

        content.pack(
            side="left",
            fill="both",
            expand=True
        )

        icon_canvas = tk.Canvas(
            content,
            width=38,
            height=34,
            bg=module_color,
            highlightthickness=0,
            bd=0
        )
        icon_canvas.pack(anchor="w", padx=10, pady=(8, 2))

        # Draw clean white vector icons without extra packages or font symbols.
        ink = "#ffffff"
        if title == "STUDENTS":
            # Two people
            icon_canvas.create_oval(8, 4, 16, 12, outline=ink, width=2)
            icon_canvas.create_oval(22, 6, 29, 13, outline=ink, width=2)
            icon_canvas.create_arc(3, 12, 21, 29, start=0, extent=180,
                                   style="arc", outline=ink, width=2)
            icon_canvas.create_arc(18, 14, 33, 29, start=0, extent=180,
                                   style="arc", outline=ink, width=2)
        elif title == "ATTENDANCE":
            # Check mark inside a circle
            icon_canvas.create_oval(4, 2, 32, 30, outline=ink, width=2)
            icon_canvas.create_line(10, 16, 15, 21, 25, 10,
                                    fill=ink, width=2.5, capstyle="round",
                                    joinstyle="round")
        elif title == "MARKS":
            # Three rising bars and a baseline
            icon_canvas.create_line(5, 29, 33, 29, fill=ink, width=2)
            icon_canvas.create_rectangle(7, 20, 12, 28, outline=ink, width=1)
            icon_canvas.create_rectangle(16, 13, 21, 28, outline=ink, width=1)
            icon_canvas.create_rectangle(25, 5, 30, 28, outline=ink, width=1)
        elif title == "REPORTS":
            # Document with text lines
            icon_canvas.create_rectangle(8, 2, 28, 31, outline=ink, width=2)
            icon_canvas.create_line(12, 10, 24, 10, fill=ink, width=1.8)
            icon_canvas.create_line(12, 16, 24, 16, fill=ink, width=1.8)
            icon_canvas.create_line(12, 22, 22, 22, fill=ink, width=1.8)
        elif title == "STUDENT 360":
            # Circular profile / 360-degree view
            icon_canvas.create_oval(5, 3, 31, 29, outline=ink, width=2)
            icon_canvas.create_oval(14, 8, 22, 16, outline=ink, width=1.8)
            icon_canvas.create_arc(10, 15, 26, 27, start=0, extent=180,
                                  style="arc", outline=ink, width=1.8)
            icon_canvas.create_line(27, 5, 33, 5, fill=ink, width=2)
            icon_canvas.create_line(33, 5, 33, 11, fill=ink, width=2)

        elif title == "TEACHER MANAGEMENT":
            # Teacher profile with an academic board
            icon_canvas.create_oval(5, 3, 17, 15, outline=ink, width=2)
            icon_canvas.create_arc(2, 13, 20, 32, start=0, extent=180, style="arc", outline=ink, width=2)
            icon_canvas.create_rectangle(22, 5, 35, 25, outline=ink, width=2)
            icon_canvas.create_line(25, 11, 32, 11, fill=ink, width=1.5)
            icon_canvas.create_line(25, 16, 32, 16, fill=ink, width=1.5)
            icon_canvas.create_line(25, 21, 30, 21, fill=ink, width=1.5)

        elif title == "FEE MANAGEMENT":
            # Wallet and payment icon
            icon_canvas.create_rectangle(4, 8, 33, 27, outline=ink, width=2)
            icon_canvas.create_line(4, 12, 33, 12, fill=ink, width=2)
            icon_canvas.create_rectangle(22, 15, 35, 23, outline=ink, width=2)
            icon_canvas.create_oval(25, 17, 28, 20, outline=ink, width=1.5)

        elif title == "EXAMINATION":
            # Examination paper and pencil
            icon_canvas.create_rectangle(7, 2, 29, 31, outline=ink, width=2)
            icon_canvas.create_line(12, 10, 24, 10, fill=ink, width=1.8)
            icon_canvas.create_line(12, 16, 24, 16, fill=ink, width=1.8)
            icon_canvas.create_line(12, 22, 20, 22, fill=ink, width=1.8)
            icon_canvas.create_line(25, 29, 34, 20, fill=ink, width=2.5)

        elif title == "REPORT CARD":
            # Result sheet with performance chart
            icon_canvas.create_rectangle(5, 2, 33, 31, outline=ink, width=2)
            icon_canvas.create_line(10, 9, 27, 9, fill=ink, width=1.8)
            icon_canvas.create_rectangle(10, 19, 14, 26, outline=ink, width=1.5)
            icon_canvas.create_rectangle(18, 15, 22, 26, outline=ink, width=1.5)
            icon_canvas.create_rectangle(26, 11, 30, 26, outline=ink, width=1.5)

        elif title == "ANALYTICS & CHARTS":
            # Rising chart with trend line
            icon_canvas.create_line(4, 29, 34, 29, fill=ink, width=2)
            icon_canvas.create_rectangle(7, 19, 12, 28, outline=ink, width=1.5)
            icon_canvas.create_rectangle(17, 13, 22, 28, outline=ink, width=1.5)
            icon_canvas.create_rectangle(27, 6, 32, 28, outline=ink, width=1.5)
            icon_canvas.create_line(6, 16, 17, 10, 25, 12, 34, 3,
                                    fill=ink, width=2, smooth=True)

        title_label = tk.Label(
            content,
            text={"MARKS": "ASSESSMENTS"}.get(title, title),
            font=("Segoe UI Semibold", 10),
            bg="white",
            fg="#172554"
        )

        title_label.pack(
            anchor="w",
            padx=10,
            pady=(0, 1)
        )

        description_label = tk.Label(
            content,
            text=description,
            font=("Segoe UI", 7),
            bg="white",
            fg="#64748b",
            justify="left",
            wraplength=205
        )

        description_label.pack(
            anchor="w",
            padx=12
        )

        module_colors = {
            "STUDENTS": ("#2563eb", "#1d4ed8"),
            "ATTENDANCE": ("#059669", "#047857"),
            "MARKS": ("#7c3aed", "#6d28d9"),
            "REPORTS": ("#4f46e5", "#4338ca"),
            "STUDENT 360": ("#0891b2", "#0e7490"),
            "TEACHER MANAGEMENT": ("#B45309", "#92400E"),
            "FEE MANAGEMENT": ("#0F766E", "#115e59"),
            "EXAMINATION": ("#0f766e", "#115e59"),
            "REPORT CARD": ("#7c3aed", "#6d28d9"),
            "ANALYTICS & CHARTS": ("#0F766E", "#115e59")
        }

        button_color, button_active = module_colors.get(
            title,
            ("#2563eb", "#1d4ed8")
        )

        button = tk.Button(
            content,
            text="OPEN",
            command=command,
            font=("Segoe UI", 8, "bold"),
            bg=button_color,
            fg="white",
            activebackground=button_active,
            activeforeground="white",
            relief="flat",
            bd=0,
            cursor="hand2",
            width=14
        )

        button.pack(
            anchor="w",
            padx=12,
            pady=6
        )

    # =========================================================
    # MODULE ACTIONS

    def open_analytics_section(self):
        """Scroll the dashboard to the existing Analytics & Charts section."""
        section = getattr(self, "analytics_section", None)
        canvas = getattr(self, "dashboard_canvas", None)

        if section is None or canvas is None or not section.winfo_exists():
            return

        self.dashboard_frame.update_idletasks()
        canvas.update_idletasks()

        bounds = canvas.bbox("all")
        if not bounds:
            return

        content_height = max(1, bounds[3] - bounds[1])
        target_y = max(0, section.winfo_y() - 8)
        canvas.yview_moveto(min(1.0, target_y / content_height))

    def refresh_current_user(self):
        """Open-access desktop mode: no teacher login or session required."""
        return True

    def require_role_access(self, on_success, admin_only=False):
        """Allow dashboard modules to open without a teacher login."""
        on_success(self.current_user)

    def open_teacher_portal(self):
        """Open Teacher Management directly in local open-access mode."""
        try:
            open_teacher_management(self.root, self.current_user)
        except Exception as exc:
            messagebox.showerror(
                "Teacher Management Error",
                str(exc),
                parent=self.root
            )

    def open_fee_portal(self):
        if not self.current_user or not self.refresh_current_user():
            self.require_role_access(
                lambda user: self.open_fee_portal(),
                admin_only=True
            )
            return

        if self.current_user.get("role") != "admin":
            messagebox.showwarning(
                "Access Restricted",
                "Fee Management is available to Admin only.",
                parent=self.root
            )
            return

        try:
            open_fee_management(
                self.root,
                current_user=self.current_user
            )
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror(
                "Fee Management Error",
                str(exc),
                parent=self.root
            )

    def open_classiq_connect(self):
        if not self.current_user or not self.refresh_current_user():
            self.require_role_access(lambda user: self.open_classiq_connect())
            return

        try:
            window = launch_classiq_connect(
                self.root,
                current_user=self.current_user
            )
            if window is not None:
                window.deiconify()
                window.lift()
                window.focus_force()
        except Exception as exc:
            messagebox.showerror(
                "ClassIQ Connect Error",
                str(exc),
                parent=self.root
            )

    def open_students(self):
        if not self.current_user or not self.refresh_current_user():
            self.require_role_access(lambda user: self.open_students())
            return
        """Open Student Management and keep the Dashboard available if opening fails."""
        try:
            window = open_student_management(self.root, current_user=self.current_user)

            if window is None:
                messagebox.showerror(
                    "Student Management Error",
                    "Student Management window could not be created.",
                    parent=self.root
                )
                return

            def activate_window():
                try:
                    if not window.winfo_exists():
                        self.root.deiconify()
                        return

                    window.deiconify()
                    try:
                        window.state("zoomed")
                    except tk.TclError:
                        pass

                    window.lift()
                    window.focus_force()

                except Exception as exc:
                    self.root.deiconify()
                    messagebox.showerror(
                        "Student Management Error",
                        str(exc),
                        parent=self.root
                    )

            window.after_idle(activate_window)

        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror(
                "Student Management Error",
                str(exc),
                parent=self.root
            )

    def open_attendance(self):
        if not self.current_user or not self.refresh_current_user():
            self.require_role_access(lambda user: self.open_attendance())
            return
        try:
            window = open_ai_attendance_center(self.root, current_user=self.current_user)
            if window is not None:
                window.deiconify()
                window.lift()
                window.focus_force()
                window.after(
                    500,
                    lambda: window.state("zoomed")
                    if window.winfo_exists()
                    else None
                )
        except Exception as e:
            self.root.deiconify()
            self.root.after(250, lambda: self.root.state("zoomed"))
            messagebox.showerror("Attendance Management Error", str(e))

    def open_marks(self):
        if not self.current_user or not self.refresh_current_user():
            self.require_role_access(lambda user: self.open_marks())
            return
        try:
            (open_assessments_center or open_marks_management)(self.root, current_user=self.current_user)
        except Exception as e:
            self.root.deiconify()
            messagebox.showerror('Marks Management Error', str(e))

    def open_reports(self):
        if not self.current_user or not self.refresh_current_user():
            self.require_role_access(lambda user: self.open_reports(), admin_only=True)
            return
        if self.current_user.get("role") != "admin":
            messagebox.showwarning("Access Restricted", "Reports are available to Admin only.", parent=self.root)
            return
        try:
            open_reports(self.root)
        except Exception as e:
            self.root.deiconify()
            messagebox.showerror('Reports Error', str(e))

    def open_examination_center(self):
        try:
            window = open_exam_center(self.root)
            if window is None:
                raise RuntimeError("Examination Center window could not be created.")

            window.deiconify()
            window.after_idle(
                lambda: window.state("zoomed")
                if window.winfo_exists() else None
            )
            window.lift()
            window.focus_force()

        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror(
                "Examination Center Error",
                str(exc),
                parent=self.root
            )

    def open_report_card_center(self):
        try:
            window = open_report_card_center(self.root)
            if window is None:
                raise RuntimeError("Report Card Center window could not be created.")

            window.deiconify()
            window.after_idle(
                lambda: window.state("zoomed")
                if window.winfo_exists() else None
            )
            window.lift()
            window.focus_force()

        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror(
                "Report Card Center Error",
                str(exc),
                parent=self.root
            )

    def open_student_profile(self, student_id=None):
        if not self.current_user or not self.refresh_current_user():
            self.require_role_access(
                lambda user: self.open_student_profile(student_id),
                admin_only=True
            )
            return
        if self.current_user.get("role") != "admin":
            messagebox.showwarning(
                "Access Restricted",
                "Student 360 is available to Admin only.",
                parent=self.root
            )
            return
        try:
            window = open_student_profile(
                self.root,
                student_id=student_id
            )

            if window is None:
                self.root.deiconify()
                return

            window.deiconify()
            window.after_idle(
                lambda: window.state("zoomed")
                if window.winfo_exists() else None
            )
            window.lift()
            window.focus_force()

        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror(
                "Student 360 Error",
                str(exc),
                parent=self.root
            )
    # FOOTER
    # =========================================================

    def create_footer(self):

        footer = tk.Label(
            self.dashboard_frame,
            text="ClassIQ AI | Data-driven classroom intelligence",
            font=("Segoe UI", 8),
            bg="#f1f5f9",
            fg="#94a3b8"
        )

        footer.pack(
            side="bottom",
            pady=7
        )

def main():

    root = tk.Tk()
    root.withdraw()

    # PRO_SPLASH_V2_APPLIED
    import math
    import random
    import tkinter.font as tkfont

    BG = "#050B14"
    CYAN = "#22D3EE"

    splash = tk.Toplevel(root)
    splash.overrideredirect(True)
    splash.configure(bg=BG)

    screen_w = splash.winfo_screenwidth()
    screen_h = splash.winfo_screenheight()
    splash.geometry(f"{screen_w}x{screen_h}+0+0")
    cx, cy = screen_w // 2, screen_h // 2

    try:
        splash.attributes("-alpha", 0.0)
    except tk.TclError:
        pass

    assets_dir = Path(__file__).resolve().parents[2] / "assets" / "logo"
    icon_path = assets_dir / "ClassIQ_AI.ico"
    try:
        if icon_path.is_file():
            root.iconbitmap(str(icon_path))
            splash.iconbitmap(str(icon_path))
    except tk.TclError:
        pass

    art = tk.Canvas(splash, bg=BG, highlightthickness=0, bd=0)
    art.place(x=0, y=0, relwidth=1, relheight=1)

    def _mix(c1, c2, t):
        a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
        b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
        return "#%02X%02X%02X" % tuple(
            int(a[k] + (b[k] - a[k]) * t) for k in range(3)
        )

    # Soft blue glow behind the logo.
    glow_cy = cy - 120
    glow_max = 240
    glow_steps = 26
    for i in range(glow_steps):
        r = glow_max - i * (glow_max - 40) / glow_steps
        t = (i + 1) / glow_steps
        art.create_oval(
            cx - r, glow_cy - r, cx + r, glow_cy + r,
            fill=_mix(BG, "#0F4C75", t * 0.55), outline=""
        )

    # Fine dot grid outside the glow.
    dots = []
    for gx in range(40, screen_w, 44):
        for gy in range(40, screen_h, 44):
            if (gx - cx) ** 2 + (gy - glow_cy) ** 2 < (glow_max + 6) ** 2:
                continue
            dots.append(art.create_rectangle(
                gx, gy, gx + 2, gy + 2, fill="#0B1B2E", outline=""
            ))

    # Corner HUD brackets.
    m, bracket = 36, 70
    for sx, sy, dx, dy in (
        (m, m, 1, 1), (screen_w - m, m, -1, 1),
        (m, screen_h - m, 1, -1), (screen_w - m, screen_h - m, -1, -1),
    ):
        art.create_line(sx, sy, sx + dx * bracket, sy, fill="#1B6F94", width=2)
        art.create_line(sx, sy, sx, sy + dy * bracket, fill="#1B6F94", width=2)

    art.create_text(
        m + 18, m + 34, text="CLASSIQ AI", anchor="w",
        fill="#7893B2", font=("Segoe UI", 10, "bold")
    )
    art.create_text(
        screen_w - m - 18, m + 34,
        text=datetime.now().strftime("%A, %d %B %Y").upper(), anchor="e",
        fill="#7893B2", font=("Segoe UI", 10, "bold")
    )

    # Emblem with rotating arcs.
    ey = cy - 205
    art.create_oval(cx - 44, ey - 44, cx + 44, ey + 44, outline="#134E6F", width=2)
    art.create_oval(
        cx - 30, ey - 30, cx + 30, ey + 30, fill="#0A2238", outline="#1B6F94", width=2
    )
    art.create_text(cx, ey, text="IQ", fill="#F8FAFC", font=("Segoe UI", 20, "bold"))
    arc_one = art.create_arc(
        cx - 44, ey - 44, cx + 44, ey + 44,
        start=0, extent=70, style="arc", outline=CYAN, width=4
    )
    arc_two = art.create_arc(
        cx - 52, ey - 52, cx + 52, ey + 52,
        start=180, extent=50, style="arc", outline="#67E8F9", width=2
    )

    # Wordmark.
    wordmark_font = tkfont.Font(root=root, family="Segoe UI", size=52, weight="bold")
    part_one = wordmark_font.measure("CLASSIQ ")
    part_two = wordmark_font.measure("AI")
    wx = cx - (part_one + part_two) // 2
    wy = cy - 118
    art.create_text(
        wx, wy, text="CLASSIQ ", anchor="w", fill="#F8FAFC", font=wordmark_font
    )
    art.create_text(
        wx + part_one, wy, text="AI", anchor="w", fill=CYAN, font=wordmark_font
    )

    art.create_rectangle(cx - 160, cy - 70, cx + 160, cy - 68, fill="#153653", outline="")
    art.create_rectangle(cx - 60, cy - 70, cx + 60, cy - 68, fill=CYAN, outline="")

    art.create_text(
        cx, cy - 40, text="INTELLIGENCE THAT MOVES EDUCATION FORWARD",
        fill="#67E8F9", font=("Segoe UI", 12, "bold")
    )
    art.create_text(
        cx, cy - 8, text="Every Student. Every Milestone. One Complete Journey.",
        fill="#CBD5E1", font=("Segoe UI", 13)
    )
    art.create_text(
        cx, cy + 26,
        text="ATTENDANCE   \u2022   ASSESSMENTS   \u2022   STUDENT 360   \u2022   ANALYTICS   \u2022   REPORTS",
        fill="#607B9B", font=("Segoe UI", 9, "bold")
    )

    art.create_text(
        cx, screen_h - 52, text="DESIGNED FOR SCHOOLS, COLLEGES & UNIVERSITIES",
        fill="#45617F", font=("Segoe UI", 9, "bold")
    )
    art.create_text(
        cx, screen_h - 30,
        text="ClassIQ AI  \u2022  Data-driven classroom intelligence",
        fill="#34506E", font=("Segoe UI", 8)
    )

    progress_width = 560
    progress_height = 18
    progress_inset = 2

    startup_status = tk.Label(
        splash, text="Preparing your academic workspace...",
        font=("Segoe UI", 10), bg=BG, fg="#E2E8F0"
    )
    startup_status.place(x=cx, y=cy + 112, anchor="center")

    progress = tk.Canvas(
        splash, width=progress_width, height=progress_height,
        bg=BG, highlightthickness=0, bd=0
    )
    progress.place(x=cx, y=cy + 148, anchor="center")

    progress_percent = tk.Label(
        splash, text="0%", font=("Segoe UI", 11, "bold"), bg=BG, fg="#67E8F9"
    )
    progress_percent.place(x=cx, y=cy + 184, anchor="center")

    def _draw_pill(canvas, x1, y1, x2, y2, color, tags):
        radius = max(1, (y2 - y1) / 2)
        canvas.create_oval(
            x1, y1, x1 + 2 * radius, y2, fill=color, outline="", tags=tags
        )
        canvas.create_oval(
            x2 - 2 * radius, y1, x2, y2, fill=color, outline="", tags=tags
        )
        canvas.create_rectangle(
            x1 + radius, y1, x2 - radius, y2, fill=color, outline="", tags=tags
        )

    _draw_pill(progress, 0, 0, progress_width, progress_height, "#10243A", "track")
    _draw_pill(
        progress, 0, progress_inset, 4, progress_height - progress_inset,
        CYAN, "fill"
    )
    progress_fill = "fill"

    twinkle = random.sample(dots, min(45, len(dots))) if dots else []
    art_state = {"tick": 0}

    def _animate_splash_art():
        try:
            tick = art_state["tick"]
            art_state["tick"] = tick + 1
            art.itemconfigure(arc_one, start=(tick * 7) % 360)
            art.itemconfigure(arc_two, start=(180 - tick * 5) % 360)
            for index, dot in enumerate(twinkle):
                level = (math.sin((tick + index * 3) / 7.0) + 1) / 2
                art.itemconfigure(dot, fill=_mix("#0B1B2E", "#2D8FB8", level))
            splash.after(60, _animate_splash_art)
        except tk.TclError:
            return

    def _fade_splash_in(alpha=0.0):
        try:
            alpha = min(1.0, alpha + 0.08)
            splash.attributes("-alpha", alpha)
        except tk.TclError:
            return

        if alpha < 0.999:
            splash.after(20, lambda: _fade_splash_in(alpha))

    splash.update_idletasks()
    splash.update()
    splash.after(20, _fade_splash_in)
    splash.after(100, _animate_splash_art)

    dashboard_initialized = False

    def _show_dashboard():
        """Show the dashboard with native Windows window controls."""

        try:
            splash.destroy()
        except Exception:
            pass

        try:
            root.attributes("-alpha", 1.0)
        except tk.TclError:
            pass

        try:
            root.deiconify()
            root.update_idletasks()

            # Explicitly restore native Windows title-bar and resize styles.
            try:
                import ctypes

                user32 = ctypes.windll.user32

                # Declare pointer-sized HWND types correctly on 64-bit Windows.
                get_ancestor = user32.GetAncestor
                get_ancestor.argtypes = [ctypes.c_void_p, ctypes.c_uint]
                get_ancestor.restype = ctypes.c_void_p

                tk_hwnd = ctypes.c_void_p(root.winfo_id())
                hwnd = get_ancestor(tk_hwnd, 2)  # GA_ROOT
                if not hwnd:
                    hwnd = root.winfo_id()

                hwnd_arg = ctypes.c_void_p(hwnd)
                GWL_STYLE = -16
                WS_CAPTION = 0x00C00000
                WS_SYSMENU = 0x00080000
                WS_MINIMIZEBOX = 0x00020000
                WS_MAXIMIZEBOX = 0x00010000
                WS_THICKFRAME = 0x00040000

                get_style = user32.GetWindowLongW
                get_style.argtypes = [ctypes.c_void_p, ctypes.c_int]
                get_style.restype = ctypes.c_long

                set_style = user32.SetWindowLongW
                set_style.argtypes = [
                    ctypes.c_void_p, ctypes.c_int, ctypes.c_long
                ]
                set_style.restype = ctypes.c_long

                style = get_style(hwnd_arg, GWL_STYLE)
                style |= (
                    WS_CAPTION
                    | WS_SYSMENU
                    | WS_MINIMIZEBOX
                    | WS_MAXIMIZEBOX
                    | WS_THICKFRAME
                )
                set_style(hwnd_arg, GWL_STYLE, style)

                set_window_pos = user32.SetWindowPos
                set_window_pos.argtypes = [
                    ctypes.c_void_p, ctypes.c_void_p,
                    ctypes.c_int, ctypes.c_int,
                    ctypes.c_int, ctypes.c_int, ctypes.c_uint
                ]
                set_window_pos.restype = ctypes.c_int
                set_window_pos(hwnd_arg, None, 0, 0, 0, 0, 0x0027)
            except Exception as window_style_error:
                print(
                    "Native title-bar restoration warning:",
                    window_style_error
                )

            root.state("zoomed")
            root.update_idletasks()
            root.lift()
            root.focus_force()
        except tk.TclError:
            try:
                root.deiconify()
                root.state("zoomed")
            except tk.TclError:
                pass

        def _ensure_initial_maximize():
            try:
                if root.winfo_exists() and root.state() != "zoomed":
                    root.state("zoomed")
                    root.lift()
            except tk.TclError:
                pass

        root.after(500, _ensure_initial_maximize)

    def _animate_startup(value=0):
        nonlocal dashboard_initialized
        value = min(100, value + 4)

        if value < 20:
            message = "Starting your ClassIQ AI workspace..."
        elif value < 45:
            message = "Preparing the desktop experience..."
        elif value < 60:
            message = "Preparing dashboard components..."
        elif not dashboard_initialized:
            message = "Opening the analytics dashboard..."
        elif value < 92:
            message = "Finalizing your workspace..."
        else:
            message = "Almost ready..."

        startup_status.config(text=message)
        # Redraw the fill as a rounded pill at the current percentage.
        progress.delete("fill")
        fill_right = max(10, progress_width * value / 100)
        _draw_pill(
            progress, 0, progress_inset,
            min(progress_width, fill_right), progress_height - progress_inset,
            "#22D3EE", "fill"
        )
        progress_percent.config(text=f"{value}%")

        # Initialize the dashboard only after progress reaches 100%.
        if value >= 100 and not dashboard_initialized:
            try:
                # Paint the completed progress before initialization.
                splash.update_idletasks()
                splash.update()
                Dashboard(root)
                dashboard_initialized = True
            except Exception as error:
                startup_status.config(
                    text="ClassIQ AI could not finish starting."
                )
                try:
                    messagebox.showerror(
                        "ClassIQ AI Startup Error",
                        "The dashboard could not be initialized.\n\n"
                        f"Details: {error}",
                        parent=splash
                    )
                except Exception:
                    pass
                try:
                    splash.destroy()
                except Exception:
                    pass
                try:
                    root.destroy()
                except Exception:
                    pass
                return
        if value < 100:
            splash.after(120, lambda: _animate_startup(value))
        else:
            startup_status.config(text="Ready - opening ClassIQ AI...")
            splash.after(180, _show_dashboard)

    splash.after(80, _animate_startup)

    def _finish_dashboard_close():
        try:
            root.quit()
        except Exception:
            pass

        try:
            root.destroy()
        except Exception:
            pass

    def _close_dashboard_confirmed():
        # Module workflows persist changes when their actions are completed.
        try:
            dashboard = getattr(root, 'dashboard_instance', None)
            if dashboard is not None:
                dashboard._auto_backup_workbook(refresh=True)
        except Exception:
            pass

        _finish_dashboard_close()

    def close_dashboard():
        dashboard = getattr(root, "dashboard_instance", None)
        dark = dashboard is not None and dashboard.current_theme == "dark"
        panel_bg = "#111c2e" if dark else "white"
        text_fg = "#e2e8f0" if dark else "#172554"
        muted_fg = "#a7b4c8" if dark else "#667085"
        dialog = tk.Toplevel(root)
        dialog.title("Close ClassIQ AI")
        dialog.geometry("430x210")
        dialog.resizable(False, False)
        dialog.transient(root)
        dialog.grab_set()

        tk.Label(
            dialog,
            text="Close ClassIQ AI?",
            bg=panel_bg,
            fg=text_fg,
            font=("Segoe UI", 14, "bold")
        ).pack(pady=(25, 8))

        tk.Label(
            dialog,
            text="Choose how you want to close the Dashboard.",
            bg=panel_bg,
            fg=muted_fg,
            font=("Segoe UI", 9)
        ).pack(pady=(0, 22))

        button_frame = tk.Frame(dialog, bg=panel_bg)
        button_frame.pack()

        tk.Button(
            button_frame,
            text="Close ClassIQ AI",
            command=lambda: (
                dialog.destroy(),
                _close_dashboard_confirmed()
            ),
            bg="#DC2626",
            fg="white",
            activebackground="#B91C1C",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=9,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(side="right", padx=5)

        tk.Button(
            button_frame,
            text="Continue Working",
            command=dialog.destroy,
            bg="#334155" if dark else "#E2E8F0",
            fg="#e2e8f0" if dark else "#334155",
            activebackground="#475569" if dark else "#CBD5E1",
            activeforeground="#e2e8f0" if dark else "#172554",
            relief="flat",
            bd=0,
            padx=18,
            pady=9,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(side="left", padx=5)

        dialog.protocol(
            "WM_DELETE_WINDOW",
            dialog.destroy
        )

    root.protocol(
        "WM_DELETE_WINDOW",
        close_dashboard
    )

    root.mainloop()


if __name__ == "__main__":
    main()

































