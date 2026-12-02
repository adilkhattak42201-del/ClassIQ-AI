import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import date, datetime, timedelta
from pathlib import Path
from collections import Counter

from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from xml.sax.saxutils import escape

from app.security.teacher_records import (
    list_teacher_attendance, add_teacher_attendance,
    update_teacher_attendance, delete_teacher_attendance,
    list_teaching_records, add_teaching_record,
    update_teaching_record, delete_teaching_record,
)


class TeacherProfile360:
    BG = "#0B1220"
    PANEL = "#142238"
    TEXT = "#F8FAFC"
    MUTED = "#A8B7CC"
    CYAN = "#38BDF8"
    BLUE = "#2563EB"

    def __init__(self, parent, teacher):
        self.teacher = teacher
        self.teacher_id = teacher["teacher_id"]
        self.attendance_records = []
        self.teaching_records = []

        self.window = tk.Toplevel(parent)
        self.window.title(
            f"ClassIQ AI - Teacher 360 - {teacher['full_name']}"
        )
        self.window.geometry("1150x780")
        self.window.minsize(900, 620)
        self.window.configure(bg=self.BG)

        self._build_ui()
        self.refresh_all()
        self.window.after_idle(
            lambda: self.window.state("zoomed")
            if self.window.winfo_exists() else None
        )

    def _build_ui(self):
        header = tk.Frame(self.window, bg=self.BG)
        header.pack(fill="x", padx=20, pady=(15, 10))

        tk.Label(
            header, text="TEACHER 360",
            bg=self.BG, fg=self.CYAN,
            font=("Segoe UI", 20, "bold")
        ).pack(anchor="w")

        profile_text = (
            f"{self.teacher.get('full_name', '')}  |  "
            f"ID: {self.teacher_id}  |  "
            f"Designation: {self.teacher.get('designation') or 'N/A'}  |  "
            f"Phone: {self.teacher.get('phone') or 'N/A'}"
        )
        tk.Label(
            header, text=profile_text,
            bg=self.BG, fg=self.TEXT,
            font=("Segoe UI", 10)
        ).pack(anchor="w", pady=(5, 2))

        tk.Label(
            header,
            text=(
                "Subjects: " + ", ".join(self.teacher.get("subjects", []))
                + "    |    Joining Date: "
                + (self.teacher.get("joining_date") or "N/A")
            ),
            bg=self.BG, fg=self.MUTED,
            font=("Segoe UI", 9)
        ).pack(anchor="w")

        # Professional Navy Blue + Teal tab styling
        style = ttk.Style(self.window)
        style.theme_use("clam")

        style.configure(
            "Teacher360.TNotebook",
            background=self.BG,
            borderwidth=0,
            tabmargins=(3, 5, 3, 0)
        )
        style.configure(
            "Teacher360.TNotebook.Tab",
            background="#1E3A5F",
            foreground="#DCEBFA",
            font=("Segoe UI", 10, "bold"),
            padding=(22, 12),
            borderwidth=0
        )
        style.map(
            "Teacher360.TNotebook.Tab",
            background=[
                ("selected", "#0F766E"),
                ("active", "#2563EB")
            ],
            foreground=[
                ("selected", "#FFFFFF"),
                ("active", "#FFFFFF")
            ]
        )

        self.notebook = ttk.Notebook(
            self.window,
            style="Teacher360.TNotebook"
        )
        self.notebook.pack(
            fill="both", expand=True, padx=20, pady=(5, 12)
        )

        self.attendance_tab = tk.Frame(
            self.notebook, bg=self.BG
        )
        self.teaching_tab = tk.Frame(
            self.notebook, bg=self.BG
        )
        self.overview_tab = tk.Frame(
            self.notebook, bg=self.BG
        )
        self.charts_tab = tk.Frame(
            self.notebook, bg=self.BG
        )
        self.notebook.add(
            self.overview_tab, text="  OVERVIEW DASHBOARD  "
        )
        self.notebook.add(
            self.attendance_tab, text="  TEACHER ATTENDANCE  "
        )
        self.notebook.add(
            self.teaching_tab, text="  TEACHING ROADMAP & SYLLABUS  "
        )
        self.notebook.add(
            self.charts_tab, text="  PERFORMANCE CHARTS  "
        )

        self._build_overview_tab()
        self._build_attendance_tab()
        self._build_teaching_tab()
        self._build_performance_tab()

        footer = tk.Frame(self.window, bg=self.BG)
        footer.pack(fill="x", padx=20, pady=(0, 12))

        tk.Button(
            footer, text="EXPORT TEACHER 360 PDF",
            command=self.export_pdf,
            bg=self.BLUE, fg="white", relief="flat",
            cursor="hand2", font=("Segoe UI", 9, "bold"),
            padx=14, pady=9
        ).pack(side="left")

        tk.Button(
            footer, text="REFRESH ALL",
            command=self.refresh_all,
            bg="#0E7490", fg="white", relief="flat",
            cursor="hand2", font=("Segoe UI", 9, "bold"),
            padx=14, pady=9
        ).pack(side="left", padx=8)

    def _build_table(self, parent, columns, headings, widths):
        frame = tk.Frame(parent, bg=self.PANEL)
        frame.pack(fill="both", expand=True, padx=10, pady=8)

        style = ttk.Style(self.window)
        style.configure(
            "Teacher360.Treeview",
            background="#111F33",
            foreground="#E5EDF7",
            fieldbackground="#111F33",
            rowheight=30,
            font=("Segoe UI", 9)
        )
        style.configure(
            "Teacher360.Treeview.Heading",
            background="#1E3A5F",
            foreground="white",
            font=("Segoe UI", 9, "bold"),
            padding=8
        )
        style.map(
            "Teacher360.Treeview",
            background=[("selected", "#2563EB")],
            foreground=[("selected", "white")]
        )

        tree = ttk.Treeview(
            frame, columns=columns, show="headings",
            selectmode="browse", style="Teacher360.Treeview"
        )
        for column in columns:
            tree.heading(column, text=headings[column])
            tree.column(
                column, width=widths.get(column, 130),
                minwidth=80, anchor="w"
            )

        vertical = ttk.Scrollbar(
            frame, orient="vertical", command=tree.yview
        )
        horizontal = ttk.Scrollbar(
            frame, orient="horizontal", command=tree.xview
        )
        tree.configure(
            yscrollcommand=vertical.set,
            xscrollcommand=horizontal.set
        )
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        return tree

    def _build_overview_tab(self):
        # Scrollable dashboard container
        container = tk.Frame(self.overview_tab, bg=self.BG)
        container.pack(fill="both", expand=True, padx=10, pady=8)

        canvas = tk.Canvas(
            container, bg=self.BG,
            highlightthickness=0, borderwidth=0
        )
        scrollbar = ttk.Scrollbar(
            container, orient="vertical",
            command=canvas.yview
        )
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        content = tk.Frame(canvas, bg=self.BG)
        window_id = canvas.create_window(
            (0, 0), window=content, anchor="nw"
        )

        def update_scroll_region(event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def fit_content_width(event):
            canvas.itemconfigure(window_id, width=event.width)

        content.bind("<Configure>", update_scroll_region)
        canvas.bind("<Configure>", fit_content_width)

        # Mouse-wheel scrolling
        def scroll_dashboard(event):
            if event.delta:
                canvas.yview_scroll(
                    int(-1 * (event.delta / 120)), "units"
                )

        canvas.bind("<MouseWheel>", scroll_dashboard)
        content.bind("<MouseWheel>", scroll_dashboard)

        heading = tk.Label(
            content,
            text="TEACHER PERFORMANCE OVERVIEW",
            bg=self.BG, fg="#67E8F9",
            font=("Segoe UI", 17, "bold")
        )
        heading.pack(anchor="w", padx=18, pady=(18, 5))

        subtitle = tk.Label(
            content,
            text="Attendance and teaching performance summary",
            bg=self.BG, fg="#CBD5E1",
            font=("Segoe UI", 10)
        )
        subtitle.pack(anchor="w", padx=18, pady=(0, 14))

        self.overview_cards = {}
        cards = [
            ("total_attendance", "TOTAL ATTENDANCE", "#60A5FA"),
            ("present", "PRESENT", "#34D399"),
            ("absent", "ABSENT", "#F87171"),
            ("late", "LATE", "#FBBF24"),
            ("leave", "LEAVE", "#C4B5FD"),
            ("attendance_rate", "ATTENDANCE RATE", "#67E8F9"),
            ("teaching_records", "TEACHING RECORDS", "#60A5FA"),
            ("completed_topics", "COMPLETED TOPICS", "#34D399"),
            ("remaining_topics", "REMAINING TOPICS", "#FBBF24"),
            ("teaching_progress", "TEACHING PROGRESS", "#67E8F9"),
        ]

        grid = tk.Frame(content, bg=self.BG)
        grid.pack(fill="x", padx=10, pady=4)

        for index, (key, title, color) in enumerate(cards):
            row, column = divmod(index, 2)

            card = tk.Frame(
                grid,
                bg="#172B45",
                highlightbackground="#34516F",
                highlightthickness=1,
                height=118
            )
            card.grid(
                row=row, column=column,
                sticky="nsew", padx=8, pady=8
            )
            card.grid_propagate(False)

            label = tk.Label(
                card, text=title,
                bg="#172B45", fg="#E2E8F0",
                font=("Segoe UI", 10, "bold"),
                anchor="center", justify="center",
                wraplength=340
            )
            label.pack(
                fill="x", padx=8, pady=(17, 5)
            )

            value = tk.Label(
                card, text="0",
                bg="#172B45", fg=color,
                font=("Segoe UI", 25, "bold"),
                anchor="center"
            )
            value.pack(
                fill="both", expand=True, padx=8, pady=(0, 12)
            )
            self.overview_cards[key] = value

        for row in range(5):
            grid.grid_rowconfigure(row, weight=1, minsize=118)
        for column in range(2):
            grid.grid_columnconfigure(column, weight=1, uniform="overview")

        self.overview_updated = tk.Label(
            content,
            text="Summary updates automatically when records refresh.",
            bg=self.BG, fg="#CBD5E1",
            font=("Segoe UI", 9)
        )
        self.overview_updated.pack(
            anchor="e", padx=20, pady=(12, 18)
        )

        def _bind_wheel_recursive(widget):
            widget.bind("<MouseWheel>", scroll_dashboard)
            for child in widget.winfo_children():
                _bind_wheel_recursive(child)

        _bind_wheel_recursive(content)

    def refresh_overview(self):
        attendance = self.attendance_records
        counts = Counter(
            str(record.get("status", "") or "").strip().lower()
            for record in attendance
        )

        present = counts["present"]
        absent = counts["absent"]
        late = counts["late"]
        leave = counts["leave"]

        attendance_days = present + absent + late
        attendance_rate = (
            (present + late) / attendance_days * 100
            if attendance_days else 0
        )

        completed = 0
        remaining = 0
        for record in self.teaching_records:
            for field in ("completed_topics", "remaining_topics"):
                value = str(record.get(field, "") or "")
                items = [
                    item.strip(" -\t")
                    for item in value.replace(";", "\n").splitlines()
                    if item.strip(" -\t")
                ]
                if field == "completed_topics":
                    completed += len(items)
                else:
                    remaining += len(items)

        total_topics = completed + remaining
        teaching_progress = (
            completed / total_topics * 100 if total_topics else 0
        )

        values = {
            "total_attendance": len(attendance),
            "present": present,
            "absent": absent,
            "late": late,
            "leave": leave,
            "attendance_rate": f"{attendance_rate:.1f}%",
            "teaching_records": len(self.teaching_records),
            "completed_topics": completed,
            "remaining_topics": remaining,
            "teaching_progress": f"{teaching_progress:.1f}%",
        }

        for key, value in values.items():
            self.overview_cards[key].configure(text=str(value))

        self.overview_updated.configure(
            text="Updated: " + datetime.now().strftime("%d %b %Y, %I:%M %p")
        )

    def _build_attendance_tab(self):
        controls = tk.Frame(self.attendance_tab, bg=self.BG)
        controls.pack(fill="x", padx=10, pady=(12, 0))

        tk.Label(
            controls, text="Period:",
            bg=self.BG, fg=self.MUTED,
            font=("Segoe UI", 9, "bold")
        ).pack(side="left")

        self.attendance_period = tk.StringVar(value="All Records")
        period = ttk.Combobox(
            controls, textvariable=self.attendance_period,
            values=[
                "All Records", "Today", "This Week",
                "This Month", "This Year"
            ],
            state="readonly", width=15
        )
        period.pack(side="left", padx=8)
        period.bind(
            "<<ComboboxSelected>>",
            lambda event: self.refresh_attendance()
        )

        buttons = (
            ("ADD ATTENDANCE", self.add_attendance, "#2563EB"),
            ("EDIT SELECTED", self.edit_attendance, "#15803D"),
            ("DELETE SELECTED", self.remove_attendance, "#B91C1C"),
            ("REFRESH", self.refresh_attendance, "#0E7490"),
        )
        for label, command, color in buttons:
            tk.Button(
                controls, text=label, command=command,
                bg=color, fg="white", relief="flat",
                cursor="hand2", font=("Segoe UI", 8, "bold"),
                padx=9, pady=7
            ).pack(side="left", padx=4)

        columns = (
            "date", "status", "time", "verification",
            "late_hours", "late_minutes", "remarks"
        )
        self.attendance_tree = self._build_table(
            self.attendance_tab, columns,
            {
                "date": "Date",
                "status": "Status",
                "time": "Time",
                "verification": "Verification",
                "late_hours": "Late Hours",
                "late_minutes": "Late Minutes",
                "remarks": "Remarks",
            },
            {
                "date": 110, "status": 100, "time": 100,
                "verification": 120, "late_hours": 90,
                "late_minutes": 100, "remarks": 280
            }
        )

    def _build_teaching_tab(self):
        controls = tk.Frame(self.teaching_tab, bg=self.BG)
        controls.pack(fill="x", padx=10, pady=(12, 0))

        tk.Label(
            controls, text="Period:",
            bg=self.BG, fg=self.MUTED,
            font=("Segoe UI", 9, "bold")
        ).pack(side="left")

        self.teaching_period = tk.StringVar(value="All Records")
        period = ttk.Combobox(
            controls, textvariable=self.teaching_period,
            values=[
                "All Records", "Today", "This Week",
                "This Month", "This Year"
            ],
            state="readonly", width=15
        )
        period.pack(side="left", padx=8)
        period.bind(
            "<<ComboboxSelected>>",
            lambda event: self.refresh_teaching()
        )

        buttons = (
            ("ADD TEACHING RECORD", self.add_teaching, "#2563EB"),
            ("EDIT SELECTED", self.edit_teaching, "#15803D"),
            ("DELETE SELECTED", self.remove_teaching, "#B91C1C"),
            ("REFRESH", self.refresh_teaching, "#0E7490"),
        )
        for label, command, color in buttons:
            tk.Button(
                controls, text=label, command=command,
                bg=color, fg="white", relief="flat",
                cursor="hand2", font=("Segoe UI", 8, "bold"),
                padx=9, pady=7
            ).pack(side="left", padx=4)

        columns = (
            "date", "subject", "classes", "taught_today",
            "previous_topics", "planned_tomorrow", "future_syllabus",
            "completed_topics", "remaining_topics", "progress", "feedback"
        )
        self.teaching_tree = self._build_table(
            self.teaching_tab, columns,
            {
                "date": "Date",
                "subject": "Subject",
                "classes": "Classes / Batch",
                "taught_today": "Taught Today",
                "previous_topics": "Previously Taught",
                "planned_tomorrow": "Tomorrow's Plan",
                "future_syllabus": "Future Syllabus",
                "completed_topics": "Completed Topics",
                "remaining_topics": "Remaining Topics",
                "progress": "Progress",
                "feedback": "Feedback / Notes",
            },
            {
                "date": 110, "subject": 160, "classes": 190,
                "taught_today": 260, "previous_topics": 240,
                "planned_tomorrow": 260, "future_syllabus": 260,
                "completed_topics": 230, "remaining_topics": 230,
                "progress": 180, "feedback": 240
            }
        )
        self.teaching_tree.bind(
            "<<TreeviewSelect>>", self.show_teaching_details
        )

        details_frame = tk.LabelFrame(
            self.teaching_tab,
            text=" Selected Teaching Record Details ",
            bg=self.PANEL, fg=self.CYAN,
            font=("Segoe UI", 9, "bold"),
            padx=8, pady=6
        )
        details_frame.pack(
            fill="x", padx=10, pady=(0, 8)
        )

        self.teaching_details = tk.Text(
            details_frame, height=9, wrap="word",
            bg="#111F33", fg=self.TEXT,
            insertbackground="white",
            font=("Segoe UI", 9), relief="flat"
        )
        detail_scroll = ttk.Scrollbar(
            details_frame, orient="vertical",
            command=self.teaching_details.yview
        )
        self.teaching_details.configure(
            yscrollcommand=detail_scroll.set
        )
        self.teaching_details.pack(
            side="left", fill="both", expand=True
        )
        detail_scroll.pack(side="right", fill="y")
        self.teaching_details.configure(state="disabled")

    def _build_performance_tab(self):
        heading = tk.Label(
            self.charts_tab,
            text="TEACHING PERFORMANCE OVERVIEW",
            bg=self.BG, fg=self.CYAN,
            font=("Segoe UI", 15, "bold")
        )
        heading.pack(anchor="w", padx=16, pady=(14, 4))

        self.chart_summary = tk.Label(
            self.charts_tab,
            text="No teaching records yet.",
            bg=self.BG, fg=self.TEXT,
            font=("Segoe UI", 10)
        )
        self.chart_summary.pack(anchor="w", padx=16, pady=(0, 8))

        self.chart_figure = Figure(
            figsize=(12, 7), dpi=100,
            facecolor=self.BG
        )
        self.chart_canvas = FigureCanvasTkAgg(
            self.chart_figure, master=self.charts_tab
        )
        self.chart_canvas.get_tk_widget().pack(
            fill="both", expand=True, padx=10, pady=8
        )
        self.refresh_performance_charts()

    def refresh_performance_charts(self):
        records = self.teaching_records
        self.chart_figure.clear()
        axes = self.chart_figure.subplots(2, 2)

        for ax in axes.flat:
            ax.set_facecolor(self.PANEL)
            ax.tick_params(colors=self.TEXT, labelsize=8)
            for spine in ax.spines.values():
                spine.set_color("#334155")
            ax.title.set_color(self.CYAN)

        def empty(ax, message):
            ax.text(
                0.5, 0.5, message,
                ha="center", va="center",
                color=self.MUTED, fontsize=10,
                transform=ax.transAxes
            )
            ax.set_xticks([])
            ax.set_yticks([])

        if not records:
            for ax, title in zip(
                axes.flat,
                [
                    "Monthly Teaching Activity",
                    "Completed vs Remaining Topics",
                    "Progress Status",
                    "Subject-wise Teaching Activity"
                ]
            ):
                ax.set_title(title, fontweight="bold")
                empty(ax, "No Teaching Records Yet")

            self.chart_summary.configure(
                text="No teaching records yet. Add a teaching record to generate charts."
            )
            self.chart_figure.tight_layout(pad=3)
            self.chart_canvas.draw_idle()
            return

        subjects = [
            str(r.get("subject", "")).strip()
            for r in records if str(r.get("subject", "")).strip()
        ]
        dates = [
            str(r.get("record_date", "")).strip()
            for r in records if str(r.get("record_date", "")).strip()
        ]
        self.chart_summary.configure(
            text=(
                f"Total Teaching Records: {len(records)}"
                f"     |     Subjects: {len(set(subjects))}"
                f"     |     Teaching Dates: {len(set(dates))}"
            )
        )

        monthly = Counter()
        for record in records:
            try:
                dt = datetime.strptime(
                    str(record.get("record_date", "")), "%Y-%m-%d"
                )
                monthly[dt.strftime("%Y-%m")] += 1
            except (ValueError, TypeError):
                continue

        ax = axes[0, 0]
        ax.set_title("Monthly Teaching Activity", fontweight="bold")
        if monthly:
            keys = sorted(monthly)
            labels = [
                datetime.strptime(k, "%Y-%m").strftime("%b %Y")
                for k in keys
            ]
            ax.bar(labels, [monthly[k] for k in keys], color="#38BDF8")
            ax.set_ylabel("Teaching Records", color=self.TEXT)
            ax.tick_params(axis="x", rotation=30)
        else:
            empty(ax, "No valid teaching dates")

        completed = 0
        remaining = 0
        for record in records:
            for field, target in (
                ("completed_topics", "completed"),
                ("remaining_topics", "remaining")
            ):
                value = str(record.get(field, "") or "")
                items = [
                    item.strip(" -\t")
                    for item in value.replace(";", "\n").splitlines()
                    if item.strip(" -\t")
                ]
                if target == "completed":
                    completed += len(items)
                else:
                    remaining += len(items)

        ax = axes[0, 1]
        ax.set_title("Completed vs Remaining Topics", fontweight="bold")
        if completed or remaining:
            ax.bar(
                ["Completed", "Remaining"],
                [completed, remaining],
                color=["#14B8A6", "#F59E0B"]
            )
            ax.set_ylabel("Recorded Topic Entries", color=self.TEXT)
        else:
            empty(ax, "No topic details recorded")

        statuses = Counter()
        for record in records:
            value = str(record.get("progress", "") or "").strip().lower()
            if not value:
                continue
            if "complete" in value or "done" in value:
                statuses["Completed"] += 1
            elif "progress" in value or "ongoing" in value:
                statuses["In Progress"] += 1
            elif "planned" in value:
                statuses["Planned"] += 1
            else:
                statuses["Other"] += 1

        ax = axes[1, 0]
        ax.set_title("Recorded Progress Status", fontweight="bold")
        if statuses:
            ax.bar(
                list(statuses),
                list(statuses.values()),
                color="#0F766E"
            )
            ax.set_ylabel("Teaching Records", color=self.TEXT)
            ax.tick_params(axis="x", rotation=15)
        else:
            empty(ax, "No progress status recorded")

        subject_counts = Counter(subjects)
        ax = axes[1, 1]
        ax.set_title("Subject-wise Teaching Activity", fontweight="bold")
        if subject_counts:
            labels, counts = zip(*subject_counts.most_common())
            ax.barh(list(labels), list(counts), color="#2563EB")
            ax.set_xlabel("Teaching Records", color=self.TEXT)
            ax.invert_yaxis()
        else:
            empty(ax, "No subjects recorded")

        self.chart_figure.tight_layout(pad=3)
        self.chart_canvas.draw_idle()

    def _date_range(self, period):
        today = date.today()
        if period == "Today":
            start = end = today
        elif period == "This Week":
            start = today - timedelta(days=today.weekday())
            end = today
        elif period == "This Month":
            start = today.replace(day=1)
            end = today
        elif period == "This Year":
            start = today.replace(month=1, day=1)
            end = today
        else:
            return None, None
        return start.isoformat(), end.isoformat()

    def refresh_all(self):
        self.refresh_attendance()
        self.refresh_teaching()

    def refresh_attendance(self):
        try:
            start, end = self._date_range(
                self.attendance_period.get()
            )
            self.attendance_records = list_teacher_attendance(
                self.teacher_id, start, end
            )
            for item in self.attendance_tree.get_children():
                self.attendance_tree.delete(item)

            for record in self.attendance_records:
                self.attendance_tree.insert(
                    "", "end", iid=str(record["id"]),
                    values=(
                        record["attendance_date"],
                        record["status"],
                        record["attendance_time"],
                        record["verification"],
                        record["late_hours"],
                        record["late_minutes"],
                        record["remarks"]
                    )
                )
            self.refresh_overview()
        except Exception as error:
            messagebox.showerror(
                "Attendance", str(error), parent=self.window
            )

    def refresh_teaching(self):
        try:
            start, end = self._date_range(
                self.teaching_period.get()
            )
            self.teaching_records = list_teaching_records(
                self.teacher_id, start, end
            )
            for item in self.teaching_tree.get_children():
                self.teaching_tree.delete(item)

            self.teaching_details.configure(state="normal")
            self.teaching_details.delete("1.0", "end")
            self.teaching_details.configure(state="disabled")

            for record in self.teaching_records:
                self.teaching_tree.insert(
                    "", "end", iid=str(record["id"]),
                    values=tuple(
                        record.get(key, "") or ""
                        for key in (
                            "record_date", "subject", "classes",
                            "taught_today", "previous_topics",
                            "planned_tomorrow", "future_syllabus",
                            "completed_topics", "remaining_topics",
                            "progress", "feedback"
                        )
                    )
                )
            self.refresh_performance_charts()
            self.refresh_overview()
        except Exception as error:
            messagebox.showerror(
                "Teaching Records", str(error), parent=self.window
            )

    def _selected_record(self, tree, records):
        selected = tree.selection()
        if not selected:
            messagebox.showwarning(
                "Select Record",
                "Please select a record first.",
                parent=self.window
            )
            return None
        record_id = int(selected[0])
        return next(
            (r for r in records if r["id"] == record_id), None
        )

    def _entry_dialog(self, title, fields, record=None, multiline=None):
        multiline = multiline or []
        record = record or {}

        dialog = tk.Toplevel(self.window)
        dialog.title(title)
        dialog.geometry("1200x850")
        dialog.minsize(950, 650)
        dialog.configure(bg=self.BG)
        dialog.after_idle(
            lambda: dialog.state("zoomed") if dialog.winfo_exists() else None
        )
        dialog.transient(self.window)
        dialog.grab_set()

        canvas = tk.Canvas(
            dialog, bg=self.BG, highlightthickness=0
        )
        scrollbar = ttk.Scrollbar(
            dialog, orient="vertical", command=canvas.yview
        )
        form = tk.Frame(canvas, bg=self.BG)
        form.bind(
            "<Configure>",
            lambda event: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )
        canvas.create_window((0, 0), window=form, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        widgets = {}
        for key, label in fields:
            tk.Label(
                form, text=label, bg=self.BG, fg=self.CYAN,
                font=("Segoe UI", 9, "bold")
            ).pack(anchor="w", padx=18, pady=(10, 3))

            if key in multiline:
                widget = tk.Text(
                    form, height=4, wrap="word",
                    bg="#172D49", fg=self.TEXT,
                    insertbackground="white",
                    font=("Segoe UI", 9), relief="flat"
                )
                widget.pack(
                    fill="x", padx=18, pady=(0, 5), ipady=3
                )
                widget.insert("1.0", str(record.get(key, "") or ""))
            elif key == "attendance_date":
                from tkcalendar import DateEntry
                widget = DateEntry(
                    form, date_pattern="yyyy-mm-dd",
                    background="#172D49", foreground=self.TEXT,
                    borderwidth=0
                )
                current_date = record.get(key)
                if current_date:
                    try:
                        widget.set_date(current_date)
                    except (ValueError, TypeError):
                        pass
                widget.pack(
                    fill="x", padx=18, pady=(0, 5), ipady=7
                )
            else:
                widget = tk.Entry(
                    form, bg="#172D49", fg=self.TEXT,
                    insertbackground="white",
                    font=("Segoe UI", 10), relief="flat"
                )
                widget.pack(
                    fill="x", padx=18, pady=(0, 5), ipady=7
                )
                widget.insert(0, str(record.get(key, "") or ""))
            widgets[key] = widget

        def save():
            values = {}
            for key, widget in widgets.items():
                if key in multiline:
                    values[key] = widget.get("1.0", "end-1c").strip()
                else:
                    values[key] = widget.get().strip()
            dialog.destroy()
            self._dialog_result = values

        self._dialog_result = None
        tk.Button(
            form, text="SAVE RECORD", command=save,
            bg="#15803D", fg="white", relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=18, pady=9
        ).pack(anchor="w", padx=18, pady=18)

        dialog.wait_window()
        return self._dialog_result


    def _attendance_entry_dialog(self, title, record=None):
        record = record or {}
        dialog = tk.Toplevel(self.window)
        dialog.title(title)
        dialog.geometry("850x720")
        dialog.minsize(700, 600)
        dialog.configure(bg=self.BG)
        dialog.transient(self.window)
        dialog.grab_set()

        form = tk.Frame(dialog, bg=self.BG)
        form.pack(fill="both", expand=True, padx=25, pady=18)

        def heading(text):
            tk.Label(
                form, text=text, bg=self.BG, fg=self.CYAN,
                font=("Segoe UI", 10, "bold")
            ).pack(anchor="w", pady=(12, 5))

        heading("ATTENDANCE DATE")
        from tkcalendar import DateEntry
        date_widget = DateEntry(
            form, date_pattern="yyyy-mm-dd",
            background="#172D49", foreground=self.TEXT,
            borderwidth=0
        )
        if record.get("attendance_date"):
            try:
                date_widget.set_date(record["attendance_date"])
            except (ValueError, TypeError):
                pass
        date_widget.pack(fill="x", ipady=5)

        heading("SELECT ATTENDANCE STATUS")
        status_var = tk.StringVar(value=record.get("status", "Present"))
        status_frame = tk.Frame(form, bg=self.BG)
        status_frame.pack(fill="x")

        status_buttons = {}
        status_colors = {
            "Present": "#15803D",
            "Absent": "#B91C1C",
            "Late": "#D97706",
            "Leave": "#2563EB"
        }

        def choose_status(value):
            status_var.set(value)
            for name, button in status_buttons.items():
                button.configure(
                    relief="sunken" if name == value else "raised",
                    bd=3 if name == value else 1
                )
            if value == "Late":
                late_frame.pack(fill="x", pady=5)
            else:
                late_frame.pack_forget()

        for status in ("Present", "Absent", "Late", "Leave"):
            button = tk.Button(
                status_frame, text=status.upper(),
                bg=status_colors[status], fg="white",
                font=("Segoe UI", 10, "bold"),
                relief="raised", bd=1, padx=18, pady=10,
                command=lambda value=status: choose_status(value)
            )
            button.pack(side="left", padx=(0, 10), pady=5)
            status_buttons[status] = button

        heading("ATTENDANCE TIME")
        time_values = [
            f"{hour:02d}:{minute:02d}"
            for hour in range(24) for minute in range(0, 60, 5)
        ]
        current_time = record.get(
            "attendance_time", datetime.now().strftime("%H:%M")
        )
        if current_time not in time_values:
            time_values.append(current_time)
        time_widget = ttk.Combobox(
            form, values=time_values, state="normal",
            font=("Segoe UI", 10)
        )
        time_widget.set(current_time)
        time_widget.pack(fill="x", ipady=4)

        late_frame = tk.LabelFrame(
            form, text="LATE ATTENDANCE DETAILS",
            bg=self.BG, fg=self.CYAN,
            font=("Segoe UI", 10, "bold"),
            padx=12, pady=8
        )

        late_parts = tk.Frame(late_frame, bg=self.BG)
        late_parts.pack(fill="x")

        tk.Label(
            late_parts, text="Late Hours",
            bg=self.BG, fg=self.TEXT
        ).pack(side="left", padx=(0, 8))
        hours_widget = ttk.Combobox(
            late_parts, values=[str(x) for x in range(13)],
            state="readonly", width=8
        )
        hours_widget.set(str(record.get("late_hours", 0)))
        hours_widget.pack(side="left", padx=(0, 25))

        tk.Label(
            late_parts, text="Late Minutes",
            bg=self.BG, fg=self.TEXT
        ).pack(side="left", padx=(0, 8))
        minutes_widget = ttk.Combobox(
            late_parts, values=[str(x) for x in range(60)],
            state="readonly", width=8
        )
        minutes_widget.set(str(record.get("late_minutes", 0)))
        minutes_widget.pack(side="left")

        heading("LATE REASON")
        reasons = [
            "Traffic",
            "Transport Delay",
            "Personal Reason",
            "Medical Reason",
            "Family Emergency",
            "Weather",
            "Other"
        ]
        old_remarks = str(record.get("remarks", "") or "")
        reason = ""
        remarks = old_remarks
        prefix = "Late Reason: "
        if old_remarks.startswith(prefix):
            first, separator, remainder = old_remarks.partition("\n")
            reason = first[len(prefix):].strip()
            remarks = remainder if separator else ""

        reason_widget = ttk.Combobox(
            late_frame, values=reasons,
            state="normal", font=("Segoe UI", 10)
        )
        reason_widget.set(reason)
        reason_widget.pack(fill="x", pady=(0, 8))

        heading("REMARKS (OPTIONAL)")
        remarks_widget = tk.Text(
            form, height=3, wrap="word",
            bg="#172D49", fg=self.TEXT,
            insertbackground="white",
            font=("Segoe UI", 10), relief="flat"
        )
        tk.Label(
            form,
            text="Extra notes: e.g. prior information, class arrangement, or other important details. You can leave this blank.",
            bg=self.BG, fg=self.MUTED,
            font=("Segoe UI", 8), wraplength=750, justify="left"
        ).pack(anchor="w", pady=(3, 5))
        remarks_widget.pack(fill="x", ipady=4)
        remarks_widget.insert("1.0", remarks)

        def save():
            selected_status = status_var.get()
            selected_reason = reason_widget.get().strip()

            try:
                datetime.strptime(time_widget.get().strip(), "%H:%M")
            except ValueError:
                messagebox.showwarning(
                    "Invalid Attendance Time",
                    "Please enter time in 24-hour format, for example 09:35 or 14:20.",
                    parent=dialog
                )
                return
            if selected_status == "Late" and not selected_reason:
                messagebox.showwarning(
                    "Late Reason Required",
                    "Please select a reason for late attendance.",
                    parent=dialog
                )
                return

            final_remarks = remarks_widget.get("1.0", "end-1c").strip()
            if selected_status == "Late" and selected_reason:
                final_remarks = prefix + selected_reason + (
                    "\n" + final_remarks if final_remarks else ""
                )

            self._dialog_result = {
                "attendance_date": date_widget.get(),
                "status": selected_status,
                "attendance_time": time_widget.get(),
                "late_hours": hours_widget.get() if selected_status == "Late" else "0",
                "late_minutes": minutes_widget.get() if selected_status == "Late" else "0",
                "remarks": final_remarks
            }
            dialog.destroy()

        tk.Button(
            form, text="SAVE ATTENDANCE",
            command=save, bg="#15803D", fg="white",
            relief="flat", font=("Segoe UI", 11, "bold"),
            padx=22, pady=12
        ).pack(anchor="w", pady=18)

        self._dialog_result = None
        choose_status(status_var.get())
        dialog.wait_window()
        return self._dialog_result

    def add_attendance(self):
        fields = [
            ("attendance_date", "Date (YYYY-MM-DD)"),
            ("status", "Status (Present / Absent / Late / Leave)"),
            ("attendance_time", "Attendance Time"),
            ("late_hours", "Late Hours"),
            ("late_minutes", "Late Minutes"),
            ("remarks", "Remarks"),
        ]
        values = self._attendance_entry_dialog(
            "Add Teacher Attendance",
            {
                "attendance_date": date.today().isoformat(),
                "status": "Present",
                "attendance_time": datetime.now().strftime("%H:%M"),
                "late_hours": "0", "late_minutes": "0"
            }
        )
        if not values:
            return
        try:
            values["attendance_date"] = datetime.strptime(values["attendance_date"], "%Y-%m-%d").strftime("%Y-%m-%d")
            add_teacher_attendance(
                self.teacher_id,
                values["attendance_date"],
                values["status"],
                values["attendance_time"],
                "MANUAL",
                int(values["late_hours"] or 0),
                int(values["late_minutes"] or 0),
                values["remarks"]
            )
            self.refresh_attendance()
        except Exception as error:
            messagebox.showerror(
                "Attendance Save Failed", str(error),
                parent=self.window
            )

    def edit_attendance(self):
        record = self._selected_record(
            self.attendance_tree, self.attendance_records
        )
        if not record:
            return
        fields = [
            ("attendance_date", "Date (YYYY-MM-DD)"),
            ("status", "Status"),
            ("attendance_time", "Attendance Time"),
            ("late_hours", "Late Hours"),
            ("late_minutes", "Late Minutes"),
            ("remarks", "Remarks"),
        ]
        values = self._attendance_entry_dialog(
            "Edit Teacher Attendance", record
        )
        if not values:
            return
        try:
            values["attendance_date"] = datetime.strptime(values["attendance_date"], "%Y-%m-%d").strftime("%Y-%m-%d")
            values["late_hours"] = int(values["late_hours"] or 0)
            values["late_minutes"] = int(values["late_minutes"] or 0)
            update_teacher_attendance(record["id"], **values)
            self.refresh_attendance()
        except Exception as error:
            messagebox.showerror(
                "Attendance Update Failed", str(error),
                parent=self.window
            )

    def remove_attendance(self):
        record = self._selected_record(
            self.attendance_tree, self.attendance_records
        )
        if not record:
            return
        if not messagebox.askyesno(
            "Delete Attendance",
            "Delete this selected attendance record?",
            parent=self.window
        ):
            return
        try:
            delete_teacher_attendance(record["id"])
            self.refresh_attendance()
        except Exception as error:
            messagebox.showerror(
                "Delete Failed", str(error), parent=self.window
            )

    def add_teaching(self):
        self._edit_teaching_record()

    def edit_teaching(self):
        record = self._selected_record(
            self.teaching_tree, self.teaching_records
        )
        if record:
            self._edit_teaching_record(record)

    def _edit_teaching_record(self, record=None):
        fields = [
            ("record_date", "Record Date (YYYY-MM-DD)"),
            ("subject", "Subject"),
            ("classes", "Classes / Batch / Section"),
            ("taught_today", "What was taught today?"),
            ("previous_topics", "Previously taught topics"),
            ("planned_tomorrow", "What is planned for tomorrow?"),
            ("future_syllabus", "Future syllabus / lesson plan"),
            ("completed_topics", "Completed topics"),
            ("remaining_topics", "Remaining topics"),
            ("progress", "Progress (Completed / In Progress / Planned)"),
            ("feedback", "Feedback / Notes"),
        ]
        long_fields = [
            "taught_today", "previous_topics", "planned_tomorrow",
            "future_syllabus", "completed_topics",
            "remaining_topics", "feedback"
        ]
        defaults = {"record_date": date.today().isoformat()}
        if record is None:
            record = defaults
        values = self._entry_dialog(
            "Teaching Record", fields, record, long_fields
        )
        if not values:
            return
        try:
            values["record_date"] = datetime.strptime(values["record_date"], "%Y-%m-%d").strftime("%Y-%m-%d")
            if record.get("id"):
                update_teaching_record(record["id"], **values)
            else:
                add_teaching_record(self.teacher_id, **values)
            self.refresh_teaching()
        except Exception as error:
            messagebox.showerror(
                "Teaching Record Save Failed", str(error),
                parent=self.window
            )

    def remove_teaching(self):
        record = self._selected_record(
            self.teaching_tree, self.teaching_records
        )
        if not record:
            return
        if not messagebox.askyesno(
            "Delete Teaching Record",
            "Delete this selected teaching record?",
            parent=self.window
        ):
            return
        try:
            delete_teaching_record(record["id"])
            self.refresh_teaching()
        except Exception as error:
            messagebox.showerror(
                "Delete Failed", str(error), parent=self.window
            )

    def show_teaching_details(self, event=None):
        record = self._selected_record(
            self.teaching_tree, self.teaching_records
        )
        if not record:
            return
        labels = {
            "record_date": "Date",
            "subject": "Subject",
            "classes": "Classes",
            "taught_today": "Taught Today",
            "previous_topics": "Previous Topics",
            "planned_tomorrow": "Planned for Tomorrow",
            "future_syllabus": "Future Syllabus",
            "completed_topics": "Completed Topics",
            "remaining_topics": "Remaining Topics",
            "progress": "Progress",
            "feedback": "Feedback",
        }
        content = "\n\n".join(
            f"{label}:\n{record.get(key, '')}"
            for key, label in labels.items()
        )
        self.teaching_details.configure(state="normal")
        self.teaching_details.delete("1.0", "end")
        self.teaching_details.insert("1.0", content)
        self.teaching_details.configure(state="disabled")

    def export_pdf(self):
        path = filedialog.asksaveasfilename(
            parent=self.window,
            title="Save Teacher 360 PDF",
            defaultextension=".pdf",
            initialfile=f"Teacher_360_{self.teacher_id}.pdf",
            filetypes=[("PDF files", "*.pdf")]
        )
        if not path:
            return
        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import (
                getSampleStyleSheet, ParagraphStyle
            )
            from reportlab.lib.utils import ImageReader
            from reportlab.lib.units import mm
            from reportlab.platypus import (
                SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
                Image as RLImage
            )
            from io import BytesIO

            doc = SimpleDocTemplate(
                path, pagesize=landscape(A4),
                rightMargin=12 * mm, leftMargin=12 * mm,
                topMargin=12 * mm, bottomMargin=12 * mm
            )
            styles = getSampleStyleSheet()
            brand_title = ParagraphStyle(
                "ClassIQBrandTitle",
                parent=styles["Title"],
                textColor=colors.HexColor("#12345A"),
                alignment=0,
                fontSize=19,
                leading=23
            )

            logo_path = (
                Path(__file__).resolve().parents[2]
                / "assets" / "logo" / "ClassIQ AI.jpeg"
            )

            header_content = Paragraph(
                "CLASSIQ AI<br/>TEACHER 360 REPORT",
                brand_title
            )

            if logo_path.is_file():
                logo_reader = ImageReader(str(logo_path))
                logo_width, logo_height = logo_reader.getSize()
                scale = min(
                    (28 * mm) / logo_width,
                    (22 * mm) / logo_height
                )
                logo = RLImage(
                    str(logo_path),
                    width=logo_width * scale,
                    height=logo_height * scale
                )
                header = Table(
                    [[logo, header_content]],
                    colWidths=[38 * mm, 225 * mm]
                )
                header.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1),
                     colors.HexColor("#EAF4FF")),
                    ("BOX", (0, 0), (-1, -1), 0.8,
                     colors.HexColor("#2563EB")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 12),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 12),
                    ("TOPPADDING", (0, 0), (-1, -1), 9),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
                ]))
                story = [header, Spacer(1, 12)]
            else:
                story = [
                    Paragraph(
                        "CLASSIQ AI - TEACHER 360 REPORT",
                        styles["Title"]
                    ),
                    Spacer(1, 8),
                ]

            story.extend([
                Paragraph(
                    f"<b>Name:</b> {escape(self.teacher.get('full_name', ''))}"
                    f" &nbsp;&nbsp; <b>Teacher ID:</b> {escape(self.teacher_id)}",
                    styles["Normal"]
                ),
                Paragraph(
                    f"<b>Subjects:</b> {escape(', '.join(self.teacher.get('subjects', [])))}"
                    f" &nbsp;&nbsp; <b>Designation:</b> "
                    f"{escape(self.teacher.get('designation') or '')}",
                    styles["Normal"]
                ),
                Spacer(1, 12),
                Paragraph("ATTENDANCE HISTORY", styles["Heading2"])
            ])

            attendance = list_teacher_attendance(self.teacher_id)
            teaching = list_teaching_records(self.teacher_id)

            status_counts = Counter(
                str(item.get("status", "") or "").strip().lower()
                for item in attendance
            )
            present = status_counts["present"]
            absent = status_counts["absent"]
            late = status_counts["late"]
            leave = status_counts["leave"]
            attendance_days = present + absent + late
            attendance_rate = (
                (present + late) / attendance_days * 100
                if attendance_days else 0
            )

            completed = 0
            remaining = 0
            for record in teaching:
                for field in ("completed_topics", "remaining_topics"):
                    value = str(record.get(field, "") or "")
                    topics = [
                        item.strip(" -\t")
                        for item in value.replace(";", "\n").splitlines()
                        if item.strip(" -\t")
                    ]
                    if field == "completed_topics":
                        completed += len(topics)
                    else:
                        remaining += len(topics)

            total_topics = completed + remaining
            teaching_progress = (
                completed / total_topics * 100 if total_topics else 0
            )

            summary_data = [
                ["TEACHER 360 OVERVIEW", "VALUE"],
                ["Total Attendance Records", str(len(attendance))],
                ["Present", str(present)],
                ["Absent", str(absent)],
                ["Late", str(late)],
                ["Leave", str(leave)],
                ["Attendance Rate", f"{attendance_rate:.1f}%"],
                ["Teaching Records", str(len(teaching))],
                ["Completed Topics", str(completed)],
                ["Remaining Topics", str(remaining)],
                ["Teaching Progress", f"{teaching_progress:.1f}%"],
            ]
            summary_table = Table(
                summary_data, colWidths=[75 * mm, 35 * mm]
            )
            summary_table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A5F")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#EAF1F8")),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ]))
            story.insert(5, Paragraph("OVERVIEW SUMMARY", styles["Heading2"]))
            story.insert(6, summary_table)
            story.insert(7, Spacer(1, 14))

            chart_buffer = BytesIO()
            self.chart_figure.savefig(
                chart_buffer, format="png", dpi=150,
                bbox_inches="tight",
                facecolor=self.chart_figure.get_facecolor()
            )
            chart_buffer.seek(0)
            chart_image = RLImage(
                chart_buffer, width=240 * mm, height=140 * mm
            )
            story.insert(
                8, Paragraph("PERFORMANCE CHARTS", styles["Heading2"])
            )
            story.insert(9, chart_image)
            story.insert(10, Spacer(1, 14))

            attendance_data = [[
                "Date", "Status", "Time", "Verification",
                "Late Hours", "Late Minutes", "Remarks"
            ]]
            for item in attendance:
                attendance_data.append([
                    item["attendance_date"], item["status"],
                    item["attendance_time"], item["verification"],
                    str(item["late_hours"]), str(item["late_minutes"]),
                    Paragraph(escape(item["remarks"] or ""), styles["Normal"])
                ])
            if len(attendance_data) == 1:
                attendance_data.append(["No attendance records", "", "", "", "", "", ""])

            table = Table(
                attendance_data,
                repeatRows=1,
                colWidths=[25*mm, 22*mm, 20*mm, 28*mm, 20*mm, 22*mm, 105*mm]
            )
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A5F")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white, colors.HexColor("#EAF1F8")
                ]),
            ]))
            story.extend([table, Spacer(1, 14)])
            story.append(
                Paragraph("TEACHING ROADMAP & SYLLABUS", styles["Heading2"])
            )

            for item in teaching:
                story.append(Paragraph(
                    f"<b>{escape(item['record_date'])} | "
                    f"{escape(item['subject'] or '')} | "
                    f"{escape(item['classes'] or '')}</b>",
                    styles["Heading3"]
                ))
                for key, label in (
                    ("taught_today", "Taught Today"),
                    ("previous_topics", "Previous Topics"),
                    ("planned_tomorrow", "Planned Tomorrow"),
                    ("future_syllabus", "Future Syllabus"),
                    ("completed_topics", "Completed Topics"),
                    ("remaining_topics", "Remaining Topics"),
                    ("progress", "Progress"),
                    ("feedback", "Feedback"),
                ):
                    value = item.get(key, "")
                    if value:
                        story.append(Paragraph(
                            f"<b>{label}:</b> {escape(value).replace(chr(10), '<br/>')}",
                            styles["Normal"]
                        ))
                story.append(Spacer(1, 8))

            if not teaching:
                story.append(Paragraph(
                    "No teaching records available.", styles["Normal"]
                ))

            def draw_page_number(pdf_canvas, document):
                pdf_canvas.saveState()
                page_width, _ = landscape(A4)
                pdf_canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
                pdf_canvas.line(
                    12 * mm, 9 * mm, page_width - 12 * mm, 9 * mm
                )
                pdf_canvas.setFont("Helvetica", 8)
                pdf_canvas.setFillColor(colors.HexColor("#475569"))
                pdf_canvas.drawString(
                    12 * mm, 5 * mm,
                    f"CLASSIQ AI | Teacher 360 | {self.teacher_id}"
                )
                pdf_canvas.drawRightString(
                    page_width - 12 * mm, 5 * mm,
                    f"Page {document.page}"
                )
                pdf_canvas.restoreState()

            doc.build(
                story,
                onFirstPage=draw_page_number,
                onLaterPages=draw_page_number
            )
            messagebox.showinfo(
                "PDF Export", f"Teacher 360 PDF saved:\n{path}",
                parent=self.window
            )
        except Exception as error:
            messagebox.showerror(
                "PDF Export Failed", str(error), parent=self.window
            )


def open_teacher_profile(parent, teacher):
    return TeacherProfile360(parent, teacher)
