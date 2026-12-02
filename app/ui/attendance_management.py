import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
import os
import subprocess
import sys
import pandas as pd
from datetime import datetime
import re
import student_manager


PROJECT_ROOT = Path(__file__).resolve().parents[2]
EXCEL_FILE = Path(os.environ.get("CLASSIQ_EXCEL_FILE", str(PROJECT_ROOT / "data" / "SMARTCLASS_AI.xlsx"))).resolve()


def _get_selected_academic_year():
    year_file = PROJECT_ROOT / "data" / "classiq_selected_academic_year.txt"
    try:
        year = year_file.read_text(encoding="utf-8").strip()
        if year.isdigit() and 2026 <= int(year) <= 2090:
            return year
    except OSError:
        pass
    return str(pd.Timestamp.now().year)


def _filter_attendance_for_selected_year(df):
    df = df.copy()

    if "Academic_Year" not in df.columns:
        df["Academic_Year"] = ""

    df["Academic_Year"] = (
        df["Academic_Year"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )
    missing = df["Academic_Year"].eq("")

    if "Date" in df.columns:
        dates = pd.to_datetime(df["Date"], errors="coerce")
        valid = missing & dates.notna()
        df.loc[valid, "Academic_Year"] = (
            dates.loc[valid].dt.year.astype(int).astype(str)
        )

    selected_year = str(_get_selected_academic_year()).strip()
    return df.loc[df["Academic_Year"].eq(selected_year)].copy()


class AttendanceManagement:
    def __init__(self, parent=None, current_user=None):
        self.parent = parent
        self.current_user = current_user

        if parent is None:
            self.root = tk.Tk()
            self.standalone = True
        else:
            self.root = tk.Toplevel(parent)
            self.standalone = False

        self.root.title("ClassIQ AI - Attendance Management")
        self.root.geometry("1200x760")
        self.root.minsize(1000, 650)
        self.root.configure(bg="#F4F7FB")

        self.df = pd.DataFrame()

        self._build_ui()
        self.root.after_idle(
            lambda: self.root.state("zoomed")
            if self.root.winfo_exists() else None
        )
        self.load_data()

        self.root.protocol("WM_DELETE_WINDOW", self.back_to_dashboard)
        self.root.after(150, lambda: self.root.state("zoomed"))

    def _build_ui(self):
        header = tk.Frame(self.root, bg="#0F172A", height=82)
        header.pack(side="top", fill="x")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="Attendance Management",
            font=("Segoe UI", 22, "bold"),
            fg="white",
            bg="#0F172A"
        ).pack(anchor="w", padx=25, pady=(14, 0))

        tk.Label(
            header,
            text="ClassIQ AI  Ã¢â‚¬Â¢  Attendance History & Analytics",
            font=("Segoe UI", 10),
            fg="#CBD5E1",
            bg="#0F172A"
        ).pack(anchor="w", padx=27, pady=(2, 0))

        page_area = tk.Frame(self.root, bg="#F4F7FB")
        page_area.pack(side="top", fill="both", expand=True, padx=25, pady=(18, 78))

        page_canvas = tk.Canvas(page_area, bg="#F4F7FB", highlightthickness=0)
        page_scrollbar = ttk.Scrollbar(
            page_area, orient="vertical", command=page_canvas.yview
        )
        page_canvas.configure(yscrollcommand=page_scrollbar.set)
        page_scrollbar.pack(side="right", fill="y")
        page_canvas.pack(side="left", fill="both", expand=True)

        content = tk.Frame(page_canvas, bg="#F4F7FB")
        content_window = page_canvas.create_window(
            (0, 0), window=content, anchor="nw"
        )

        content.bind(
            "<Configure>",
            lambda event: page_canvas.configure(
                scrollregion=page_canvas.bbox("all")
            )
        )
        def _sync_content_geometry(event=None):
            """Keep the scrollable content at least as tall as the viewport."""
            try:
                if not page_canvas.winfo_exists() or not content.winfo_exists():
                    return

                canvas_width = max(1, page_canvas.winfo_width())
                canvas_height = max(1, page_canvas.winfo_height())
                requested_height = content.winfo_reqheight()
                target_height = max(canvas_height, requested_height)

                page_canvas.itemconfigure(
                    content_window,
                    width=canvas_width,
                    height=target_height
                )
            except tk.TclError:
                pass

        self._sync_attendance_page_geometry = _sync_content_geometry
        page_canvas.bind("<Configure>", _sync_content_geometry)

        wheel_remainder = 0.0

        def _on_page_mousewheel(event):
            nonlocal wheel_remainder

            try:
                if event.widget.winfo_toplevel() != page_canvas.winfo_toplevel():
                    return

                px, py = event.widget.winfo_pointerxy()
                target = page_canvas

                # Route wheel events using the table's actual screen bounds.
                try:
                    tree = self.tree
                    tx = tree.winfo_rootx()
                    ty = tree.winfo_rooty()
                    tw = tree.winfo_width()
                    th = tree.winfo_height()

                    if tx <= px < tx + tw and ty <= py < ty + th:
                        target = tree
                except (tk.TclError, AttributeError):
                    pass

                if getattr(event, "num", None) == 4:
                    units = -3
                elif getattr(event, "num", None) == 5:
                    units = 3
                else:
                    delta = getattr(event, "delta", 0)
                    if not delta:
                        return "break"

                    wheel_remainder += (-delta / 120.0) * 3
                    units = int(wheel_remainder)
                    wheel_remainder -= units

                    if units == 0:
                        return "break"

                target.yview_scroll(units, "units")
                return "break"

            except (tk.TclError, AttributeError):
                return

        page_canvas.bind_all("<MouseWheel>", _on_page_mousewheel, add="+")
        page_canvas.bind_all("<Button-4>", _on_page_mousewheel, add="+")
        page_canvas.bind_all("<Button-5>", _on_page_mousewheel, add="+")

        filter_frame = tk.Frame(content, bg="white", bd=1, relief="solid")
        filter_frame.pack(side="top", fill="x")

        tk.Label(
            filter_frame,
            text="SEARCH ATTENDANCE",
            font=("Segoe UI", 10, "bold"),
            fg="#334155",
            bg="white"
        ).grid(row=0, column=0, padx=15, pady=(12, 5), sticky="w")

        self.search_var = tk.StringVar()

        search_entry = tk.Entry(
            filter_frame,
            textvariable=self.search_var,
            width=32,
            bg="white",
            fg="#111827",
            insertbackground="#111827",
            relief="solid",
            bd=1
        )
        search_entry.grid(row=1, column=0, padx=15, pady=(0, 12), sticky="w")
        self.search_var.trace_add("write", lambda *_: self.apply_filter())

        tk.Label(
            filter_frame,
            text="Status",
            font=("Segoe UI", 9, "bold"),
            fg="#475569",
            bg="white"
        ).grid(row=0, column=1, padx=10, pady=(12, 5), sticky="w")

        self.status_var = tk.StringVar(value="ALL")
        status_box = ttk.Combobox(
            filter_frame,
            textvariable=self.status_var,
            values=("ALL", "PRESENT", "ABSENT", "LATE", "LEAVE"),
            state="readonly",
            width=14
        )
        status_box.grid(row=1, column=1, padx=10, pady=(0, 12), sticky="w")
        status_box.bind("<<ComboboxSelected>>", lambda e: self.apply_filter())

        tk.Button(
            filter_frame,
            text="Refresh",
            command=self.load_data,
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=7,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).grid(row=1, column=2, padx=10, pady=(0, 12), sticky="w")

        self.all_years_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            filter_frame,
            text="ALL YEARS",
            variable=self.all_years_var,
            command=self.apply_filter
        ).grid(row=1, column=3, padx=8, pady=(0, 12), sticky="w")

        tk.Button(
            filter_frame,
            text="Export PDF",
            command=self.export_pdf,
            bg="#0F766E",
            fg="white",
            activebackground="#115E59",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=14,
            pady=7,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).grid(row=1, column=4, padx=8, pady=(0, 12), sticky="w")

        tk.Label(
            filter_frame, text="Month",
            font=("Segoe UI", 9, "bold"),
            fg="#475569", bg="white"
        ).grid(row=0, column=5, padx=(8, 4), pady=(12, 5), sticky="w")

        self.month_filter_var = tk.StringVar(value=datetime.now().strftime("%B"))
        self.month_filter_box = ttk.Combobox(
            filter_frame,
            textvariable=self.month_filter_var,
            values=("All Months", "January", "February", "March",
                    "April", "May", "June", "July", "August",
                    "September", "October", "November", "December"),
            state="readonly",
            width=13
        )
        self.month_filter_box.grid(
            row=1, column=5, padx=(8, 4), pady=(0, 12), sticky="w"
        )
        self.month_filter_box.bind(
            "<<ComboboxSelected>>", lambda e: self.apply_filter()
        )

        tk.Label(
            filter_frame, text="Year",
            font=("Segoe UI", 9, "bold"),
            fg="#475569", bg="white"
        ).grid(row=0, column=6, padx=(4, 12), pady=(12, 5), sticky="w")

        self.year_filter_var = tk.StringVar(value="All Years")
        self.year_filter_box = ttk.Combobox(
            filter_frame,
            textvariable=self.year_filter_var,
            values=("All Years",),
            state="readonly",
            width=10
        )
        self.year_filter_box.grid(
            row=1, column=6, padx=(4, 12), pady=(0, 12), sticky="w"
        )
        self.year_filter_box.bind(
            "<<ComboboxSelected>>", lambda e: self.apply_filter()
        )

        summary_frame = tk.Frame(content, bg="#F8FAFC", bd=1, relief="solid")
        summary_frame.pack(side="top", fill="x", pady=(12, 0))

        tk.Label(
            summary_frame,
            text="MONTHLY ATTENDANCE SUMMARY",
            font=("Segoe UI", 10, "bold"),
            fg="#1E293B",
            bg="#F8FAFC"
        ).grid(row=0, column=0, columnspan=8, padx=12, pady=(10, 6), sticky="w")

        tk.Label(summary_frame, text="Student ID", bg="#F8FAFC", fg="#475569").grid(
            row=1, column=0, padx=(12, 5), pady=(0, 10), sticky="w"
        )
        self.summary_student_var = tk.StringVar()
        ttk.Entry(
            summary_frame, textvariable=self.summary_student_var, width=16
        ).grid(row=1, column=1, padx=5, pady=(0, 10), sticky="w")

        tk.Label(summary_frame, text="Month", bg="#F8FAFC", fg="#475569").grid(
            row=1, column=2, padx=5, pady=(0, 10), sticky="w"
        )
        self.summary_month_var = tk.StringVar(value=str(datetime.now().month))
        ttk.Combobox(
            summary_frame,
            textvariable=self.summary_month_var,
            values=tuple(str(i) for i in range(1, 13)),
            state="readonly",
            width=5
        ).grid(row=1, column=3, padx=5, pady=(0, 10), sticky="w")

        tk.Label(summary_frame, text="Year", bg="#F8FAFC", fg="#475569").grid(
            row=1, column=4, padx=5, pady=(0, 10), sticky="w"
        )
        self.summary_year_var = tk.StringVar(value=str(datetime.now().year))
        ttk.Entry(
            summary_frame, textvariable=self.summary_year_var, width=8
        ).grid(row=1, column=5, padx=5, pady=(0, 10), sticky="w")

        tk.Button(
            summary_frame,
            text="Show Summary",
            command=self._show_monthly_summary,
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=12,
            pady=5,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).grid(row=1, column=6, padx=10, pady=(0, 10), sticky="w")

        self.summary_result_var = tk.StringVar(
            value="Enter a Student ID and select a month to view recorded attendance."
        )
        tk.Label(
            summary_frame,
            textvariable=self.summary_result_var,
            font=("Segoe UI", 9),
            fg="#334155",
            bg="#F8FAFC",
            justify="left",
            anchor="w",
            wraplength=1050
        ).grid(row=2, column=0, columnspan=8, padx=12, pady=(0, 10), sticky="w")

        attendance_actions = tk.Frame(content, bg="#F4F7FB")
        attendance_actions.pack(side="top", fill="x", pady=(12, 0))

        if self.current_user and self.current_user.get("role") == "admin":
            tk.Button(
                attendance_actions,
                text="Edit Selected",
                command=self.edit_selected,
                bg="#2563EB",
                fg="white",
                activebackground="#1D4ED8",
                relief="flat",
                bd=0,
                padx=14,
                pady=7,
                cursor="hand2",
                font=("Segoe UI", 9, "bold")
            ).pack(side="left", padx=(0, 8))

            tk.Button(
                attendance_actions,
                text="Delete Selected",
                command=self.delete_selected,
                bg="#DC2626",
                fg="white",
                activebackground="#B91C1C",
                relief="flat",
                bd=0,
                padx=14,
                pady=7,
                cursor="hand2",
                font=("Segoe UI", 9, "bold")
            ).pack(side="left", padx=8)


        tk.Label(
            attendance_actions,
            text="Auto-save: ON (after confirmed edits/deletions)",
            bg="#F4F7FB",
            fg="#047857",
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=12)

        tk.Button(
            attendance_actions,
            text="+ Mark Attendance",
            command=self.open_mark_attendance,
            bg="#0F766E",
            fg="white",
            activebackground="#115E59",
            relief="flat",
            bd=0,
            padx=14,
            pady=7,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).pack(side="right", padx=5)

        tk.Button(
            attendance_actions,
            text="QR Scan",
            command=self.scan_qr_attendance,
            bg="#7C3AED",
            fg="white",
            activebackground="#6D28D9",
            relief="flat",
            bd=0,
            padx=14,
            pady=7,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).pack(side="right", padx=5)

        late_panel = tk.LabelFrame(
            content,
            text="  LATE ATTENDANCE SUMMARY  ",
            bg="white",
            fg="#B91C1C",
            font=("Segoe UI", 10, "bold"),
            bd=1,
            relief="solid",
            padx=6,
            pady=5
        )
        late_panel.pack(side="top", fill="x", pady=(12, 0))

        late_columns = ("Date", "Student ID", "Name", "Status", "Late Duration")
        self.late_tree = ttk.Treeview(
            late_panel,
            columns=late_columns,
            show="headings",
            height=4
        )
        late_widths = {
            "Date": 130,
            "Student ID": 110,
            "Name": 240,
            "Status": 140,
            "Late Duration": 150
        }
        for column in late_columns:
            self.late_tree.heading(column, text=column)
            self.late_tree.column(
                column,
                width=late_widths[column],
                minwidth=80,
                anchor="w",
                stretch=True
            )

        late_scrollbar = ttk.Scrollbar(
            late_panel,
            orient="vertical",
            command=self.late_tree.yview
        )
        self.late_tree.configure(yscrollcommand=late_scrollbar.set)
        self.late_tree.pack(side="left", fill="x", expand=True)
        late_scrollbar.pack(side="right", fill="y")

        self.late_tree.tag_configure(
            "late_warning",
            foreground="#B91C1C",
            background="#FEE2E2"
        )

        table_frame = tk.Frame(content, bg="white", bd=1, relief="solid")
        table_frame.pack(side="top", fill="both", expand=True, pady=(8, 0))

        columns = (
            "Date",
            "Student ID",
            "Name",
            "Status",
            "Time",
            "Verification",
            "Remarks"
        )

        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings"
        )
        self.tree.configure(height=18)
        self.root.bind("<Configure>", self._resize_table, add="+")

        # Professional attendance status colours
        self.tree.tag_configure(
            "status_present",
            background="#DCFCE7",
            foreground="#166534",
        )
        self.tree.tag_configure(
            "status_late",
            background="#FEE2E2",
            foreground="#B91C1C",
        )
        self.tree.tag_configure(
            "status_absent",
            background="#FEE2E2",
            foreground="#991B1B",
        )
        self.tree.tag_configure(
            "status_early",
            background="#DBEAFE",
            foreground="#1E40AF",
        )
        self.tree.tag_configure(
            "status_leave",
            background="#F3E8FF",
            foreground="#6B21A8",
        )

        widths = {
            "Date": 110,
            "Student ID": 110,
            "Name": 190,
            "Status": 100,
            "Time": 100,
            "Verification": 130,
            "Remarks": 260
        }

        for column in columns:
            self.tree.heading(column, text=column)
            self.tree.column(
                column,
                width=widths[column],
                anchor="center"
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

        bottom_bar = tk.Frame(
            self.root,
            bg="#F4F7FB",
            height=58
        )
        bottom_bar.pack(
            side="bottom",
            fill="x",
            padx=25,
            pady=(0, 12)
        )
        bottom_bar.pack_propagate(False)
        bottom_bar.lift()

        tk.Button(
            bottom_bar,
            text="Start AI Attendance Camera",
            command=self.start_camera,
            bg="#059669",
            fg="white",
            activebackground="#047857",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=8,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).pack(side="left")

        tk.Button(
            bottom_bar,
            text="Back to Dashboard",
            command=self.back_to_dashboard,
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=8,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).pack(side="right")


    def open_mark_attendance(self, preset_student_id="", verification="Manual"):
        """Search a student by ID/name and record attendance."""
        try:
            students = student_manager.load_students()

            allowed_ids = self._get_allowed_student_ids()
            if allowed_ids is not None:
                if "Student_ID" in students.columns:
                    students = students[
                        students["Student_ID"]
                        .astype(str)
                        .str.strip()
                        .str.upper()
                        .isin(allowed_ids)
                    ].copy()
                else:
                    students = students.iloc[0:0].copy()

            if students.empty:
                messagebox.showinfo(
                    "Students",
                    "No students are available in your assigned classes.",
                    parent=self.root
                )
                return
        except Exception as exc:
            messagebox.showerror("Student Records", str(exc), parent=self.root)
            return

        win = tk.Toplevel(self.root)
        win.title("ClassIQ AI - Mark Attendance")
        win.geometry("650x720")
        win.minsize(600, 650)
        win.configure(bg="#F1F5F9")
        win.resizable(True, True)

        tk.Label(
            win, text="MARK STUDENT ATTENDANCE",
            font=("Segoe UI", 17, "bold"),
            bg="#0F172A", fg="white", pady=17
        ).pack(fill="x")

        panel = tk.Frame(win, bg="white", padx=22, pady=18)
        panel.pack(fill="both", expand=True, padx=18, pady=18)

        tk.Label(
            panel, text="Search by Roll Number or Student Name",
            bg="white", fg="#334155",
            font=("Segoe UI", 10, "bold")
        ).pack(anchor="w")

        search_var = tk.StringVar()
        search_entry = ttk.Entry(panel, textvariable=search_var, font=("Segoe UI", 11))
        search_entry.pack(fill="x", pady=(6, 10))

        results = tk.Listbox(
            panel, height=5, font=("Segoe UI", 10),
            activestyle="dotbox", selectmode="single"
        )
        results.pack(fill="x", expand=False)

        student_id_var = tk.StringVar(value=str(preset_student_id).strip().upper())
        student_name_var = tk.StringVar()
        status_var = tk.StringVar(value="Present")

        def refresh_results(*_):
            query = search_var.get().strip().lower()
            results.delete(0, "end")
            active = students.copy()
            if "Active" in active.columns:
                active = active[
                    active["Active"].astype(str).str.upper().isin(["YES", "TRUE", "1"])
                ]
            for _, row in active.iterrows():
                sid = str(row.get("Student_ID", "")).strip()
                name = str(row.get("Name", "")).strip()
                if sid and (not query or query in sid.lower() or query in name.lower()):
                    results.insert("end", f"{sid}  |  {name}")

        def choose_student(_event=None):
            selected = results.curselection()
            if not selected:
                return
            value = results.get(selected[0])
            sid, _, name = value.partition("|")
            student_id_var.set(sid.strip().upper())
            student_name_var.set(name.strip())

        search_var.trace_add("write", refresh_results)
        results.bind("<<ListboxSelect>>", choose_student)
        refresh_results()

        if preset_student_id:
            match = students[
                students["Student_ID"].astype(str).str.strip().str.upper()
                == str(preset_student_id).strip().upper()
            ]
            if not match.empty:
                student_name_var.set(str(match.iloc[0].get("Name", "")))
                search_var.set(str(preset_student_id))

        selected_panel = tk.Frame(panel, bg="#F8FAFC", padx=12, pady=10)
        selected_panel.pack(fill="x", pady=12)

        tk.Label(
            selected_panel, text="Selected Student ID",
            bg="#F8FAFC", fg="#475569"
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            selected_panel, textvariable=student_id_var,
            bg="#F8FAFC", fg="#0F172A",
            font=("Segoe UI", 11, "bold")
        ).grid(row=0, column=1, sticky="w", padx=10)

        tk.Label(
            selected_panel, text="Student Name",
            bg="#F8FAFC", fg="#475569"
        ).grid(row=1, column=0, sticky="w", pady=(7, 0))
        tk.Label(
            selected_panel, textvariable=student_name_var,
            bg="#F8FAFC", fg="#0F172A",
            font=("Segoe UI", 10, "bold")
        ).grid(row=1, column=1, sticky="w", padx=10, pady=(7, 0))

        tk.Label(
            panel, text="Attendance Status",
            bg="white", fg="#334155",
            font=("Segoe UI", 10, "bold")
        ).pack(anchor="w")

        ttk.Combobox(
            panel, textvariable=status_var,
            values=("Present", "Absent", "Late", "Leave"),
            state="readonly", font=("Segoe UI", 10)
        ).pack(fill="x", pady=(5, 10))

        late_panel = tk.LabelFrame(
            panel, text="Check-in Time & Late Details",
            bg="white", fg="#334155", padx=10, pady=8
        )
        late_panel.pack(fill="x", pady=(0, 10))

        checkin_var = tk.StringVar(value=datetime.now().strftime("%I:%M %p"))
        late_mode_var = tk.StringVar(value="Manual")
        late_hours_var = tk.StringVar(value="0")
        late_minutes_var = tk.StringVar(value="0")

        tk.Label(late_panel, text="Check-in Time (e.g. 09:15 AM)",
                 bg="white").grid(row=0, column=0, sticky="w")
        ttk.Entry(late_panel, textvariable=checkin_var, width=18).grid(
            row=0, column=1, sticky="w", padx=8, pady=3
        )
        tk.Label(late_panel, text="Late Entry Mode",
                 bg="white").grid(row=1, column=0, sticky="w")
        ttk.Combobox(
            late_panel, textvariable=late_mode_var,
            values=("Manual", "Automatic"), state="readonly", width=15
        ).grid(row=1, column=1, sticky="w", padx=8, pady=3)
        tk.Label(late_panel, text="Late Hours",
                 bg="white").grid(row=2, column=0, sticky="w")
        ttk.Entry(late_panel, textvariable=late_hours_var, width=8).grid(
            row=2, column=1, sticky="w", padx=8, pady=3
        )
        tk.Label(late_panel, text="Late Minutes",
                 bg="white").grid(row=3, column=0, sticky="w")
        ttk.Entry(late_panel, textvariable=late_minutes_var, width=8).grid(
            row=3, column=1, sticky="w", padx=8, pady=3
        )
        tk.Label(
            late_panel,
            text="Automatic mode uses the student's assigned shift.",
            bg="white", fg="#64748B", font=("Segoe UI", 8)
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(4, 0))

        def save():
            sid = student_id_var.get().strip().upper()
            if not sid:
                messagebox.showwarning("Select Student", "Please select a student.", parent=win)
                return
            try:
                self._save_new_attendance(
                    sid, status_var.get(), verification,
                    checkin_time=checkin_var.get().strip(),
                    late_hours=late_hours_var.get().strip(),
                    late_minutes=late_minutes_var.get().strip(),
                    late_mode=late_mode_var.get()
                )
                win.destroy()
            except Exception as exc:
                messagebox.showerror("Attendance Error", str(exc), parent=win)

        tk.Button(
            panel, text="SAVE ATTENDANCE",
            command=save, bg="#0F766E", fg="white",
            activebackground="#115E59", relief="flat",
            font=("Segoe UI", 10, "bold"),
            padx=15, pady=10, cursor="hand2"
        ).pack(fill="x")

        search_entry.focus_set()

    def _save_new_attendance(
        self, student_id, status, verification,
        checkin_time=None, late_hours=0, late_minutes=0,
        late_mode="Manual"
    ):
        """Append safely to the existing attendance worksheet."""
        import shutil
        from openpyxl import load_workbook

        student_id = str(student_id).strip().upper()
        student = student_manager.get_student(student_id)
        if not student:
            raise ValueError(f"Student ID {student_id} was not found.")

        allowed_ids = self._get_allowed_student_ids()
        if allowed_ids is not None and student_id not in allowed_ids:
            raise PermissionError(
                "You are not allowed to mark attendance for this student's class."
            )

        if str(student.get("Active", "YES")).strip().upper() not in ("YES", "TRUE", "1"):
            raise ValueError("This student is not active.")

        today = datetime.now().strftime("%Y-%m-%d")
        status = str(status).strip().title()

        if status not in ("Present", "Absent", "Late", "Leave"):
            raise ValueError("Invalid attendance status.")

        import json
        from datetime import datetime as dt

        try:
            checkin_dt = dt.strptime(
                checkin_time or dt.now().strftime("%I:%M %p"), "%I:%M %p"
            )
        except ValueError:
            raise ValueError("Enter check-in time like 09:15 AM or 02:30 PM.")

        time_value = checkin_dt.strftime("%H:%M:%S")
        try:
            late_hours = int(late_hours or 0)
            late_minutes = int(late_minutes or 0)
        except (TypeError, ValueError):
            raise ValueError("Late hours and minutes must be whole numbers.")

        if late_hours < 0 or late_minutes < 0 or late_minutes > 59:
            raise ValueError("Hours cannot be negative; minutes must be from 0 to 59.")

        total_late_minutes = 0
        shift_name = ""
        settings_path = PROJECT_ROOT / "data" / "attendance_shifts.json"
        settings = {}
        if settings_path.exists():
            settings = json.loads(settings_path.read_text(encoding="utf-8"))

        assigned_id = settings.get("student_shifts", {}).get(student_id)
        shift = next(
            (item for item in settings.get("shifts", [])
             if item.get("id") == assigned_id and item.get("enabled", True)),
            None
        )
        if shift:
            shift_name = str(shift.get("name", ""))

        if status in ("Present", "Late"):
            if late_mode == "Automatic":
                if not shift:
                    raise ValueError(
                        f"No enabled shift is assigned to {student_id}. "
                        "Assign a shift or select Manual mode."
                    )
                shift_start = dt.strptime(shift["start"], "%H:%M")
                checkin_total = checkin_dt.hour * 60 + checkin_dt.minute
                start_total = shift_start.hour * 60 + shift_start.minute
                total_late_minutes = max(0, checkin_total - start_total)
                if status == "Late" and total_late_minutes == 0:
                    raise ValueError("Check-in time is not later than shift start.")
            else:
                total_late_minutes = late_hours * 60 + late_minutes
                if status == "Late" and total_late_minutes == 0:
                    raise ValueError("Enter late hours/minutes for Late status.")

        remarks = ""
        if total_late_minutes:
            remarks = f"LATE BY {total_late_minutes} MINUTES"
            if shift_name:
                remarks += f"; SHIFT: {shift_name}"
            remarks += f"; CHECK-IN: {checkin_dt.strftime('%I:%M %p')}"

        current = pd.read_excel(EXCEL_FILE, sheet_name="02_Attendance")
        if "Student_ID" not in current.columns or "Date" not in current.columns:
            raise ValueError("Attendance worksheet is missing required columns.")

        dates = pd.to_datetime(current["Date"], errors="coerce").dt.strftime("%Y-%m-%d")
        ids = current["Student_ID"].astype(str).str.strip().str.upper()
        duplicate = current.index[(dates == today) & (ids == student_id)].tolist()

        if duplicate:
            if not (
                self.current_user
                and self.current_user.get("role") == "admin"
            ):
                raise PermissionError(
                    "Attendance already exists for this student today. "
                    "Only an Admin can update an existing attendance record."
                )

            if not messagebox.askyesno(
                "Attendance Already Exists",
                f"{student_id} already has attendance for {today}.\\n"
                "Do you want to update the existing record?",
                parent=self.root
            ):
                return
            self._persist_attendance_row(
                duplicate[0],
                {
                    "Status": status,
                    "Time": time_value,
                    "Verification": verification,
                    "Remarks": remarks or "Updated through Attendance Management"
                }
            )
            messagebox.showinfo("Updated", "Existing attendance record updated.", parent=self.root)
            self.load_data()
            return

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup = EXCEL_FILE.with_name(
            f"{EXCEL_FILE.stem}.attendance_backup_{timestamp}{EXCEL_FILE.suffix}"
        )
        temp = EXCEL_FILE.with_name(
            f"{EXCEL_FILE.stem}.attendance_tmp_{timestamp}{EXCEL_FILE.suffix}"
        )

        shutil.copy2(EXCEL_FILE, backup)
        workbook = None
        try:
            workbook = load_workbook(EXCEL_FILE)
            if "02_Attendance" not in workbook.sheetnames:
                raise KeyError("Attendance worksheet not found.")
            ws = workbook["02_Attendance"]

            headers = {
                str(ws.cell(1, col).value): col
                for col in range(1, ws.max_column + 1)
                if ws.cell(1, col).value is not None
            }
            if "Academic_Year" not in headers:
                new_col = ws.max_column + 1
                ws.cell(1, new_col).value = "Academic_Year"
                headers["Academic_Year"] = new_col

            record = {
                "Date": today,
                "Academic_Year": str(
                    student.get("Academic_Year")
                    or _get_selected_academic_year()
                ),
                "Student_ID": student_id,
                "Name": str(student.get("Name", "")),
                "Status": status,
                "Time": time_value,
                "Verification": verification,
                "Remarks": remarks
            }
            missing = [key for key in record if key not in headers]
            if missing:
                raise KeyError("Missing attendance columns: " + ", ".join(missing))

            new_row = [None] * ws.max_column
            for key, value in record.items():
                new_row[headers[key] - 1] = value
            ws.append(new_row)

            workbook.save(temp)
            workbook.close()
            workbook = None
            import os
            os.replace(temp, EXCEL_FILE)
        except Exception:
            if workbook is not None:
                workbook.close()
            if temp.exists():
                temp.unlink()
            raise

        self.load_data()
        messagebox.showinfo(
            "Attendance Saved",
            f"{student.get('Name', student_id)} marked {status}.\\n"
            f"Backup: {backup.name}",
            parent=self.root
        )

    def scan_qr_attendance(self):
        """Read a student's QR code using the available OpenCV camera."""
        try:
            import cv2
        except ImportError:
            messagebox.showerror("QR Scanner", "OpenCV is not installed.", parent=self.root)
            return

        camera = cv2.VideoCapture(0)
        if not camera.isOpened():
            camera.release()
            messagebox.showerror("Camera", "Could not open the camera.", parent=self.root)
            return

        detector = cv2.QRCodeDetector()
        decoded = ""
        try:
            while True:
                ok, frame = camera.read()
                if not ok:
                    break
                value, points, _ = detector.detectAndDecode(frame)
                if points is not None:
                    cv2.polylines(
                        frame, [points.astype("int32")],
                        True, (0, 255, 0), 2
                    )
                cv2.putText(
                    frame, "Show student QR code - press Q to cancel",
                    (15, 30), cv2.FONT_HERSHEY_SIMPLEX,
                    0.65, (0, 255, 255), 2
                )
                cv2.imshow("ClassIQ AI - QR Attendance", frame)
                if value:
                    decoded = value.strip()
                    break
                if cv2.waitKey(1) & 0xFF == ord("q"):
                    break
        finally:
            camera.release()
            cv2.destroyAllWindows()

        if not decoded:
            return

        if decoded.upper().startswith("CLASSIQ:"):
            decoded = decoded.split(":", 1)[1].strip()

        try:
            student = student_manager.get_student(decoded)
        except Exception as exc:
            messagebox.showerror("QR Error", str(exc), parent=self.root)
            return

        if not student:
            messagebox.showwarning(
                "Unknown QR Code",
                "QR code does not contain a recognised Student ID.",
                parent=self.root
            )
            return

        self.open_mark_attendance(decoded, verification="QR")

    def _get_allowed_student_ids(self):
        if self.current_user and self.current_user.get("role") == "admin":
            return None

        if not self.current_user or self.current_user.get("role") != "teacher":
            return set()

        from app.security.teacher_access import filter_students_for_user

        students = student_manager.load_students()
        assigned = filter_students_for_user(students, self.current_user)

        if "Student_ID" not in assigned.columns:
            return set()

        return {
            str(value).strip().upper()
            for value in assigned["Student_ID"].tolist()
            if str(value).strip()
        }

    def load_data(self):
        try:
            self.df = pd.read_excel(
                EXCEL_FILE,
                sheet_name="02_Attendance"
            )
            self.df = _filter_attendance_for_selected_year(self.df)

            if not (
                self.current_user
                and self.current_user.get("role") == "admin"
            ):
                allowed_ids = self._get_allowed_student_ids()

                if "Student_ID" in self.df.columns and allowed_ids:
                    self.df = self.df[
                        self.df["Student_ID"]
                        .astype(str)
                        .str.strip()
                        .str.upper()
                        .isin(allowed_ids)
                    ].copy()
                else:
                    self.df = self.df.iloc[0:0].copy()

            self._refresh_month_year_options()
            self.apply_filter()
        except Exception as e:
            messagebox.showerror(
                "Attendance Error",
                str(e),
                parent=self.root
            )

    def _parse_attendance_dates(self, values):
        """Parse ISO and day-first dates consistently without mixed-format warnings."""
        def parse_one(value):
            if pd.isna(value):
                return pd.NaT
            if isinstance(value, (pd.Timestamp, datetime)):
                return pd.to_datetime(value, errors="coerce")

            text = str(value).strip()
            if not text:
                return pd.NaT

            iso_like = (
                len(text) >= 10
                and text[:4].isdigit()
                and text[4] in "-/"
                and text[7] in "-/"
            )
            return pd.to_datetime(
                text, errors="coerce", dayfirst=not iso_like
            )

        return values.map(parse_one)

    def _refresh_month_year_options(self):
        """Populate year choices from actual attendance dates only."""
        years = set()

        if not self.df.empty and "Date" in self.df.columns:
            dates = self._parse_attendance_dates(self.df["Date"])
            years = {
                int(year) for year in dates.dt.year.dropna().tolist()
            }

        year_values = ("All Years",) + tuple(
            str(year) for year in sorted(years, reverse=True)
        )
        self.year_filter_box.configure(values=year_values)

        if self.year_filter_var.get() not in year_values:
            self.year_filter_var.set("All Years")

    def apply_filter(self):
        if self.df.empty:
            self._populate_table(self.df)
            return

        filtered = self.df.copy()

        # Apply the selected month to actual attendance dates.
        if "Date" in filtered.columns:
            record_dates = self._parse_attendance_dates(filtered["Date"])

            selected_month = self.month_filter_var.get()
            if selected_month != "All Months":
                month_number = datetime.strptime(
                    selected_month, "%B"
                ).month
                filtered = filtered[record_dates.dt.month.eq(month_number)]
                record_dates = record_dates.loc[filtered.index]

            # Apply an explicit calendar year when selected.
            selected_calendar_year = self.year_filter_var.get()
            if selected_calendar_year != "All Years":
                filtered = filtered[
                    record_dates.dt.year.eq(int(selected_calendar_year))
                ]

        if not self.all_years_var.get():
            # Use the academic year selected on the Dashboard.
            year_file = Path(__file__).resolve().parents[2] / "data" / "classiq_selected_academic_year.txt"
            try:
                selected_year = year_file.read_text(encoding="utf-8").strip()
                if selected_year and "Date" in filtered.columns:
                    dates = self._parse_attendance_dates(filtered["Date"])
                    filtered = filtered[dates.dt.year.eq(int(selected_year))]
            except (OSError, ValueError):
                pass

        search = self.search_var.get().strip().lower()
        if search:
            mask = (
                filtered.astype(str)
                .apply(
                    lambda row: row.str.lower().str.contains(
                        search, na=False, regex=False
                    ).any(),
                    axis=1
                )
            )

            # Also match dates entered as DD-MM-YYYY, DD/MM/YYYY or YYYY-MM-DD.
            if "Date" in filtered.columns:
                wanted_date = self._parse_attendance_dates(pd.Series([search])).iloc[0]
                if pd.notna(wanted_date):
                    record_dates = self._parse_attendance_dates(filtered["Date"])
                    mask = mask | record_dates.dt.normalize().eq(
                        wanted_date.normalize()
                    )

            filtered = filtered[mask]

        status = self.status_var.get().strip().upper()
        if status == "LATE":
            status_series = (
                filtered["Status"].fillna("").astype(str).str.upper()
                if "Status" in filtered.columns
                else pd.Series("", index=filtered.index)
            )
            remarks_series = (
                filtered["Remarks"].fillna("").astype(str).str.upper()
                if "Remarks" in filtered.columns
                else pd.Series("", index=filtered.index)
            )
            late_mask = (
                status_series.eq("LATE")
                | remarks_series.str.contains(
                    r"\bLATE\b|AFTER SHIFT END", regex=True, na=False
                )
            )
            filtered = filtered[late_mask]
        elif status != "ALL" and "Status" in filtered.columns:
            filtered = filtered[
                filtered["Status"]
                .astype(str)
                .str.upper()
                .eq(status)
            ]

        self.filtered_df = filtered.copy()
        self._populate_table(filtered)

    def _auto_size_attendance_columns(self):
        """Size columns from headings and displayed records, with sensible limits."""
        font = tkfont.Font(font="TkDefaultFont")
        heading_font = tkfont.Font(font=("Segoe UI", 9, "bold"))

        for column in self.tree["columns"]:
            heading = self.tree.heading(column).get("text", column)
            widest = heading_font.measure(str(heading))

            for item in self.tree.get_children(""):
                values = self.tree.item(item, "values")
                try:
                    index = self.tree["columns"].index(column)
                    value = values[index] if index < len(values) else ""
                except (ValueError, IndexError):
                    value = ""

                widest = max(widest, font.measure(str(value)))

            # Avoid tiny columns and prevent unusually long remarks from
            # making the entire table excessively wide.
            width = max(90, min(widest + 28, 360))
            self.tree.column(column, width=width, minwidth=75, stretch=True)

    def _update_late_warning(self, df):
        """Populate the separate late-attendance table for the current filtered view."""
        for item in self.late_tree.get_children():
            self.late_tree.delete(item)

        if df.empty:
            return

        for _, row in df.iterrows():
            status = str(row.get("Status", "")).strip().upper()
            remarks = str(row.get("Remarks", "")).strip()
            remarks_upper = remarks.upper()

            match = re.search(
                r"\bLATE\s+BY\s+(\d+)\s+MINUTES?\b",
                remarks_upper
            )
            is_late = (
                status == "LATE"
                or match is not None
                or "AFTER SHIFT END" in remarks_upper
            )
            if not is_late:
                continue

            if match:
                total_minutes = int(match.group(1))
                hours, minutes = divmod(total_minutes, 60)
                parts = []
                if hours:
                    parts.append(f"{hours} hr")
                if minutes or not parts:
                    parts.append(f"{minutes} min")
                duration = " ".join(parts)
            elif "AFTER SHIFT END" in remarks_upper:
                duration = "After shift end"
            else:
                duration = "Late"

            raw_date = row.get("Date", "")
            display_date = (
                raw_date.strftime("%Y-%m-%d")
                if hasattr(raw_date, "strftime")
                else str(raw_date).strip()
            )

            self.late_tree.insert(
                "",
                "end",
                values=(
                    display_date,
                    str(row.get("Student_ID", "")).strip(),
                    str(row.get("Name", "")).strip(),
                    f"{status} ? LATE" if status == "PRESENT" else status,
                    duration
                ),
                tags=("late_warning",)
            )

    def _populate_table(self, df):
        self._update_late_warning(df)

        for item in self.tree.get_children():
            self.tree.delete(item)

        # Colour-coded boundaries for daily, weekly, monthly and yearly groups.
        boundary_colours = {
            "day_start": "#D1FAE5",
            "day_end": "#A7F3D0",
            "week_start": "#DBEAFE",
            "week_end": "#BFDBFE",
            "month_start": "#FEF3C7",
            "month_end": "#FDE68A",
            "year_start": "#EDE9FE",
            "year_end": "#DDD6FE",
        }

        for tag, colour in boundary_colours.items():
            self.tree.tag_configure(tag, background=colour)

        # Sort a display-only copy. Original Excel rows and their indexes remain unchanged.
        display_df = df.copy()
        display_df["_history_date"] = pd.to_datetime(
            display_df["Date"], errors="coerce"
        )
        display_df["_history_order"] = range(len(display_df))
        display_df = display_df.sort_values(
            ["_history_date", "_history_order"],
            ascending=[True, True],
            na_position="last",
            kind="stable"
        )

        valid_dates = [
            value.date() if pd.notna(value) else None
            for value in display_df["_history_date"]
        ]

        date_keys = [
            value.isoformat() if value is not None else None
            for value in valid_dates
        ]
        week_keys = [
            (value.isocalendar().year, value.isocalendar().week)
            if value is not None else None
            for value in valid_dates
        ]
        month_keys = [
            (value.year, value.month) if value is not None else None
            for value in valid_dates
        ]
        year_keys = [
            value.year if value is not None else None
            for value in valid_dates
        ]

        records = list(display_df.iterrows())

        for position, (source_index, row) in enumerate(records):
            raw_date = row.get("Date", "")
            raw_time = row.get("Time", "")
            raw_remarks = row.get("Remarks", "")

            parsed_date = row.get("_history_date")
            if pd.notna(parsed_date):
                display_date = (
                    f"{parsed_date.day} {parsed_date.strftime('%b %Y')}"
                )
            else:
                display_date = str(raw_date)

            time_text = str(raw_time).strip()
            if time_text and time_text.lower() != "nan":
                parsed_time = pd.to_datetime(time_text, errors="coerce")
                display_time = (
                    parsed_time.strftime("%I:%M %p").lstrip("0")
                    if pd.notna(parsed_time) else time_text
                )
            else:
                display_time = ""

            if pd.isna(raw_remarks) or str(raw_remarks).strip().lower() == "nan":
                display_remarks = ""
            else:
                display_remarks = str(raw_remarks)

            def format_late_remark(match):
                total_minutes = int(match.group(1))
                hours, minutes = divmod(total_minutes, 60)
                parts = []
                if hours:
                    parts.append(f"{hours} hr")
                if minutes or not parts:
                    parts.append(f"{minutes} min")
                return "LATE: " + " ".join(parts)

            display_remarks = re.sub(
                r"\bLATE\s+BY\s+(\d+)\s+MINUTES?\b",
                format_late_remark,
                display_remarks,
                flags=re.IGNORECASE
            )

            status_value = str(row.get("Status", "")).strip().upper()
            remarks_value = str(raw_remarks).strip().upper()
            if remarks_value == "NAN":
                remarks_value = ""

            if "ABSENT" in status_value:
                status_tag = "status_absent"
            elif "LEAVE" in status_value:
                status_tag = "status_leave"
            elif "EARLY" in status_value or "EARLY ARRIVAL" in remarks_value:
                status_tag = "status_early"
            elif "PRESENT" in status_value:
                status_tag = "status_present"
            elif (
                "LATE" in status_value
                or "LATE BY" in remarks_value
                or "AFTER SHIFT END" in remarks_value
            ):
                status_tag = "status_late"
            else:
                status_tag = ""

            tags = [status_tag] if status_tag else []

            previous = position - 1
            following = position + 1

            # Daily boundaries
            if date_keys[position] is not None:
                if previous < 0 or date_keys[previous] != date_keys[position]:
                    tags.append("day_start")
                if following >= len(records) or date_keys[following] != date_keys[position]:
                    tags.append("day_end")

                # Weekly boundaries
                if previous < 0 or week_keys[previous] != week_keys[position]:
                    tags.append("week_start")
                if following >= len(records) or week_keys[following] != week_keys[position]:
                    tags.append("week_end")

                # Monthly boundaries
                if previous < 0 or month_keys[previous] != month_keys[position]:
                    tags.append("month_start")
                if following >= len(records) or month_keys[following] != month_keys[position]:
                    tags.append("month_end")

                # Yearly boundaries
                if previous < 0 or year_keys[previous] != year_keys[position]:
                    tags.append("year_start")
                if following >= len(records) or year_keys[following] != year_keys[position]:
                    tags.append("year_end")

            self.tree.insert(
                "",
                "end",
                iid=str(source_index),
                tags=tuple(tags),
                values=(
                    display_date,
                    row.get("Student_ID", ""),
                    row.get("Name", ""),
                    row.get("Status", ""),
                    display_time,
                    row.get("Verification", ""),
                    display_remarks
                )
            )

        self._auto_size_attendance_columns()


    def _resize_table(self, event=None):
        """Synchronize the attendance page layout after window resizing.

        The Treeview's requested height is a minimum, not a row limit.
        Its grid expands with the table frame; scrollbars expose all records.
        """
        if event is not None and event.widget is not self.root:
            return

        try:
            if not self.root.winfo_exists() or not self.tree.winfo_exists():
                return

            sync_geometry = getattr(
                self, "_sync_attendance_page_geometry", None
            )
            if callable(sync_geometry):
                sync_geometry()

            self.tree.update_idletasks()
        except (tk.TclError, AttributeError):
            pass

    def _persist_attendance_row(self, row_index, values, delete=False):
        if not (self.current_user and self.current_user.get("role") == "admin"):
            raise PermissionError("Only Admin can edit or delete attendance records.")

        """Update or delete one worksheet row while preserving other sheets."""
        import shutil
        from openpyxl import load_workbook

        if not EXCEL_FILE.is_file():
            raise FileNotFoundError(f"Workbook not found: {EXCEL_FILE}")

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup_path = EXCEL_FILE.with_name(
            f"{EXCEL_FILE.stem}.attendance_backup_{timestamp}{EXCEL_FILE.suffix}"
        )
        temp_path = EXCEL_FILE.with_name(
            f"{EXCEL_FILE.stem}.attendance_tmp_{timestamp}{EXCEL_FILE.suffix}"
        )

        shutil.copy2(EXCEL_FILE, backup_path)
        workbook = None
        try:
            workbook = load_workbook(EXCEL_FILE)
            if "02_Attendance" not in workbook.sheetnames:
                raise KeyError("Worksheet '02_Attendance' was not found.")

            worksheet = workbook["02_Attendance"]
            worksheet_row = int(row_index) + 2
            if worksheet_row < 2 or worksheet_row > worksheet.max_row:
                raise IndexError("The selected attendance row no longer exists.")

            headers = {
                str(worksheet.cell(row=1, column=col).value): col
                for col in range(1, worksheet.max_column + 1)
                if worksheet.cell(row=1, column=col).value is not None
            }

            if delete:
                worksheet.delete_rows(worksheet_row, 1)
            else:
                for column, value in values.items():
                    if column not in headers:
                        raise KeyError(f"Attendance column not found: {column}")
                    cell = worksheet.cell(
                        row=worksheet_row,
                        column=headers[column]
                    )
                    cell.value = None if value is None else value

            workbook.save(temp_path)
            workbook.close()
            workbook = None
            # Replace only after the temporary workbook saves successfully.
            import os
            os.replace(temp_path, EXCEL_FILE)
            return backup_path
        except Exception:
            if workbook is not None:
                workbook.close()
            if temp_path.exists():
                temp_path.unlink()
            raise

    def edit_selected(self):
        if not (self.current_user and self.current_user.get("role") == "admin"):
            messagebox.showwarning("Access Denied", "Only Admin can edit attendance records.", parent=self.root)
            return

        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo(
                "Select Attendance",
                "Please select an attendance record to edit.",
                parent=self.root
            )
            return

        try:
            row_index = int(selection[0])
            row = self.df.loc[row_index]
        except (ValueError, KeyError, TypeError):
            messagebox.showerror(
                "Selection Error",
                "The selected record could not be matched to the source data. Refresh and try again.",
                parent=self.root
            )
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("Edit Attendance Record")
        dialog.configure(bg="#F8FAFC")
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.resizable(True, False)

        fields = list(self.df.columns)
        variables = {}
        for row_num, column in enumerate(fields):
            tk.Label(
                dialog,
                text=str(column),
                bg="#F8FAFC",
                fg="#334155",
                font=("Segoe UI", 9, "bold")
            ).grid(row=row_num, column=0, padx=12, pady=6, sticky="w")

            value = row[column]
            if pd.isna(value):
                value = ""
            variable = tk.StringVar(value=str(value))
            variables[column] = variable

            if column == "Status":
                widget = ttk.Combobox(
                    dialog,
                    textvariable=variable,
                    values=("PRESENT", "ABSENT", "LATE", "LEAVE"),
                    state="readonly",
                    width=32
                )
            else:
                widget = ttk.Entry(dialog, textvariable=variable, width=36)

            widget.grid(row=row_num, column=1, padx=12, pady=6, sticky="ew")

        def save_edit():
            updated = {column: variable.get().strip()
                       for column, variable in variables.items()}

            if "Student_ID" in updated and not updated["Student_ID"]:
                messagebox.showwarning(
                    "Missing Student ID",
                    "Student ID cannot be empty.",
                    parent=dialog
                )
                return
            if "Date" in updated and not updated["Date"]:
                messagebox.showwarning(
                    "Missing Date",
                    "Attendance date cannot be empty.",
                    parent=dialog
                )
                return

            if not messagebox.askyesno(
                "Confirm Edit",
                "Save these attendance changes to the Excel workbook?",
                parent=dialog
            ):
                return

            try:
                backup_path = self._persist_attendance_row(
                    row_index, updated, delete=False
                )
                dialog.grab_release()
                dialog.destroy()
                self.load_data()
                messagebox.showinfo(
                    "Attendance Saved",
                    f"Changes saved successfully.\nSafety backup:\n{backup_path.name}",
                    parent=self.root
                )
            except Exception as exc:
                messagebox.showerror(
                    "Save Failed",
                    f"Attendance was not confirmed as saved.\n{exc}",
                    parent=dialog
                )

        buttons = tk.Frame(dialog, bg="#F8FAFC")
        buttons.grid(
            row=len(fields), column=0, columnspan=2,
            padx=12, pady=12, sticky="e"
        )
        tk.Button(
            buttons, text="Save Changes", command=save_edit,
            bg="#047857", fg="white", relief="flat", padx=14, pady=6
        ).pack(side="left", padx=5)
        tk.Button(
            buttons, text="Cancel", command=dialog.destroy,
            relief="flat", padx=14, pady=6
        ).pack(side="left", padx=5)

        dialog.columnconfigure(1, weight=1)
        dialog.update_idletasks()
        dialog.minsize(440, min(200 + len(fields) * 35, 600))

    def delete_selected(self):
        if not (self.current_user and self.current_user.get("role") == "admin"):
            messagebox.showwarning("Access Denied", "Only Admin can delete attendance records.", parent=self.root)
            return

        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo(
                "Select Attendance",
                "Please select one attendance record to delete.",
                parent=self.root
            )
            return

        try:
            row_index = int(selection[0])
            row = self.df.loc[row_index]
        except (ValueError, KeyError, TypeError):
            messagebox.showerror(
                "Selection Error",
                "The selected record could not be matched to the source data. Refresh and try again.",
                parent=self.root
            )
            return

        student_id = str(row.get("Student_ID", ""))
        record_date = str(row.get("Date", ""))
        if not messagebox.askyesno(
            "Confirm Delete",
            f"Delete this single attendance record?\n\nStudent ID: {student_id}\nDate: {record_date}\n\nA safety backup will be created first.",
            icon="warning",
            parent=self.root
        ):
            return

        try:
            backup_path = self._persist_attendance_row(
                row_index, {}, delete=True
            )
            self.load_data()
            messagebox.showinfo(
                "Attendance Deleted",
                f"Selected record deleted.\nSafety backup:\n{backup_path.name}",
                parent=self.root
            )
        except Exception as exc:
            messagebox.showerror(
                "Delete Failed",
                f"The selected record could not be confirmed as deleted.\n{exc}",
                parent=self.root
            )

    def export_pdf(self):
        df = getattr(self, "filtered_df", self.df).copy()
        if df.empty:
            messagebox.showinfo(
                "No Records",
                "There are no attendance records to export.",
                parent=self.root
            )
            return

        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export Attendance Records",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="ClassIQ_Attendance_Report.pdf"
        )
        if not output_path:
            return

        try:
            from reportlab.lib import colors
            from reportlab.lib.enums import TA_CENTER
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.lib.units import mm
            from reportlab.platypus import (
                SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
            )
            from xml.sax.saxutils import escape

            page_size = landscape(A4)
            document = SimpleDocTemplate(
                output_path,
                pagesize=page_size,
                rightMargin=10 * mm,
                leftMargin=10 * mm,
                topMargin=10 * mm,
                bottomMargin=10 * mm
            )
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                "ClassIQTitle",
                parent=styles["Title"],
                alignment=TA_CENTER,
                fontName="Helvetica-Bold",
                fontSize=16,
                spaceAfter=5
            )
            cell_style = ParagraphStyle(
                "ClassIQCell",
                parent=styles["BodyText"],
                fontName="Helvetica",
                fontSize=7,
                leading=9,
                wordWrap="CJK"
            )

            headers = [str(c) for c in df.columns]
            data = [[Paragraph(escape(h), cell_style) for h in headers]]
            for row in df.fillna("").itertuples(index=False, name=None):
                data.append([
                    Paragraph(escape(str(value)), cell_style)
                    for value in row
                ])

            available_width = page_size[0] - 20 * mm
            col_width = available_width / max(1, len(headers))
            table = Table(
                data,
                colWidths=[col_width] * len(headers),
                repeatRows=1,
                hAlign="LEFT"
            )
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white, colors.HexColor("#F1F5F9")
                ]),
            ]))

            story = [
                Paragraph("ClassIQ AI ? Attendance Report", title_style),
                Paragraph(
                    "Records exported: " + str(len(df)),
                    styles["Normal"]
                ),
                Spacer(1, 4 * mm),
                table
            ]
            document.build(story)
            messagebox.showinfo(
                "PDF Export Complete",
                f"Attendance report saved to:\n{output_path}",
                parent=self.root
            )
        except Exception as exc:
            messagebox.showerror(
                "PDF Export Error",
                str(exc),
                parent=self.root
            )

    def _show_monthly_summary(self):
        import re

        student_id = self.summary_student_var.get().strip()
        if not student_id:
            messagebox.showwarning("Student ID Required", "Please enter a Student ID.")
            return

        try:
            month = int(self.summary_month_var.get())
            year = int(self.summary_year_var.get())
            if month < 1 or month > 12 or year < 1900 or year > 9999:
                raise ValueError
        except (TypeError, ValueError):
            messagebox.showwarning("Invalid Period", "Please select a valid month and year.")
            return

        try:
            if not EXCEL_FILE.exists():
                messagebox.showerror("Workbook Missing", f"Attendance workbook not found:\n{EXCEL_FILE}")
                return

            df = pd.read_excel(EXCEL_FILE, sheet_name="02_Attendance")
            df = _filter_attendance_for_selected_year(df)
        except Exception as exc:
            messagebox.showerror("Summary Error", f"Could not read attendance records:\n{exc}")
            return

        result = {
            "present": 0,
            "late": 0,
            "early": 0,
            "absent": 0,
            "leave": 0,
            "late_minutes": 0
        }

        required = {"Date", "Student_ID"}
        if not required.issubset(df.columns):
            messagebox.showerror(
                "Invalid Attendance Sheet",
                "The attendance sheet is missing Date or Student_ID."
            )
            return

        dates = pd.to_datetime(df["Date"], errors="coerce")
        ids = df["Student_ID"].astype(str).str.strip().str.upper()
        mask = (
            ids.eq(student_id.upper())
            & dates.dt.year.eq(year)
            & dates.dt.month.eq(month)
        )
        records = df.loc[mask]

        for _, row in records.iterrows():
            status = str(row.get("Status", "")).strip().upper()
            remarks = str(row.get("Remarks", "")).strip().upper()

            if status == "PRESENT":
                result["present"] += 1
            elif status == "ABSENT":
                result["absent"] += 1
            elif status in ("LEAVE", "ON LEAVE"):
                result["leave"] += 1

            if "LATE BY" in remarks or "AFTER SHIFT END" in remarks:
                result["late"] += 1
                match = re.search(r"LATE\s+BY\s+(\d+)\s+MINUTES?", remarks)
                if match:
                    result["late_minutes"] += int(match.group(1))

            if "EARLY ARRIVAL" in remarks:
                result["early"] += 1

        late_hours, late_remainder = divmod(result["late_minutes"], 60)
        late_parts = []
        if late_hours:
            late_parts.append(
                f"{late_hours} hour" + ("s" if late_hours != 1 else "")
            )
        if late_remainder or not late_parts:
            late_parts.append(
                f"{late_remainder} minute"
                + ("s" if late_remainder != 1 else "")
            )
        late_duration = " ".join(late_parts)

        self.summary_result_var.set(
            f"Student: {student_id}  |  "
            f"Recorded entries: {len(records)}  |  "
            f"Present: {result['present']}  |  "
            f"Late: {result['late']}  |  "
            f"Early arrival: {result['early']}  |  "
            f"Absent: {result['absent']}  |  "
            f"Leave: {result['leave']}  |  "
            f"Total late time: {late_duration} "
            f"({result['late_minutes']} minutes)"
        )

    def start_camera(self):
        try:
            camera_file = PROJECT_ROOT / "attendance_camera.py"

            if not camera_file.exists():
                raise FileNotFoundError(
                    f"Attendance camera not found:\n{camera_file}"
                )

            subprocess.Popen(
                [sys.executable, str(camera_file)],
                cwd=str(PROJECT_ROOT)
            )

        except Exception as e:
            messagebox.showerror(
                "Attendance Camera Error",
                str(e),
                parent=self.root
            )

    def back_to_dashboard(self):
        if self.standalone:
            self.root.destroy()
            return

        self.root.destroy()

        try:
            self.parent.deiconify()
            self.parent.lift()
            self.parent.focus_force()
        except Exception:
            pass


def open_attendance_management(parent=None):
    window = AttendanceManagement(parent)
    return window.root


if __name__ == "__main__":
    app = AttendanceManagement()
    app.root.mainloop()




