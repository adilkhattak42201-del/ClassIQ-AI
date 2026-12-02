import tkinter as tk
from tkinter import ttk, messagebox
from datetime import date

import student_manager

from app.security.teacher_profiles import (
    create_teacher_profile,
    list_teacher_profiles,
    update_teacher_profile_record,
    delete_teacher_profile,
)

from app.security.teacher_records import (
    add_teacher_attendance,
    list_teacher_attendance,
    update_teacher_attendance,
)

from app.ui.teacher_profile import open_teacher_profile


# TEACHER_FIXES_APPLIED
def _normalize_joining_date(text):
    """Return (YYYY-MM-DD text, True), or (original, False) if it is not a date."""
    from datetime import datetime
    text = str(text or "").strip()
    if not text:
        return "", True
    for pattern in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, pattern).strftime("%Y-%m-%d"), True
        except ValueError:
            continue
    return text, False


class TeacherManagement:
    BG = "#0B1220"
    PANEL = "#142238"
    TEXT = "#F8FAFC"
    MUTED = "#A8B7CC"
    CYAN = "#38BDF8"
    BLUE = "#3B82F6"

    def __init__(self, parent, current_user):
        self.current_user = current_user

        if not current_user or current_user.get("role") != "admin":
            messagebox.showerror(
                "Access Denied",
                "Only an Admin can access Teacher Management.",
                parent=parent
            )
            return

        self.window = tk.Toplevel(parent)
        self.window.title("ClassIQ AI - Teacher Management")
        self.window.geometry("1050x680")
        self.window.minsize(850, 580)
        self.window.configure(bg=self.BG)

        self._build_ui()
        self.refresh_teachers()
        self.window.after_idle(
            lambda: self.window.state("zoomed")
            if self.window.winfo_exists() else None
        )

    def _build_ui(self):
        header = tk.Frame(self.window, bg=self.BG)
        header.pack(fill="x", padx=25, pady=(20, 12))

        tk.Label(
            header,
            text="TEACHER MANAGEMENT",
            bg=self.BG,
            fg=self.CYAN,
            font=("Segoe UI", 21, "bold")
        ).pack(anchor="w")

        tk.Label(
            header,
            text=f"Administrator: {self.current_user.get('full_name', 'Admin')}",
            bg=self.BG,
            fg=self.MUTED,
            font=("Segoe UI", 10)
        ).pack(anchor="w", pady=(4, 0))

        # Scrollable content area (header remains fixed)
        scroll_container = tk.Frame(self.window, bg=self.BG)
        scroll_container.pack(fill="both", expand=True, padx=25, pady=10)

        content_canvas = tk.Canvas(
            scroll_container,
            bg=self.BG,
            highlightthickness=0,
            borderwidth=0
        )
        content_scrollbar = ttk.Scrollbar(
            scroll_container,
            orient="vertical",
            command=content_canvas.yview
        )
        content_canvas.configure(yscrollcommand=content_scrollbar.set)

        content_scrollbar.pack(side="right", fill="y")
        content_canvas.pack(side="left", fill="both", expand=True)

        body = tk.Frame(content_canvas, bg=self.BG)
        body_window = content_canvas.create_window(
            (0, 0),
            window=body,
            anchor="nw"
        )

        body.bind(
            "<Configure>",
            lambda event: content_canvas.configure(
                scrollregion=content_canvas.bbox("all")
            )
        )
        content_canvas.bind(
            "<Configure>",
            lambda event: content_canvas.itemconfigure(
                body_window,
                width=event.width
            )
        )

        def _mousewheel_scroll(event):
            widget = self.window.winfo_containing(event.x_root, event.y_root)

            if widget == self.table if hasattr(self, "table") else False:
                self.table.yview_scroll(
                    int(-1 * (event.delta / 120)),
                    "units"
                )
            elif event.delta:
                content_canvas.yview_scroll(
                    int(-1 * (event.delta / 120)),
                    "units"
                )

            return "break"

        self.window.bind("<MouseWheel>", _mousewheel_scroll)
        self.window.bind(
            "<Button-4>",
            lambda event: content_canvas.yview_scroll(-1, "units")
        )
        self.window.bind(
            "<Button-5>",
            lambda event: content_canvas.yview_scroll(1, "units")
        )

        overview = tk.Frame(body, bg=self.BG)
        overview.pack(fill="x", pady=(0, 12))

        self.overview_cards = {}
        for key, title, accent in (
            ("total", "TOTAL TEACHERS", "#2563EB"),
            ("subjects", "SUBJECTS COVERED", "#0891B2"),
            ("classes", "CLASS GROUPS COVERED", "#7C3AED"),
            ("unassigned", "NOT ASSIGNED", "#B45309"),
            # TEACHER_POLISH_APPLIED
        ):
            card = tk.Frame(
                overview, bg=self.PANEL,
                highlightthickness=1, highlightbackground="#29415F"
            )
            card.pack(side="left", fill="both", expand=True, padx=(0, 8))
            tk.Frame(card, bg=accent, height=4).pack(fill="x")
            tk.Label(
                card, text=title, bg=self.PANEL, fg=self.MUTED,
                font=("Segoe UI", 8, "bold")
            ).pack(anchor="w", padx=12, pady=(9, 2))
            value = tk.Label(
                card, text="0", bg=self.PANEL, fg=self.TEXT,
                font=("Segoe UI", 21, "bold")
            )
            value.pack(anchor="w", padx=12, pady=(0, 9))
            self.overview_cards[key] = value

        chart_panel = tk.Frame(
            overview, bg=self.PANEL,
            highlightthickness=1, highlightbackground="#29415F"
        )
        chart_panel.pack(side="left", fill="both", expand=True)
        tk.Label(
            chart_panel, text="SUBJECT-WISE TEACHER DISTRIBUTION",
            bg=self.PANEL, fg=self.CYAN,
            font=("Segoe UI", 8, "bold")
        ).pack(anchor="w", padx=10, pady=(8, 2))
        self.subject_chart = tk.Canvas(
            chart_panel, height=75, bg=self.PANEL,
            highlightthickness=0
        )
        self.subject_chart.pack(fill="x", padx=8, pady=(0, 5))

        self.form_expanded = True
        self.form_toggle = tk.Button(
            body,
            text="\u25B2 HIDE CREATE FORM",
            command=self.toggle_create_form,
            bg="#334155",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=6
        )
        self.form_toggle.pack(anchor="w", pady=(0, 6))

        form = tk.LabelFrame(
            body,
            text=" Create Teacher Profile ",
            bg=self.PANEL,
            fg=self.CYAN,
            font=("Segoe UI", 11, "bold"),
            padx=15,
            pady=12
        )
        form.pack(fill="x", pady=(0, 10))
        self.form = form

        self.fields = {}
        self.editing_teacher_id = None

        field_specs = (
            ("teacher_id", "Teacher ID"),
            ("full_name", "Full Name"),
            ("phone", "Phone Number"),
            ("designation", "Designation"),
            ("joining_date", "Joining Date (YYYY-MM-DD)"),
        )

        for index, (key, label) in enumerate(field_specs):
            column = index % 3
            row = (index // 3) * 2

            tk.Label(
                form,
                text=label,
                bg=self.PANEL,
                fg=self.MUTED,
                font=("Segoe UI", 9, "bold")
            ).grid(row=row, column=column, sticky="w",
                   padx=7, pady=(5, 3))

            entry = tk.Entry(
                form,
                font=("Segoe UI", 10),
                bg="#172D49",
                fg=self.TEXT,
                insertbackground="white",
                relief="flat"
            )
            entry.grid(
                row=row + 1, column=column,
                sticky="ew", padx=7, pady=(0, 8), ipady=8
            )
            self.fields[key] = entry

        subject_frame = tk.LabelFrame(
            form,
            text=" Enter Subject(s) - comma separated ",
            bg=self.PANEL,
            fg=self.CYAN,
            font=("Segoe UI", 9, "bold"),
            padx=8,
            pady=6
        )
        subject_frame.grid(
            row=5, column=0, columnspan=3,
            sticky="ew", padx=7, pady=6
        )

        self.subject_entry = tk.Entry(
            subject_frame,
            font=("Segoe UI", 10),
            bg="#172D49",
            fg=self.TEXT,
            insertbackground="white",
            relief="flat"
        )
        self.subject_entry.pack(fill="x", padx=5, pady=5, ipady=7)

        for column in range(3):
            form.grid_columnconfigure(column, weight=1)

        class_frame = tk.LabelFrame(
            form,
            text=" Assign Batch / Section (select multiple) ",
            bg=self.PANEL,
            fg=self.CYAN,
            font=("Segoe UI", 9, "bold"),
            padx=8,
            pady=6
        )
        class_frame.grid(
            row=6, column=0, columnspan=3,
            sticky="ew", padx=7, pady=6
        )

        self.class_listbox = tk.Listbox(
            class_frame,
            selectmode=tk.MULTIPLE,
            height=4,
            exportselection=False,
            bg="#172D49",
            fg=self.TEXT,
            selectbackground=self.BLUE,
            selectforeground="white",
            relief="flat",
            font=("Segoe UI", 9)
        )
        self.class_listbox.pack(side="left", fill="both", expand=True)

        class_scroll = ttk.Scrollbar(
            class_frame,
            orient="vertical",
            command=self.class_listbox.yview
        )
        class_scroll.pack(side="right", fill="y")
        self.class_listbox.configure(yscrollcommand=class_scroll.set)

        self.class_options = []
        try:
            students = student_manager.load_students()
            required = {"Batch", "Section"}
            if required.issubset(students.columns):
                groups = students[["Batch", "Section"]].dropna().drop_duplicates()
                for _, item in groups.sort_values(
                    ["Batch", "Section"]
                ).iterrows():
                    assignment = {
                        "Batch": str(item["Batch"]).strip(),
                        "Section": str(item["Section"]).strip()
                    }
                    if all(assignment.values()):
                        label = (
                            f'{assignment["Batch"]} | '
                            f'{assignment["Section"]}'
                        )
                        self.class_options.append(assignment)
                        self.class_listbox.insert("end", label)

            if not self.class_options:
                self.class_listbox.insert("end", "No class groups found in student records.")
        except Exception as error:
            self.class_listbox.insert("end", "Could not load class groups.")
            print(f"Teacher class assignment load error: {error}")

        self.create_button = tk.Button(
            form,
            text="CREATE TEACHER",
            command=self.create_teacher,
            bg=self.BLUE,
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=18,
            pady=9
        )
        self.create_button.grid(
            row=7, column=0, sticky="w", padx=7, pady=8
        )

        actions = tk.Frame(body, bg=self.BG)
        actions.pack(fill="x", pady=(0, 10))

        action_row1 = tk.Frame(actions, bg=self.BG)
        action_row1.pack(fill="x", pady=2)

        self.actions = actions
        action_row2 = tk.Frame(actions, bg=self.BG)
        action_row2.pack(fill="x", pady=2)

        self.toolbar_create_button = tk.Button(
            action_row1,
            text="CREATE TEACHER",
            command=self.create_teacher,
            bg="#15803D",
            fg="white",
            activebackground="#166534",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8
        )
        self.toolbar_create_button.pack(side="left", padx=(0, 7))

        self.edit_button = tk.Button(
            action_row1,
            text="EDIT SELECTED",
            command=self.edit_selected_teacher,
            bg="#2563EB",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8
        )
        self.edit_button.pack(side="left", padx=(0, 7))

        self.save_button = tk.Button(
            action_row1,
            text="SAVE CHANGES",
            command=self.save_teacher_changes,
            bg="#15803D",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8,
            state="disabled"
        )
        self.save_button.pack(side="left", padx=7)

        self.cancel_button = tk.Button(
            action_row1,
            text="CANCEL EDIT",
            command=self.cancel_edit,
            bg="#475569",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8,
            state="disabled"
        )
        self.cancel_button.pack(side="left", padx=7)

        tk.Button(
            action_row2,
            text="TEACHER 360",
            command=self.open_selected_teacher_360,
            bg="#7C3AED",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8
        ).pack(side="left", padx=7)

        tk.Button(
            action_row2,
            text="EXPORT TEACHER PDF",
            command=self.export_selected_teacher_pdf,
            bg="#0F766E",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8
        ).pack(side="left", padx=7)

        tk.Button(
            action_row2,
            text="MARK INACTIVE",
            command=self.delete_selected_teacher,
            bg="#B45309",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8
        ).pack(side="left", padx=7)

        tk.Button(
            action_row2,
            text="TEACHERS ATTENDANCE TODAY",
            command=self.open_teachers_attendance_today,
            bg="#0F766E",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8
        ).pack(side="left", padx=7)

        tk.Button(
            action_row2,
            text="REFRESH LIST",
            command=self.refresh_teachers,
            bg="#0E7490",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8
        ).pack(side="left", padx=7)


        search_frame = tk.Frame(body, bg=self.BG)
        search_frame.pack(fill="x", pady=(0, 7))

        tk.Label(
            search_frame,
            text="SEARCH TEACHERS:",
            bg=self.BG,
            fg=self.CYAN,
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 10))

        self.search_var = tk.StringVar()
        self.search_entry = tk.Entry(
            search_frame,
            textvariable=self.search_var,
            font=("Segoe UI", 10),
            bg="#172D49",
            fg=self.TEXT,
            insertbackground="white",
            relief="flat"
        )
        self.search_entry.pack(side="left", fill="x", expand=True, ipady=7)
        self.search_entry.bind(
            "<KeyRelease>", lambda event: self.search_teachers()
        )

        tk.Button(
            search_frame,
            text="CLEAR",
            command=lambda: self.search_var.set("") or self.search_teachers(),
            bg="#475569",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6
        ).pack(side="left", padx=(8, 0))

        table_frame = tk.LabelFrame(
            body,
            text=" Registered Teachers ",
            bg=self.PANEL,
            fg=self.CYAN,
            font=("Segoe UI", 11, "bold"),
            padx=12,
            pady=12
        )
        table_frame.pack(fill="both", expand=True)

        columns = ("teacher_id", "full_name", "designation", "subjects", "assigned_classes")

        style = ttk.Style(self.window)
        style.theme_use("clam")
        style.configure(
            "ClassIQ.Treeview",
            background="#111F33",
            foreground="#E5EDF7",
            fieldbackground="#111F33",
            rowheight=36,
            borderwidth=0,
            font=("Segoe UI", 10)
        )
        style.configure(
            "ClassIQ.Treeview.Heading",
            background="#1E3A5F",
            foreground="#F8FAFC",
            relief="flat",
            borderwidth=0,
            font=("Segoe UI", 10, "bold"),
            padding=(10, 11)
        )
        style.map(
            "ClassIQ.Treeview",
            background=[("selected", "#2563EB")],
            foreground=[("selected", "#FFFFFF")]
        )
        style.map(
            "ClassIQ.Treeview.Heading",
            background=[("active", "#2563EB")]
        )
        style.configure(
            "Vertical.TScrollbar",
            background="#29415F",
            troughcolor="#0B1220",
            bordercolor="#0B1220",
            arrowcolor="#E2E8F0"
        )
        style.configure(
            "Horizontal.TScrollbar",
            background="#29415F",
            troughcolor="#0B1220",
            bordercolor="#0B1220",
            arrowcolor="#E2E8F0"
        )

        self.table = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="browse",
            style="ClassIQ.Treeview",
            takefocus=True
        )
        self.table.bind(
            "<ButtonRelease-1>",
            self._select_teacher_row,
            add="+"
        )

        headings = {
            "teacher_id": "Teacher ID",
            "full_name": "Full Name",
            "designation": "Designation",
            "subjects": "Subjects",
            "assigned_classes": "Assigned Classes"
        }

        widths = {
            "teacher_id": 120,
            "full_name": 190,
            "designation": 150,
            "subjects": 200,
            "assigned_classes": 320
        }

        for column in columns:
            self.table.heading(column, text=headings[column])
            self.table.column(
                column,
                width=widths[column],
                minwidth=90,
                anchor="w"
            )

        scrollbar = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.table.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            table_frame,
            orient="horizontal",
            command=self.table.xview
        )
        self.table.configure(
            yscrollcommand=scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        self.table.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        horizontal_scrollbar.pack(side="bottom", fill="x")

    def update_teacher_overview(self, teachers):
        total = len(teachers)
        self.overview_cards["total"].config(text=str(total))

        subject_names = {
            str(subject).strip().casefold()
            for teacher in teachers
            for subject in teacher.get("subjects", [])
            if str(subject).strip()
        }
        class_pairs = {
            (
                str(item.get("Batch", "")).strip().casefold(),
                str(item.get("Section", "")).strip().casefold()
            )
            for teacher in teachers
            for item in teacher.get("assigned_classes", [])
            if isinstance(item, dict) and (item.get("Batch") or item.get("Section"))
        }
        not_assigned = sum(
            1 for teacher in teachers if not teacher.get("assigned_classes")
        )
        self.overview_cards["subjects"].config(text=str(len(subject_names)))
        self.overview_cards["classes"].config(text=str(len(class_pairs)))
        self.overview_cards["unassigned"].config(
            text=str(not_assigned),
            fg="#FBBF24" if not_assigned else self.TEXT
        )

        subject_counts = {}
        for teacher in teachers:
            for subject in teacher.get("subjects", []):
                subject = str(subject).strip()
                if subject:
                    subject_counts[subject] = subject_counts.get(subject, 0) + 1

        canvas = self.subject_chart
        canvas.delete("all")
        canvas.update_idletasks()
        width = max(canvas.winfo_width(), 250)

        if not subject_counts:
            canvas.create_text(
                8, 35, anchor="w",
                text="No subject records available yet.",
                fill=self.MUTED, font=("Segoe UI", 9)
            )
            return

        subjects = sorted(
            subject_counts.items(),
            key=lambda item: (-item[1], item[0])
        )[:4]
        max_count = max(count for _, count in subjects)
        bar_start = min(145, int(width * 0.38))
        bar_width = max(35, width - bar_start - 42)

        for index, (subject, count) in enumerate(subjects):
            y = 8 + index * 17
            label = subject if len(subject) <= 17 else subject[:16] + "..."
            canvas.create_text(
                4, y + 5, anchor="w", text=label,
                fill=self.TEXT, font=("Segoe UI", 8)
            )
            canvas.create_rectangle(
                bar_start, y, bar_start + bar_width, y + 9,
                fill="#243B57", outline=""
            )
            canvas.create_rectangle(
                bar_start, y,
                bar_start + bar_width * count / max_count, y + 9,
                fill=self.BLUE, outline=""
            )
            canvas.create_text(
                width - 5, y + 5, anchor="e", text=str(count),
                fill=self.CYAN, font=("Segoe UI", 8, "bold")
            )

    def refresh_teachers(self):
        try:
            teachers = list_teacher_profiles(
                self.current_user["teacher_id"],
                student_manager.get_selected_academic_year()
            )
        except Exception as error:
            messagebox.showerror(
                "Teacher Management",
                str(error),
                parent=self.window
            )
            return

        self.teacher_profiles = {
            teacher["teacher_id"]: teacher for teacher in teachers
        }
        self.update_teacher_overview(teachers)


        for item in self.table.get_children():
            self.table.delete(item)

        for teacher in teachers:
            assigned = "; ".join(
                f'{item.get("Batch", "")} | '
                f'{item.get("Section", "")}'
                for item in teacher.get("assigned_classes", [])
                if item.get("Batch") or item.get("Section")
            ) or "Not assigned"

            self.table.insert(
                "",
                "end",
                iid=teacher["teacher_id"],
                values=(
                    teacher["teacher_id"],
                    teacher["full_name"],
                    teacher["designation"] or "-",
                    ", ".join(teacher.get("subjects", [])) or "Not specified",
                    assigned
                )
            )

    def search_teachers(self):
        query = self.search_var.get().strip().casefold()

        for teacher in self.teacher_profiles.values():
            teacher_id = teacher["teacher_id"]
            assigned = "; ".join(
                f'{item.get("Batch", "")} | '
                f'{item.get("Section", "")}'
                for item in teacher.get("assigned_classes", [])
                if item.get("Batch") or item.get("Section")
            ) or "Not assigned"

            values = (
                teacher_id,
                teacher["full_name"],
                teacher["designation"] or "Not specified",
                ", ".join(teacher.get("subjects", [])) or "Not specified",
                assigned
            )

            searchable_text = " ".join(str(value) for value in values).casefold()

            if query and query not in searchable_text:
                if self.table.exists(teacher_id):
                    self.table.detach(teacher_id)
                continue

            if self.table.exists(teacher_id):
                self.table.item(teacher_id, values=values)
                self.table.move(teacher_id, "", "end")
            else:
                self.table.insert("", "end", iid=teacher_id, values=values)

    def toggle_create_form(self):
        if self.form_expanded:
            self.form.pack_forget()
            self.form_expanded = False
            self.form_toggle.configure(text="+ ADD NEW TEACHER")
        else:
            self.form.pack(fill="x", pady=(0, 10), before=self.actions)
            self.form_expanded = True
            self.form_toggle.configure(text="\u25B2 HIDE CREATE FORM")

    def _select_teacher_row(self, event):
        row_id = self.table.identify_row(event.y)
        if row_id:
            self.table.selection_set(row_id)
            self.table.focus(row_id)

    def edit_selected_teacher(self):
        selected = self.table.selection()
        if not selected:
            messagebox.showwarning(
                "Select Teacher", "Please select a teacher first.",
                parent=self.window
            )
            return

        teacher = self.teacher_profiles.get(selected[0])
        if not teacher:
            messagebox.showerror(
                "Edit Teacher", "Teacher profile was not found.",
                parent=self.window
            )
            return

        self.cancel_edit()
        self.editing_teacher_id = teacher["teacher_id"]
        self.form.configure(text=" Edit Teacher Profile ")

        for key in self.fields:
            entry = self.fields[key]
            entry.delete(0, "end")
            value = teacher.get(key, "")
            if key == "subjects":
                value = ", ".join(value or [])
            entry.insert(0, str(value or ""))

        self.fields["teacher_id"].configure(state="disabled")

        self.subject_entry.delete(0, "end")
        self.subject_entry.insert(
            0, ", ".join(teacher.get("subjects", []) or [])
        )

        self.class_listbox.selection_clear(0, "end")
        assigned = teacher.get("assigned_classes", [])
        assigned_pairs = {
            (
                str(item.get("Batch", "")).strip().casefold(),
                str(item.get("Section", "")).strip().casefold()
            )
            for item in assigned
            if isinstance(item, dict)
        }
        for index, option in enumerate(self.class_options):
            pair = (
                option["Batch"].casefold(),
                option["Section"].casefold()
            )
            if pair in assigned_pairs:
                self.class_listbox.selection_set(index)

        self.create_button.configure(state="disabled")
        self.toolbar_create_button.configure(state="disabled")
        self.save_button.configure(state="normal")
        self.cancel_button.configure(state="normal")
        self.form.pack(fill="x", pady=(0, 10), before=self.actions)
        self.form_expanded = True
        self.form_toggle.configure(text="\u25B2 HIDE CREATE FORM")

    def save_teacher_changes(self):
        if not self.editing_teacher_id:
            return

        values = {
            key: entry.get().strip()
            for key, entry in self.fields.items()
        }
        values["joining_date"], _date_ok = _normalize_joining_date(
            values.get("joining_date", "")
        )
        if not _date_ok:
            messagebox.showwarning(
                "Joining Date",
                "Please enter the joining date like 2026-01-31, or leave it empty.",
                parent=self.window
            )
            return
        if not values["full_name"]:
            messagebox.showwarning(
                "Missing Information", "Full Name is required.",
                parent=self.window
            )
            return

        assigned_classes = [
            self.class_options[index]
            for index in self.class_listbox.curselection()
            if index < len(self.class_options)
        ]
        subjects = [
            item.strip()
            for item in self.subject_entry.get().split(",")
            if item.strip()
        ]

        try:
            update_teacher_profile_record(
                self.current_user["teacher_id"],
                self.editing_teacher_id,
                values["full_name"],
                subjects=subjects,
                assigned_classes=assigned_classes,
                phone=values["phone"],
                designation=values["designation"],
                joining_date=values["joining_date"]
            )
        except Exception as error:
            messagebox.showerror(
                "Save Changes Failed", str(error), parent=self.window
            )
            return

        messagebox.showinfo(
            "Teacher Updated", "Teacher profile updated successfully.",
            parent=self.window
        )
        self.cancel_edit()
        self.refresh_teachers()

    def cancel_edit(self):
        self.editing_teacher_id = None
        self.form.configure(text=" Create Teacher Profile ")

        for key, entry in self.fields.items():
            entry.configure(state="normal")
            entry.delete(0, "end")

        self.subject_entry.delete(0, "end")
        self.class_listbox.selection_clear(0, "end")
        self.create_button.configure(state="normal")
        self.toolbar_create_button.configure(state="normal")
        self.save_button.configure(state="disabled")
        self.cancel_button.configure(state="disabled")

    def create_teacher(self):
        values = {
            key: entry.get().strip()
            for key, entry in self.fields.items()
        }
        values["joining_date"], _date_ok = _normalize_joining_date(
            values.get("joining_date", "")
        )
        if not _date_ok:
            messagebox.showwarning(
                "Joining Date",
                "Please enter the joining date like 2026-01-31, or leave it empty.",
                parent=self.window
            )
            return

        if not values["teacher_id"] or not values["full_name"]:
            messagebox.showwarning(
                "Missing Information",
                "Teacher ID and Full Name are required.",
                parent=self.window
            )
            return

        assigned_classes = [
            self.class_options[index]
            for index in self.class_listbox.curselection()
            if index < len(self.class_options)
        ]
        subjects = [
            item.strip()
            for item in self.subject_entry.get().split(",")
            if item.strip()
        ]

        try:
            create_teacher_profile(
                self.current_user["teacher_id"],
                values["teacher_id"],
                values["full_name"],
                subjects=subjects,
                assigned_classes=assigned_classes,
                phone=values["phone"],
                designation=values["designation"],
                joining_date=values["joining_date"]
            )
        except Exception as error:
            messagebox.showerror(
                "Profile Creation Failed", str(error),
                parent=self.window
            )
            return

        self.cancel_edit()
        messagebox.showinfo(
            "Profile Created",
            "Teacher profile saved successfully.",
            parent=self.window
        )
        self.refresh_teachers()


    def open_selected_teacher_360(self):
        selected = self.table.selection()
        if not selected:
            messagebox.showwarning(
                "Select Teacher",
                "Please select a teacher first.",
                parent=self.window
            )
            return

        teacher = self.teacher_profiles.get(selected[0])
        if not teacher:
            messagebox.showerror(
                "Teacher 360",
                "Teacher profile was not found.",
                parent=self.window
            )
            return

        open_teacher_profile(self.window, teacher)

    def export_selected_teacher_pdf(self):
        selected = self.table.selection()
        if not selected:
            messagebox.showwarning(
                "Select Teacher",
                "Please select a teacher first.",
                parent=self.window
            )
            return

        teacher = self.teacher_profiles.get(selected[0])
        if not teacher:
            messagebox.showerror(
                "Teacher PDF",
                "Teacher profile was not found.",
                parent=self.window
            )
            return

        profile_window = open_teacher_profile(self.window, teacher)
        profile_window.window.after(400, profile_window.export_pdf)

    def open_teachers_attendance_today(self):
        try:
            teachers = list_teacher_profiles(
                self.current_user["teacher_id"],
                student_manager.get_selected_academic_year()
            )
        except Exception as error:
            messagebox.showerror(
                "Teachers Attendance Today",
                str(error),
                parent=self.window
            )
            return

        if not teachers:
            messagebox.showinfo(
                "Teachers Attendance Today",
                "No active teachers found.",
                parent=self.window
            )
            return

        today = date.today().isoformat()
        window = tk.Toplevel(self.window)
        window.title("ClassIQ AI - Teachers Attendance Today")
        window.geometry("900x620")
        window.minsize(760, 520)
        window.configure(bg=self.BG)
        window.transient(self.window)

        tk.Label(
            window,
            text="TEACHERS ATTENDANCE TODAY",
            bg=self.BG,
            fg=self.CYAN,
            font=("Segoe UI", 18, "bold")
        ).pack(anchor="w", padx=20, pady=(16, 2))

        tk.Label(
            window,
            text=f"Date: {today}   |   Mark Present, Absent, Late or Leave for all teachers.",
            bg=self.BG,
            fg=self.MUTED,
            font=("Segoe UI", 10)
        ).pack(anchor="w", padx=20, pady=(0, 10))

        outer = tk.Frame(window, bg=self.BG)
        outer.pack(fill="both", expand=True, padx=20, pady=(0, 10))

        canvas = tk.Canvas(outer, bg=self.BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        body = tk.Frame(canvas, bg=self.BG)
        canvas_window = canvas.create_window((0, 0), window=body, anchor="nw")

        def resize_canvas(event):
            canvas.itemconfig(canvas_window, width=event.width)
            canvas.configure(scrollregion=canvas.bbox("all"))

        body.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", resize_canvas)

        header = tk.Frame(body, bg=self.PANEL)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        for column, (text, width) in enumerate((
            ("Teacher ID", 150),
            ("Name", 260),
            ("Designation", 180),
            ("Status", 150),
        )):
            tk.Label(
                header,
                text=text,
                bg=self.PANEL,
                fg=self.CYAN,
                font=("Segoe UI", 10, "bold"),
                width=width // 10,
                anchor="w"
            ).grid(row=0, column=column, padx=8, pady=8, sticky="w")

        status_vars = {}
        for index, teacher in enumerate(teachers, start=1):
            teacher_id = teacher["teacher_id"]
            existing = list_teacher_attendance(teacher_id, today, today)
            initial_status = existing[0]["status"] if existing else "Present"

            row = tk.Frame(body, bg=self.BG)
            row.grid(row=index, column=0, sticky="ew", pady=2)

            tk.Label(
                row,
                text=teacher_id,
                bg=self.BG,
                fg=self.TEXT,
                font=("Segoe UI", 10),
                width=15,
                anchor="w"
            ).grid(row=0, column=0, padx=8, pady=4, sticky="w")

            tk.Label(
                row,
                text=teacher["full_name"],
                bg=self.BG,
                fg=self.TEXT,
                font=("Segoe UI", 10),
                width=26,
                anchor="w"
            ).grid(row=0, column=1, padx=8, pady=4, sticky="w")

            tk.Label(
                row,
                text=teacher.get("designation") or "-",
                bg=self.BG,
                fg=self.MUTED,
                font=("Segoe UI", 10),
                width=18,
                anchor="w"
            ).grid(row=0, column=2, padx=8, pady=4, sticky="w")

            status_var = tk.StringVar(value=initial_status)
            status_vars[teacher_id] = status_var
            ttk.Combobox(
                row,
                textvariable=status_var,
                values=("Present", "Absent", "Late", "Leave"),
                state="readonly",
                width=16
            ).grid(row=0, column=3, padx=8, pady=4, sticky="w")

        actions = tk.Frame(window, bg=self.BG)
        actions.pack(fill="x", padx=20, pady=(0, 16))

        def save_attendance():
            try:
                for teacher_id, status_var in status_vars.items():
                    status = status_var.get().strip() or "Present"
                    existing = list_teacher_attendance(teacher_id, today, today)
                    if existing:
                        update_teacher_attendance(
                            existing[0]["id"],
                            status=status,
                            attendance_date=today
                        )
                    else:
                        add_teacher_attendance(teacher_id, today, status)
            except Exception as error:
                messagebox.showerror(
                    "Teachers Attendance Today",
                    str(error),
                    parent=window
                )
                return

            messagebox.showinfo(
                "Teachers Attendance Today",
                f"Attendance saved for {len(status_vars)} teachers.",
                parent=window
            )

        tk.Button(
            actions,
            text="SAVE ATTENDANCE",
            command=save_attendance,
            bg="#15803D",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 10, "bold"),
            padx=14,
            pady=8
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            actions,
            text="CLOSE",
            command=window.destroy,
            bg="#475569",
            fg="white",
            relief="flat",
            cursor="hand2",
            font=("Segoe UI", 10, "bold"),
            padx=14,
            pady=8
        ).pack(side="left")

    def delete_selected_teacher(self):
        selected = self.table.selection()
        if not selected:
            messagebox.showwarning(
                "Select Teacher",
                "Please select a teacher profile first.",
                parent=self.window
            )
            return

        teacher_id = selected[0]
        teacher = self.teacher_profiles.get(teacher_id)

        if not teacher:
            messagebox.showerror(
                "Delete Profile",
                "Teacher profile was not found.",
                parent=self.window
            )
            return

        if not messagebox.askyesno(
            "Confirm Inactive",
            f"Mark {teacher['full_name']} ({teacher_id}) inactive?\n\n"
            "The profile will be hidden from active teacher lists. "
            "Attendance and teaching records will stay safe.",
            parent=self.window
        ):
            return

        try:
            delete_teacher_profile(
                self.current_user["teacher_id"],
                teacher_id
            )
        except Exception as error:
            messagebox.showerror(
                "Inactive Failed", str(error), parent=self.window
            )
            return

        if self.editing_teacher_id == teacher_id:
            self.cancel_edit()

        self.refresh_teachers()
        messagebox.showinfo(
            "Teacher Inactive",
            "Teacher profile marked inactive successfully.",
            parent=self.window
        )


def open_teacher_management(parent, current_user):
    return TeacherManagement(parent, current_user)


