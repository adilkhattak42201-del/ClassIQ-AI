import tkinter as tk
from pathlib import Path
from tkinter import ttk, messagebox
from decimal import Decimal
from datetime import datetime
from PIL import Image, ImageTk

from app.security.teacher_access import is_admin
from app.security import fee_records
from student_manager import load_students, get_selected_academic_year


# FEE_TOOLS_WIRED
def _open_fee_tool(name, manager):
    try:
        from app.ui import fee_tools
        getattr(fee_tools, name)(manager)
    except Exception as error:
        messagebox.showerror("Fee Tools", str(error), parent=manager.window)


class FeeManagement:
    def __init__(self, parent, current_user):
        if not is_admin(current_user):
            messagebox.showwarning(
                "Access Restricted",
                "Fee Management is available to Admin only.",
                parent=parent
            )
            return

        self.parent = parent
        self.current_user = current_user
        self.students = None
        self.selected_student_id = None

        self.selected_academic_year = get_selected_academic_year()
        self.window = tk.Toplevel(parent)

        theme_file = Path(__file__).resolve().parents[2] / "data" / "classiq_theme.txt"
        try:
            current_theme = theme_file.read_text(encoding="utf-8").strip().lower()
        except OSError:
            current_theme = "light"

        if current_theme not in ("light", "dark"):
            current_theme = "light"

        self.theme_colors = {
            "light": {
                "window": "#F1F5F9",
                "panel": "#FFFFFF",
                "header": "#F8FAFC",
                "header_fg": "#172033",
                "muted": "#64748B",
            },
            "dark": {
                "window": "#0B1220",
                "panel": "#111C2E",
                "header": "#111C2E",
                "header_fg": "#E2E8F0",
                "muted": "#A7B4C8",
            },
        }[current_theme]

        self.window.configure(bg=self.theme_colors["window"])
        self.window.title("ClassIQ AI - Fee Management")
        self.window.geometry("1200x720")
        self.window.minsize(950, 600)
        self.window.resizable(True, True)
        self.window.after(100, lambda: self.window.state("zoomed"))

        style = ttk.Style(self.window)
        button_styles = {
            "Blue.TButton": ("#2563EB", "#1D4ED8"),
            "Green.TButton": ("#16A34A", "#15803D"),
            "Purple.TButton": ("#7C3AED", "#6D28D9"),
            "Orange.TButton": ("#EA580C", "#C2410C"),
            "Red.TButton": ("#DC2626", "#B91C1C")
        }
        for name, (normal, hover) in button_styles.items():
            style.configure(
                name, background=normal, foreground="white",
                padding=(12, 8), font=("Segoe UI", 9, "bold"),
                borderwidth=0
            )
            style.map(
                name,
                background=[("active", hover), ("pressed", hover)],
                foreground=[("active", "white")]
            )

        self.build_ui()
        self.load_student_data()

    def build_ui(self):
        header = tk.Frame(
            self.window, bg=self.theme_colors["header"], height=75
        )
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Button(
            header,
            text="\u2190  BACK TO DASHBOARD",
            command=self.window.destroy,
            bg="#475569",
            fg="white",
            activebackground="#334155",
            activeforeground="white",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2"
        ).pack(side="right", padx=18, pady=14)

        tk.Label(
            header,
            text="FEE MANAGEMENT",
            bg=self.theme_colors["header"],
            fg=self.theme_colors["header_fg"],
            font=("Segoe UI", 19, "bold")
        ).pack(side="left", padx=25, pady=18)

        tk.Label(
            header,
            text="Student Fees  |  Payments  |  History",
            bg=self.theme_colors["header"],
            fg=self.theme_colors["muted"],
            font=("Segoe UI", 10)
        ).pack(side="right", padx=25)

        scroll_container = tk.Frame(
            self.window, bg=self.theme_colors["window"]
        )
        scroll_container.pack(fill="both", expand=True)

        main_canvas = tk.Canvas(
            scroll_container,
            highlightthickness=0,
            borderwidth=0,
            bg=self.theme_colors["window"]
        )
        main_scrollbar = ttk.Scrollbar(
            scroll_container,
            orient="vertical",
            command=main_canvas.yview
        )
        main_canvas.configure(yscrollcommand=main_scrollbar.set)

        main_scrollbar.pack(side="right", fill="y")
        main_canvas.pack(side="left", fill="both", expand=True)

        main = tk.Frame(
            main_canvas,
            padx=18,
            pady=15,
            bg=self.theme_colors["window"]
        )
        main_window = main_canvas.create_window(
            (0, 0), window=main, anchor="nw"
        )

        def update_scroll_region(event=None):
            main_canvas.configure(
                scrollregion=main_canvas.bbox("all")
            )

        def update_content_width(event):
            main_canvas.itemconfigure(
                main_window, width=event.width
            )

        main.bind("<Configure>", update_scroll_region)
        main_canvas.bind("<Configure>", update_content_width)

        def enable_mouse_scroll(event=None):
            main_canvas.bind_all("<MouseWheel>", mouse_scroll)
            main_canvas.bind_all("<Button-4>", linux_scroll)
            main_canvas.bind_all("<Button-5>", linux_scroll)

        def disable_mouse_scroll(event=None):
            main_canvas.unbind_all("<MouseWheel>")
            main_canvas.unbind_all("<Button-4>")
            main_canvas.unbind_all("<Button-5>")

        def mouse_scroll(event):
            main_canvas.yview_scroll(
                int(-event.delta / 120), "units"
            )

        def linux_scroll(event):
            main_canvas.yview_scroll(
                -1 if event.num == 4 else 1, "units"
            )

        main_canvas.bind("<Enter>", enable_mouse_scroll)
        main_canvas.bind("<Leave>", disable_mouse_scroll)

        search_frame = ttk.LabelFrame(
            main, text="Student Search", padding=12
        )
        search_frame.pack(fill="x", pady=(0, 12))

        self.search_var = tk.StringVar()

        ttk.Label(
            search_frame, text="Student ID / Name:"
        ).pack(side="left", padx=5)

        search_entry = ttk.Entry(
            search_frame,
            textvariable=self.search_var,
            width=35
        )
        search_entry.pack(side="left", padx=8)
        search_entry.bind("<KeyRelease>", self.search_students)

        ttk.Button(
            search_frame,
            text="Refresh Students",
            command=self.load_student_data
        ).pack(side="left", padx=8)

        content = tk.Frame(
            main, bg=self.theme_colors["window"]
        )
        content.pack(fill="both", expand=True)

        left = ttk.LabelFrame(
            content, text="Students", padding=8
        )
        left.pack(side="left", fill="y", padx=(0, 12))

        self.student_tree = ttk.Treeview(
            left,
            columns=("student_id", "name"),
            show="headings",
            height=22
        )
        self.student_tree.heading("student_id", text="Student ID")
        self.student_tree.heading("name", text="Student Name")
        self.student_tree.column("student_id", width=105)
        self.student_tree.column("name", width=165)

        student_scroll = ttk.Scrollbar(
            left,
            orient="vertical",
            command=self.student_tree.yview
        )
        self.student_tree.configure(
            yscrollcommand=student_scroll.set
        )

        self.student_tree.pack(side="left", fill="y")
        student_scroll.pack(side="right", fill="y")
        self.student_tree.bind(
            "<<TreeviewSelect>>", self.select_student
        )

        right = tk.Frame(content)
        right.pack(side="left", fill="both", expand=True)

        self.student_heading = ttk.Label(
            right,
            text="Select a student to view fee history",
            font=("Segoe UI", 14, "bold")
        )
        self.student_heading.pack(anchor="w", pady=(0, 12))

        summary = ttk.Frame(right)
        summary.pack(fill="x", pady=(0, 12))

        self.total_var = tk.StringVar(value="PKR 0")
        self.paid_var = tk.StringVar(value="PKR 0")
        self.balance_var = tk.StringVar(value="PKR 0")

        self.create_summary_card(summary, "Total Fee", self.total_var)
        self.create_summary_card(summary, "Total Paid", self.paid_var)
        self.create_summary_card(summary, "Remaining", self.balance_var)

        history_frame = ttk.LabelFrame(
            right, text="Complete Fee History", padding=8
        )
        history_frame.pack(fill="both", expand=True)

        columns = (
            "month", "fee", "paid", "balance",
            "payment_status", "due_status", "due_date"
        )

        self.history_tree = ttk.Treeview(
            history_frame,
            columns=columns,
            show="headings"
        )

        self.history_tree.tag_configure(
            "paid", background="#DCFCE7", foreground="#166534"
        )
        self.history_tree.tag_configure(
            "pending", background="#FEF9C3", foreground="#854D0E"
        )
        self.history_tree.tag_configure(
            "warning", background="#FFEDD5", foreground="#9A3412"
        )
        self.history_tree.tag_configure(
            "overdue", background="#FEE2E2", foreground="#991B1B"
        )
        self.history_tree.tag_configure(
            "fee_due", background="#DBEAFE", foreground="#1E40AF"
        )

        headings = {
            "month": "Month / Year",
            "fee": "Total Fee",
            "paid": "Paid",
            "balance": "Balance",
            "payment_status": "Payment Status",
            "due_status": "Due Status",
            "due_date": "Due Date"
        }

        widths = {
            "month": 100,
            "fee": 90,
            "paid": 90,
            "balance": 90,
            "payment_status": 110,
            "due_status": 100,
            "due_date": 100
        }

        for col in columns:
            self.history_tree.heading(col, text=headings[col])
            self.history_tree.column(
                col, width=widths[col], anchor="center"
            )

        history_scroll = ttk.Scrollbar(
            history_frame,
            orient="vertical",
            command=self.history_tree.yview
        )
        self.history_tree.configure(
            yscrollcommand=history_scroll.set
        )

        self.history_tree.pack(side="left", fill="both", expand=True)
        history_scroll.pack(side="right", fill="y")

        self.history_tree.bind(
            "<<TreeviewSelect>>", self.show_record_details
        )

        self.details_var = tk.StringVar(
            value="Select a fee record to inspect its details."
        )

        ttk.Label(
            right,
            textvariable=self.details_var,
            wraplength=750
        ).pack(anchor="w", pady=10)

        buttons = ttk.Frame(right)
        buttons.pack(fill="x", pady=8)

        toolbar_buttons = [
            ("Refresh History", self.refresh_history, "#2563EB", "#1D4ED8"),
            ("Payment History", self.show_payment_history, "#7C3AED", "#6D28D9"),
            ("Correction Audit", self.show_audit_history, "#EA580C", "#C2410C"),
            ("Edit Fee", self.edit_selected_fee, "#0F6CBD", "#0B5394"),
            ("Receive Payment", self.open_payment_form, "#059669", "#047857"),
            ("Fee Receipt PDF", self.generate_fee_receipt, "#0F766E", "#115E59"),
            ("Fee Reminder Letter PDF", self.open_fee_reminder_letter, "#B45309", "#92400E"),
            ("Monthly Collection Report", self.open_collection_report, "#7C3AED", "#6D28D9"),
            ("Due Date Settings", self.open_due_date_settings, "#B45309", "#92400E"),
            ("Add Fee Structure", self.open_fee_structure_form, "#15803D", "#166534"),
            ("Create Monthly Fee", self.open_monthly_fee_form, "#15803D", "#166534"),
            ("Fee Overview", lambda: _open_fee_tool("open_fee_overview", self), "#0E7490", "#155E75"),
            ("Create Fees for Class", lambda: _open_fee_tool("open_bulk_generator", self), "#15803D", "#166534"),
            ("Defaulters List", lambda: _open_fee_tool("open_defaulters", self), "#B91C1C", "#991B1B"),
            ("Cancel Payment", lambda: _open_fee_tool("open_cancel_payment", self), "#9A3412", "#7C2D12"),
            # FEE_FIXES_APPLIED
        ]

        for label, action, normal, hover in toolbar_buttons:
            button = tk.Button(
                buttons,
                text=label,
                command=action,
                bg=normal,
                fg="#FFFFFF",
                activebackground=hover,
                activeforeground="#FFFFFF",
                disabledforeground="#FFFFFF",
                font=("Segoe UI", 9, "bold"),
                relief="raised",
                bd=2,
                padx=10,
                pady=7,
                cursor="hand2",
                takefocus=True
            )
            index = toolbar_buttons.index((label, action, normal, hover))
            button.grid(
                row=index // 5,
                column=index % 5,
                sticky="ew",
                padx=4,
                pady=4
            )

        for column in range(5):
            buttons.grid_columnconfigure(column, weight=1)


    def open_fee_structure_form(self):
        popup = tk.Toplevel(self.window)
        popup.title("Add Fee Structure")
        popup.geometry("430x330")
        popup.transient(self.window)
        popup.grab_set()

        fields = {}
        form = ttk.Frame(popup, padding=18)
        form.pack(fill="both", expand=True)

        labels = [
            ("Fee Name", "fee_name"),
            ("Monthly Amount (PKR)", "amount"),
            ("Effective From (YYYY-MM-DD)", "effective_from"),
            ("Effective To (optional)", "effective_to")
        ]

        for index, (label, key) in enumerate(labels):
            ttk.Label(form, text=label).grid(
                row=index, column=0, sticky="w", pady=8
            )
            entry = ttk.Entry(form, width=27)
            entry.grid(row=index, column=1, sticky="ew", pady=8)
            fields[key] = entry

        fields["effective_from"].insert(
            0, f"{self.selected_academic_year}-01-01"
        )

        def save():
            try:
                from datetime import datetime
                name = fields["fee_name"].get().strip()
                amount = fields["amount"].get().strip()
                start = fields["effective_from"].get().strip()
                end = fields["effective_to"].get().strip()

                if not name:
                    raise ValueError("Fee name is required.")

                start = datetime.strptime(start, "%Y-%m-%d").strftime("%Y-%m-%d")
                if start[:4] != str(self.selected_academic_year):
                    raise ValueError(
                        "Effective From must belong to the selected year."
                    )
                if end:
                    end = datetime.strptime(end, "%Y-%m-%d").strftime("%Y-%m-%d")
                    if end[:4] != str(self.selected_academic_year):
                        raise ValueError(
                            "Effective To must belong to the selected year."
                        )
                    if end < start:
                        raise ValueError(
                            "Effective To cannot be before Effective From."
                        )

                fee_records.add_fee_structure(
                    name, amount, start, end,
                    changed_by=str(
                        self.current_user.get("username", "Admin")
                    ),
                    academic_year=self.selected_academic_year
                )

                messagebox.showinfo(
                    "Saved",
                    "Fee structure added successfully.",
                    parent=popup
                )
                popup.destroy()

            except Exception as exc:
                messagebox.showerror(
                    "Fee Structure Error", str(exc), parent=popup
                )

        tk.Button(
            form,
            text="Save Fee Structure",
            command=save,
            bg='#15803D', fg='#FFFFFF',
            activebackground='#166534', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=len(labels), column=0, pady=18, padx=5)

        tk.Button(
            form,
            text="Back",
            command=popup.destroy,
            bg='#DC2626', fg='#FFFFFF',
            activebackground='#B91C1C', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=len(labels), column=1, pady=18, padx=5)

    def open_due_date_settings(self):
        popup = tk.Toplevel(self.window)
        popup.title("Fee Due Date Settings")
        popup.geometry("440x270")
        popup.transient(self.window)
        popup.grab_set()

        form = ttk.Frame(popup, padding=20)
        form.pack(fill="both", expand=True)

        ttk.Label(
            form,
            text="DEFAULT MONTHLY FEE DUE DAY",
            font=("Segoe UI", 13, "bold")
        ).pack(anchor="w", pady=(0, 12))

        current_day = fee_records.get_fee_setting(
            "default_due_day", "10"
        )

        day_var = tk.StringVar(value=str(current_day))

        ttk.Label(
            form, text="Select due day of each month (1 to 31):"
        ).pack(anchor="w", pady=6)

        day_box = ttk.Combobox(
            form,
            textvariable=day_var,
            values=[str(day) for day in range(1, 32)],
            state="readonly",
            width=12
        )
        day_box.pack(anchor="w", pady=6)

        ttk.Label(
            form,
            text="Applies to new monthly fee records only. "
                 "Existing fee due dates will not change.",
            wraplength=380
        ).pack(anchor="w", pady=12)

        def save_setting():
            try:
                day = int(day_var.get())
                if not 1 <= day <= 31:
                    raise ValueError("Due day must be between 1 and 31.")

                fee_records.set_fee_setting(
                    "default_due_day", str(day)
                )
                messagebox.showinfo(
                    "Settings Saved",
                    f"Default monthly fee due day set to {day}.",
                    parent=popup
                )
                popup.destroy()
            except Exception as exc:
                messagebox.showerror(
                    "Settings Error", str(exc), parent=popup
                )

        actions = ttk.Frame(form)
        actions.pack(fill="x", pady=10)

        tk.Button(
            actions, text="Save Settings",
            command=save_setting,
            bg="#15803D", fg="white",
            activebackground="#166534",
            font=("Segoe UI", 9, "bold"), padx=12, pady=7
        ).pack(side="left", padx=5)

        tk.Button(
            actions, text="Back",
            command=popup.destroy,
            bg="#DC2626", fg="white",
            activebackground="#B91C1C",
            font=("Segoe UI", 9, "bold"), padx=12, pady=7
        ).pack(side="left", padx=5)

    def open_monthly_fee_form(self):
        if not self.selected_student_id:
            messagebox.showinfo(
                "Select Student",
                "Please select a student before creating a monthly fee.",
                parent=self.window
            )
            return

        structures = fee_records.list_fee_structures(
            active_only=True,
            academic_year=self.selected_academic_year
        )
        if not structures:
            messagebox.showwarning(
                "No Fee Structure",
                "Please add a fee structure first.",
                parent=self.window
            )
            return

        popup = tk.Toplevel(self.window)
        popup.title("Create Student Monthly Fee")
        popup.geometry("470x440")
        popup.transient(self.window)
        popup.grab_set()

        form = ttk.Frame(popup, padding=18)
        form.pack(fill="both", expand=True)

        ttk.Label(
            form, text=f"Student ID: {self.selected_student_id}",
            font=("Segoe UI", 11, "bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=8)

        fields = {}

        def add_field(row, label, key, default=""):
            ttk.Label(form, text=label).grid(
                row=row, column=0, sticky="w", pady=7
            )
            entry = ttk.Entry(form, width=29)
            entry.grid(row=row, column=1, sticky="ew", pady=7)
            entry.insert(0, default)
            fields[key] = entry
            return entry

        structure_names = [
            f'{item["fee_name"]} | PKR {item["amount"]}'
            for item in structures
        ]

        ttk.Label(form, text="Fee Structure").grid(
            row=1, column=0, sticky="w", pady=7
        )

        structure_var = tk.StringVar()
        structure_box = ttk.Combobox(
            form, textvariable=structure_var,
            values=structure_names, state="readonly", width=27
        )
        structure_box.grid(row=1, column=1, sticky="ew", pady=7)
        structure_box.current(0)

        import calendar
        from datetime import date

        today = date.today()
        selected_year = int(self.selected_academic_year)
        today = today.replace(
            year=selected_year,
            month=today.month if today.year == selected_year else 1,
            day=1
        )
        default_day = int(
            fee_records.get_fee_setting("default_due_day", "10")
        )
        default_day = max(1, min(31, default_day))
        last_day = calendar.monthrange(today.year, today.month)[1]
        default_due_date = today.replace(
            day=min(default_day, last_day)
        ).isoformat()

        ttk.Label(form, text="Fee Month").grid(
            row=2, column=0, sticky="w", pady=7
        )
        month_frame = ttk.Frame(form)
        month_frame.grid(row=2, column=1, sticky="ew", pady=7)

        month_names = list(calendar.month_name)[1:]
        month_var = tk.StringVar(value=today.strftime("%B"))
        year_var = tk.StringVar(value=str(selected_year))

        month_box = ttk.Combobox(
            month_frame, textvariable=month_var,
            values=month_names, state="readonly", width=16
        )
        month_box.pack(side="left", padx=(0, 8))

        year_box = ttk.Combobox(
            month_frame, textvariable=year_var,
            values=[str(selected_year)],
            state="readonly", width=8
        )
        year_box.pack(side="left")

        fee_month_value = tk.StringVar(
            value=today.strftime("%Y-%m")
        )
        fields["fee_month"] = fee_month_value
        add_field(3, "Amount (PKR)", "amount",
                  str(structures[0]["amount"]))
        add_field(4, "Discount (PKR)", "discount", "0")
        add_field(5, "Due Date (YYYY-MM-DD)", "due_date",
                  default_due_date)
        add_field(6, "Remarks", "remarks", "")

        def update_default_due_date(event=None):
            try:
                month_number = month_names.index(month_var.get()) + 1
                year = int(year_var.get())
                fields["fee_month"].set(f"{year:04d}-{month_number:02d}")
                last_day = calendar.monthrange(year, month_number)[1]
                day = int(fee_records.get_fee_setting(
                    "default_due_day", "10"
                ))
                day = max(1, min(31, day, last_day))
                fields["due_date"].delete(0, "end")
                fields["due_date"].insert(
                    0, date(year, month_number, day).isoformat()
                )
            except (ValueError, TypeError):
                return

        month_box.bind("<<ComboboxSelected>>", update_default_due_date)
        year_box.bind("<<ComboboxSelected>>", update_default_due_date)
        update_default_due_date()

        def update_amount(event=None):
            index = structure_box.current()
            if index >= 0:
                fields["amount"].delete(0, "end")
                fields["amount"].insert(
                    0, str(structures[index]["amount"])
                )

        structure_box.bind("<<ComboboxSelected>>", update_amount)

        def save():
            try:
                from datetime import datetime

                index = structure_box.current()
                if index < 0:
                    raise ValueError("Select a fee structure.")

                month = fields["fee_month"].get().strip()
                datetime.strptime(month, "%Y-%m")
                if month[:4] != str(self.selected_academic_year):
                    raise ValueError(
                        f"Select a month from Academic Year {self.selected_academic_year}."
                    )

                due_date = fields["due_date"].get().strip()
                due_date = datetime.strptime(due_date, "%Y-%m-%d").strftime("%Y-%m-%d")

                name = structures[index]["fee_name"]

                existing = fee_records.get_student_fee_history(
                    self.selected_student_id
                )
                if any(
                    item["fee_month"] == month
                    for item in existing
                ):
                    raise ValueError(
                        "Monthly fee already exists for this student and month."
                    )

                fee_records.create_student_fee(
                    student_id=self.selected_student_id,
                    fee_month=month,
                    fee_name=name,
                    amount=fields["amount"].get().strip(),
                    due_date=due_date,
                    discount=fields["discount"].get().strip(),
                    remarks=fields["remarks"].get().strip(),
                    changed_by=str(
                        self.current_user.get("username", "Admin")
                    )
                )

                messagebox.showinfo(
                    "Saved",
                    "Monthly fee created successfully.",
                    parent=popup
                )
                popup.destroy()
                self.refresh_history()

            except Exception as exc:
                messagebox.showerror(
                    "Monthly Fee Error", str(exc), parent=popup
                )

        tk.Button(
            form,
            text="Create Monthly Fee",
            command=save,
            bg='#15803D', fg='#FFFFFF',
            activebackground='#166534', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=7, column=0, pady=18, padx=5)

        tk.Button(
            form,
            text="Back",
            command=popup.destroy,
            bg='#DC2626', fg='#FFFFFF',
            activebackground='#B91C1C', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=7, column=1, pady=18, padx=5)


    def create_summary_card(self, parent, title, variable):
        card = ttk.LabelFrame(parent, text=title, padding=12)
        card.pack(side="left", fill="x", expand=True, padx=5)

        ttk.Label(
            card,
            textvariable=variable,
            font=("Segoe UI", 15, "bold")
        ).pack()

    def load_student_data(self):
        try:
            self.students = load_students()

            if self.students is not None:
                if "Academic_Year" not in self.students.columns:
                    raise ValueError("Student workbook is missing Academic_Year.")
                self.students = self.students[
                    self.students["Academic_Year"].astype(str).str.strip()
                    == str(self.selected_academic_year).strip()
                ].copy()

            if self.students is None:
                raise ValueError("Student records could not be loaded.")

            required = {"Student_ID", "Name"}
            if not required.issubset(self.students.columns):
                raise ValueError(
                    "Student workbook is missing Student_ID or Name."
                )

            self.search_students()

        except Exception as exc:
            messagebox.showerror(
                "Student Loading Error",
                str(exc),
                parent=self.window
            )

    def search_students(self, event=None):
        if self.students is None:
            return

        term = self.search_var.get().strip().casefold()

        for item in self.student_tree.get_children():
            self.student_tree.delete(item)

        for _, row in self.students.iterrows():
            student_id = str(row.get("Student_ID", "")).strip()
            name = str(row.get("Name", "")).strip()

            if term and term not in student_id.casefold() \
                    and term not in name.casefold():
                continue

            self.student_tree.insert(
                "",
                "end",
                iid=student_id,
                values=(student_id, name)
            )

    def select_student(self, event=None):
        selected = self.student_tree.selection()

        if not selected:
            return

        student_id = selected[0]
        self.selected_student_id = student_id

        row = self.students[
            self.students["Student_ID"].astype(str).str.strip()
            == student_id
        ]

        if not row.empty:
            student = row.iloc[0]
            name = str(student.get("Name", ""))
            guardian = str(student.get("Father_Guardian", ""))

            self.student_heading.config(
                text=f"{name} | ID: {student_id} | Guardian: {guardian}"
            )

        self.refresh_history()

    def refresh_history(self):
        if not self.selected_student_id:
            return

        for item in self.history_tree.get_children():
            self.history_tree.delete(item)

        try:
            year_start = f"{self.selected_academic_year}-01-01"
            year_end = f"{self.selected_academic_year}-12-31"
            history = fee_records.get_student_fee_history(
                self.selected_student_id,
                start_date=year_start,
                end_date=year_end
            )

            total_fee = Decimal("0")
            total_paid = Decimal("0")
            total_balance = Decimal("0")

            for record in history:
                fee_month_display = datetime.strptime(
                    str(record["fee_month"]), "%Y-%m"
                ).strftime("%B %Y")

                fee = Decimal(record["total"])
                paid = Decimal(record["paid"])
                balance = Decimal(record["balance"])

                total_fee += fee
                total_paid += paid
                total_balance += balance

                due_status = str(record.get("due_status", "")).strip().lower()
                payment_status = str(record.get("payment_status", "")).strip().lower()

                if balance <= 0 or payment_status == "paid":
                    row_tag = "paid"
                elif due_status == "pending":
                    row_tag = "pending"
                elif due_status == "warning":
                    row_tag = "warning"
                elif due_status == "overdue":
                    row_tag = "overdue"
                else:
                    row_tag = "fee_due"

                self.history_tree.insert(
                    "",
                    "end",
                    iid=str(record["id"]),
                    values=(
                        fee_month_display,
                        f"{fee:,.2f}",
                        f"{paid:,.2f}",
                        f"{balance:,.2f}",
                        record["payment_status"],
                        record["due_status"],
                        record["due_date"]
                    ),
                    tags=(row_tag,)
                )

            self.total_var.set(f"PKR {total_fee:,.2f}")
            self.paid_var.set(f"PKR {total_paid:,.2f}")
            self.balance_var.set(f"PKR {total_balance:,.2f}")

        except Exception as exc:
            messagebox.showerror(
                "Fee History Error",
                str(exc),
                parent=self.window
            )

    def open_payment_form(self):
        if not self.selected_student_id:
            messagebox.showinfo(
                "Select Student",
                "Please select a student first.",
                parent=self.window
            )
            return

        selected = self.history_tree.selection()
        if not selected:
            messagebox.showinfo(
                "Select Fee Record",
                "Please select the monthly fee record for payment.",
                parent=self.window
            )
            return

        record_id = int(selected[0])
        record = fee_records.get_fee_status(record_id)

        if not record:
            messagebox.showerror(
                "Fee Not Found",
                "Selected fee record could not be found.",
                parent=self.window
            )
            return

        if str(record["student_id"]) != str(self.selected_student_id):
            messagebox.showerror(
                "Invalid Selection",
                "Selected fee does not belong to the current student.",
                parent=self.window
            )
            return

        balance = Decimal(record["balance"])
        if balance <= 0:
            messagebox.showinfo(
                "No Outstanding Fee",
                "This fee record is already fully paid.",
                parent=self.window
            )
            return

        popup = tk.Toplevel(self.window)
        popup.title("Receive Student Fee Payment")
        popup.geometry("540x560")
        popup.transient(self.window)
        popup.grab_set()

        form = ttk.Frame(popup, padding=22)
        form.pack(fill="both", expand=True)
        form.columnconfigure(1, weight=1)

        ttk.Label(
            form,
            text="RECEIVE PAYMENT",
            font=("Segoe UI", 16, "bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 18))

        student_row = self.students[
            self.students["Student_ID"].astype(str).str.strip()
            == str(self.selected_student_id)
        ]

        student_name = (
            str(student_row.iloc[0].get("Name", ""))
            if not student_row.empty else str(self.selected_student_id)
        )

        ttk.Label(form, text="Student").grid(row=1, column=0, sticky="w", pady=7)
        ttk.Label(
            form,
            text=f"{student_name} ({self.selected_student_id})",
            font=("Segoe UI", 10, "bold")
        ).grid(row=1, column=1, sticky="w", pady=7)

        ttk.Label(form, text="Fee Month").grid(row=2, column=0, sticky="w", pady=7)
        ttk.Label(
            form,
            text=str(record["fee_month"])
        ).grid(row=2, column=1, sticky="w", pady=7)

        ttk.Label(
            form, text="Outstanding Balance"
        ).grid(row=3, column=0, sticky="w", pady=7)

        ttk.Label(
            form,
            text=f"PKR {balance:,.2f}",
            foreground="#B91C1C",
            font=("Segoe UI", 11, "bold")
        ).grid(row=3, column=1, sticky="w", pady=7)

        fields = {}

        def add_entry(row, label, key, value=""):
            ttk.Label(form, text=label).grid(
                row=row, column=0, sticky="w", pady=8
            )
            entry = ttk.Entry(form, width=30)
            entry.grid(row=row, column=1, sticky="ew", pady=8)
            entry.insert(0, str(value))
            fields[key] = entry

        from datetime import date

        add_entry(4, "Payment Amount (PKR)", "amount")
        add_entry(5, "Payment Date (YYYY-MM-DD)", "payment_date", date.today().isoformat())

        ttk.Label(form, text="Payment Method").grid(
            row=6, column=0, sticky="w", pady=8
        )
        method_var = tk.StringVar(value="Cash")
        method_box = ttk.Combobox(
            form,
            textvariable=method_var,
            values=("Cash", "Bank Transfer", "Online", "Cheque"),
            state="readonly",
            width=27
        )
        method_box.grid(row=6, column=1, sticky="ew", pady=8)

        add_entry(7, "Reference / Receipt No.", "reference")
        add_entry(8, "Remarks", "remarks")

        def save_payment():
            try:
                from datetime import datetime

                amount_text = fields["amount"].get().strip()
                payment_date = fields["payment_date"].get().strip()

                payment_date = datetime.strptime(payment_date, "%Y-%m-%d").strftime("%Y-%m-%d")

                if not amount_text:
                    raise ValueError("Please enter payment amount.")

                payment_id = fee_records.add_fee_payment(
                    fee_record_id=record_id,
                    payment_date=payment_date,
                    amount=amount_text,
                    payment_method=method_var.get(),
                    reference=fields["reference"].get().strip(),
                    remarks=fields["remarks"].get().strip(),
                    changed_by=str(self.current_user.get("username", "Admin"))
                )

                popup.destroy()
                self.refresh_history()

                messagebox.showinfo(
                    "Payment Saved",
                    f"Payment received successfully.\nPayment ID: {payment_id}",
                    parent=self.window
                )

            except Exception as exc:
                messagebox.showerror(
                    "Payment Error",
                    str(exc),
                    parent=popup
                )

        tk.Button(
            form,
            text="Save Payment",
            command=save_payment,
            bg='#15803D', fg='#FFFFFF',
            activebackground='#166534', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=9, column=0, pady=22, padx=5)

        tk.Button(
            form,
            text="Back",
            command=popup.destroy,
            bg='#DC2626', fg='#FFFFFF',
            activebackground='#B91C1C', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=9, column=1, pady=22, padx=5)


    def edit_selected_fee(self):
        selected = self.history_tree.selection()
        if not selected:
            messagebox.showinfo("Select Fee", "Please select a fee record.", parent=self.window)
            return

        record_id = int(selected[0])
        record = fee_records.get_fee_status(record_id)
        if not record:
            messagebox.showerror("Not Found", "Fee record not found.", parent=self.window)
            return

        popup = tk.Toplevel(self.window)
        popup.title("Edit / Correct Student Fee")
        popup.geometry("490x430")
        popup.transient(self.window)
        popup.grab_set()

        form = ttk.Frame(popup, padding=18)
        form.pack(fill="both", expand=True)

        fields = {}
        values = [
            ("Fee Amount (PKR)", "amount", record["total"]),
            ("Discount (PKR)", "discount", record["discount"]),
            ("Due Date (YYYY-MM-DD)", "due_date", record["due_date"]),
            ("Remarks", "remarks", record.get("remarks") or ""),
            ("Correction Reason (required)", "reason", "")
        ]

        for row, (label, key, value) in enumerate(values):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="w", pady=8)
            entry = ttk.Entry(form, width=30)
            entry.grid(row=row, column=1, sticky="ew", pady=8)
            entry.insert(0, str(value))
            fields[key] = entry

        def save_correction():
            try:
                from datetime import datetime

                reason = fields["reason"].get().strip()
                if not reason:
                    raise ValueError("Correction reason is required.")

                due_date = fields["due_date"].get().strip()
                due_date = datetime.strptime(due_date, "%Y-%m-%d").strftime("%Y-%m-%d")

                fee_records.correct_student_fee(
                    fee_record_id=record_id,
                    amount=fields["amount"].get().strip(),
                    discount=fields["discount"].get().strip(),
                    due_date=due_date,
                    remarks=fields["remarks"].get().strip(),
                    reason=reason,
                    changed_by=str(self.current_user.get("username", "Admin"))
                )

                popup.destroy()
                self.refresh_history()
                messagebox.showinfo(
                    "Saved",
                    "Fee correction saved and recorded in the audit history.",
                    parent=self.window
                )
            except Exception as exc:
                messagebox.showerror("Correction Error", str(exc), parent=popup)

        tk.Button(
            form,
            text="Save Correction",
            command=save_correction,
            bg='#15803D', fg='#FFFFFF',
            activebackground='#166534', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=5, column=0, pady=18, padx=5)

        tk.Button(
            form,
            text="Back",
            command=popup.destroy,
            bg='#DC2626', fg='#FFFFFF',
            activebackground='#B91C1C', activeforeground='#FFFFFF',
            font=('Segoe UI', 9, 'bold'),
            relief='raised', bd=2, padx=14, pady=8,
            cursor='hand2'
        ).grid(row=5, column=1, pady=18, padx=5)

    def show_record_details(self, event=None):
        selected = self.history_tree.selection()

        if not selected:
            return

        record_id = int(selected[0])
        record = fee_records.get_fee_status(record_id)

        if not record:
            return

        self.details_var.set(
            f"Fee: {record['fee_name']} | "
            f"Month: {record['fee_month']} | "
            f"Remarks: {record['remarks'] or 'None'}"
        )

    def open_collection_report(self):
        from datetime import date, datetime
        from decimal import Decimal
        from tkinter import filedialog
        import re

        popup = tk.Toplevel(self.window)
        popup.title("Monthly Fee Collection Report")
        popup.geometry("1050x650")
        popup.transient(self.window)

        container = ttk.Frame(popup, padding=16)
        container.pack(fill="both", expand=True)

        ttk.Label(
            container,
            text="MONTHLY FEE COLLECTION REPORT",
            font=("Segoe UI", 16, "bold")
        ).pack(anchor="w", pady=(0, 12))

        controls = ttk.Frame(container)
        controls.pack(fill="x", pady=6)

        ttk.Label(controls, text="Fee Month (YYYY-MM):").pack(side="left")
        month_var = tk.StringVar(value=f"{self.selected_academic_year}-01")
        month_entry = ttk.Entry(
            controls, textvariable=month_var, width=14
        )
        month_entry.pack(side="left", padx=8)

        summary_var = tk.StringVar(
            value="Select a month and click Generate Report."
        )
        ttk.Label(
            container,
            textvariable=summary_var,
            font=("Segoe UI", 10, "bold"),
            justify="left"
        ).pack(anchor="w", pady=12)

        columns = (
            "student_id", "name", "fee", "discount",
            "paid", "balance", "status", "due_status"
        )
        tree_frame = ttk.Frame(container)
        tree_frame.pack(fill="both", expand=True)

        report_tree = ttk.Treeview(
            tree_frame, columns=columns, show="headings"
        )
        headings = {
            "student_id": ("Student ID", 95),
            "name": ("Student Name", 160),
            "fee": ("Total Fee", 105),
            "discount": ("Discount", 90),
            "paid": ("Paid", 100),
            "balance": ("Balance", 105),
            "status": ("Payment Status", 110),
            "due_status": ("Due Status", 100)
        }
        for key, (label, width) in headings.items():
            report_tree.heading(key, text=label)
            report_tree.column(key, width=width, anchor="center")

        scroll = ttk.Scrollbar(
            tree_frame, orient="vertical", command=report_tree.yview
        )
        report_tree.configure(yscrollcommand=scroll.set)
        report_tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        report_data = []

        def generate_report():
            month = month_var.get().strip()
            try:
                datetime.strptime(month, "%Y-%m")
            except ValueError:
                messagebox.showerror(
                    "Invalid Month",
                    "Enter month in YYYY-MM format, for example 2026-11.",
                    parent=popup
                )
                return

            report_data.clear()
            for item in report_tree.get_children():
                report_tree.delete(item)

            totals = {
                "fee": Decimal("0"),
                "discount": Decimal("0"),
                "paid": Decimal("0"),
                "balance": Decimal("0")
            }
            counts = {"Paid": 0, "Partial": 0, "Unpaid": 0}

            try:
                for _, student in self.students.iterrows():
                    student_id = str(student.get("Student_ID", "")).strip()
                    if not student_id:
                        continue

                    name = str(student.get("Name", ""))
                    for record in fee_records.list_student_fees(student_id):
                        if not record or str(record.get("fee_month")) != month:
                            continue

                        fee = Decimal(str(record["total"]))
                        discount = Decimal(str(record["discount"]))
                        paid = Decimal(str(record["paid"]))
                        balance = Decimal(str(record["balance"]))
                        status = str(record["payment_status"])
                        due_status = str(record["due_status"])

                        totals["fee"] += fee
                        totals["discount"] += discount
                        totals["paid"] += paid
                        totals["balance"] += balance
                        counts[status] = counts.get(status, 0) + 1

                        row = {
                            "student_id": student_id,
                            "name": name,
                            "fee": fee,
                            "discount": discount,
                            "paid": paid,
                            "balance": balance,
                            "status": status,
                            "due_status": due_status
                        }
                        report_data.append(row)
                        report_tree.insert(
                            "",
                            "end",
                            values=(
                                student_id, name,
                                f"{fee:,.2f}", f"{discount:,.2f}",
                                f"{paid:,.2f}", f"{balance:,.2f}",
                                status, due_status
                            )
                        )

                summary_var.set(
                    f"Month: {month}     Students with fees: {len(report_data)}\n"
                    f"Total Fee: PKR {totals['fee']:,.2f}     "
                    f"Discount: PKR {totals['discount']:,.2f}\n"
                    f"Total Collected: PKR {totals['paid']:,.2f}     "
                    f"Outstanding: PKR {totals['balance']:,.2f}\n"
                    f"Paid: {counts.get('Paid', 0)}     "
                    f"Partial: {counts.get('Partial', 0)}     "
                    f"Unpaid: {counts.get('Unpaid', 0)}"
                )
            except Exception as exc:
                messagebox.showerror(
                    "Report Error", str(exc), parent=popup
                )

        def export_pdf():
            if not report_data:
                messagebox.showinfo(
                    "No Report Data",
                    "Generate a report with records before exporting.",
                    parent=popup
                )
                return

            output = filedialog.asksaveasfilename(
                parent=popup,
                title="Save Monthly Collection Report",
                initialfile=f"Fee_Collection_{month_var.get()}.pdf",
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )
            if not output:
                return

            try:
                from reportlab.lib import colors
                from reportlab.lib.pagesizes import A4, landscape
                from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
                from reportlab.lib.enums import TA_CENTER
                from reportlab.lib.units import mm
                from reportlab.platypus import (
                    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
                )

                month = month_var.get().strip()
                fee_total = sum((r["fee"] for r in report_data), Decimal("0"))
                discount_total = sum((r["discount"] for r in report_data), Decimal("0"))
                paid_total = sum((r["paid"] for r in report_data), Decimal("0"))
                balance_total = sum((r["balance"] for r in report_data), Decimal("0"))

                styles = getSampleStyleSheet()
                title = ParagraphStyle(
                    "CollectionTitle",
                    parent=styles["Title"],
                    alignment=TA_CENTER,
                    textColor=colors.HexColor("#183153")
                )
                doc = SimpleDocTemplate(
                    output, pagesize=landscape(A4),
                    rightMargin=12 * mm, leftMargin=12 * mm,
                    topMargin=12 * mm, bottomMargin=12 * mm
                )

                data = [[
                    "Student ID", "Student Name", "Total Fee",
                    "Discount", "Paid", "Balance",
                    "Payment Status", "Due Status"
                ]]
                for row in report_data:
                    data.append([
                        row["student_id"], row["name"],
                        f"{row['fee']:,.2f}", f"{row['discount']:,.2f}",
                        f"{row['paid']:,.2f}", f"{row['balance']:,.2f}",
                        row["status"], row["due_status"]
                    ])

                data.append([
                    "TOTAL", "", f"{fee_total:,.2f}",
                    f"{discount_total:,.2f}", f"{paid_total:,.2f}",
                    f"{balance_total:,.2f}", "", ""
                ])

                table = Table(
                    data,
                    repeatRows=1,
                    colWidths=[25*mm, 43*mm, 27*mm, 25*mm,
                               27*mm, 27*mm, 31*mm, 27*mm]
                )
                table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#183153")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
                    ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -2),
                     [colors.white, colors.HexColor("#F1F5F9")]),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6)
                ]))

                story = [
                    Paragraph("MONTHLY FEE COLLECTION REPORT", title),
                    Paragraph(f"Fee Month: {month}", styles["Heading2"]),
                    Paragraph(
                        f"Total Fee: PKR {fee_total:,.2f} | "
                        f"Discount: PKR {discount_total:,.2f} | "
                        f"Collected: PKR {paid_total:,.2f} | "
                        f"Outstanding: PKR {balance_total:,.2f}",
                        styles["Normal"]
                    ),
                    Spacer(1, 8 * mm),
                    table
                ]
                doc.build(story)
                messagebox.showinfo(
                    "PDF Exported",
                    f"Monthly collection report saved:\n{output}",
                    parent=popup
                )
            except Exception as exc:
                messagebox.showerror(
                    "PDF Export Error", str(exc), parent=popup
                )

        tk.Button(
            controls, text="Generate Report", command=generate_report,
            bg="#2563EB", fg="white", activebackground="#1D4ED8",
            font=("Segoe UI", 9, "bold"), padx=12, pady=6
        ).pack(side="left", padx=8)

        tk.Button(
            controls, text="Export PDF", command=export_pdf,
            bg="#15803D", fg="white", activebackground="#166534",
            font=("Segoe UI", 9, "bold"), padx=12, pady=6
        ).pack(side="left", padx=8)

        tk.Button(
            controls, text="Back", command=popup.destroy,
            bg="#DC2626", fg="white", activebackground="#B91C1C",
            font=("Segoe UI", 9, "bold"), padx=12, pady=6
        ).pack(side="right", padx=8)

    def generate_fee_receipt(self):
        if not self.selected_student_id:
            messagebox.showinfo(
                "Select Student",
                "Please select a student first.",
                parent=self.window
            )
            return

        selected = self.history_tree.selection()
        if not selected:
            messagebox.showinfo(
                "Select Fee Record",
                "Please select the monthly fee record first.",
                parent=self.window
            )
            return

        try:
            from tkinter import filedialog
            from reportlab.lib import colors
            from reportlab.lib.enums import TA_CENTER
            from reportlab.lib.pagesizes import A4
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.lib.units import mm
            from reportlab.platypus import (
                SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
            )

            record_id = int(selected[0])
            record = fee_records.get_fee_status(record_id)

            if not record or str(record["student_id"]) != str(self.selected_student_id):
                raise ValueError("Selected fee record is invalid.")

            payments = fee_records.list_fee_payments(
                student_id=self.selected_student_id
            )
            matching = [
                p for p in payments
                if int(p["fee_record_id"]) == record_id
            ]

            if not matching:
                messagebox.showinfo(
                    "No Payment",
                    "No payment exists for this fee record yet.",
                    parent=self.window
                )
                return

            payment = next((item for item in matching if Decimal(str(item["amount"])) > 0), matching[0])
            student_row = self.students[
                self.students["Student_ID"].astype(str).str.strip()
                == str(self.selected_student_id)
            ]
            student = student_row.iloc[0] if not student_row.empty else {}

            student_name = str(student.get("Name", self.selected_student_id))
            guardian = str(student.get("Father_Guardian", "Not provided"))

            default_name = (
                f"Fee_Receipt_{self.selected_student_id}_"
                f"{payment['id']}.pdf"
            )
            output = filedialog.asksaveasfilename(
                parent=self.window,
                title="Save Fee Receipt PDF",
                initialfile=default_name,
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf")]
            )
            if not output:
                return

            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                "ReceiptTitle",
                parent=styles["Title"],
                alignment=TA_CENTER,
                textColor=colors.HexColor("#183153"),
                fontSize=19,
                spaceAfter=8
            )

            doc = SimpleDocTemplate(
                output,
                pagesize=A4,
                rightMargin=22 * mm,
                leftMargin=22 * mm,
                topMargin=20 * mm,
                bottomMargin=20 * mm
            )

            story = [
                Paragraph("FEE PAYMENT RECEIPT", title_style),
                Paragraph("ClassIQ AI - Fee Management", styles["Normal"]),
                Spacer(1, 8 * mm)
            ]

            rows = [
                ["Receipt No.", f"RCPT-{int(payment['id']):06d}"],
                ["Student Name", student_name],
                ["Student ID", str(self.selected_student_id)],
                ["Father / Guardian", guardian],
                ["Fee Month", str(record["fee_month"])],
                ["Payment Date", str(payment["payment_date"])],
                ["Amount Received", f"PKR {Decimal(str(payment['amount'])):,.2f}"],
                ["Payment Method", str(payment["payment_method"])],
                ["Reference", str(payment["reference"] or "N/A")],
                ["Remarks", str(payment["remarks"] or "N/A")],
                ["Monthly Fee", f"PKR {Decimal(str(record['total'])):,.2f}"],
                ["Remaining Balance", f"PKR {Decimal(str(record['balance'])):,.2f}"]
            ]

            table = Table(rows, colWidths=[55 * mm, 105 * mm])
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF1F8")),
                ("TEXTCOLOR", (0, 0), (0, -1), colors.HexColor("#183153")),
                ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 10),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 9),
                ("RIGHTPADDING", (0, 0), (-1, -1), 9),
                ("TOPPADDING", (0, 0), (-1, -1), 9),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 9)
            ]))

            story.extend([
                table,
                Spacer(1, 15 * mm),
                Paragraph(
                    "Thank you. Please keep this receipt for your records.",
                    styles["Italic"]
                ),
                Spacer(1, 18 * mm),
                Paragraph("Authorized Signature: ____________________", styles["Normal"])
            ])

            doc.build(story)

            messagebox.showinfo(
                "Receipt Generated",
                f"Fee receipt PDF saved successfully:\n{output}",
                parent=self.window
            )

        except Exception as exc:
            messagebox.showerror(
                "Receipt PDF Error",
                str(exc),
                parent=self.window
            )

    def open_fee_reminder_letter(self):
        if not self.selected_student_id:
            messagebox.showinfo(
                "Select Student",
                "Please select a student first.",
                parent=self.window
            )
            return

        try:
            from tkcalendar import DateEntry

            popup = tk.Toplevel(self.window)
            popup.title("Fee Reminder Letter")
            popup.geometry("430x230")
            popup.resizable(False, False)
            popup.transient(self.window)
            popup.grab_set()

            frame = ttk.Frame(popup, padding=20)
            frame.pack(fill="both", expand=True)

            ttk.Label(
                frame,
                text="Generate Fee Reminder Letter",
                font=("Segoe UI", 14, "bold")
            ).pack(anchor="w", pady=(0, 12))

            ttk.Label(
                frame,
                text="Select letter date:"
            ).pack(anchor="w")

            date_picker = DateEntry(
                frame,
                width=18,
                date_pattern="yyyy-mm-dd"
            )
            date_picker.pack(anchor="w", pady=8)

            def generate_pdf():
                try:
                    import html
                    from tkinter import filedialog
                    from reportlab.lib import colors
                    from reportlab.lib.enums import TA_CENTER
                    from reportlab.lib.pagesizes import A4
                    from reportlab.lib.styles import (
                        getSampleStyleSheet, ParagraphStyle
                    )
                    from reportlab.lib.units import mm
                    from reportlab.platypus import (
                        SimpleDocTemplate, Paragraph, Spacer,
                        Table, TableStyle
                    )

                    letter_date = date_picker.get_date().isoformat()
                    student_id = str(self.selected_student_id)

                    student_row = self.students[
                        self.students["Student_ID"].astype(str).str.strip()
                        == student_id
                    ]
                    if student_row.empty:
                        raise ValueError("Student details could not be found.")

                    student = student_row.iloc[0]
                    student_name = str(student.get("Name", student_id))
                    guardian = str(
                        student.get("Father_Guardian", "Parent/Guardian")
                    ).strip() or "Parent/Guardian"

                    year_start = f"{self.selected_academic_year}-01-01"
                    year_end = f"{self.selected_academic_year}-12-31"
                    history = fee_records.get_student_fee_history(
                        student_id, start_date=year_start, end_date=year_end
                    )
                    outstanding = [
                        record for record in history
                        if Decimal(str(record.get("balance", "0"))) > 0
                    ]

                    if not outstanding:
                        messagebox.showinfo(
                            "No Outstanding Fee",
                            "This student has no outstanding fee records.",
                            parent=popup
                        )
                        return

                    total_balance = sum(
                        (
                            Decimal(str(record["balance"]))
                            for record in outstanding
                        ),
                        Decimal("0")
                    )

                    output = filedialog.asksaveasfilename(
                        parent=popup,
                        title="Save Fee Reminder Letter",
                        initialfile=f"Fee_Reminder_{student_id}_{letter_date}.pdf",
                        defaultextension=".pdf",
                        filetypes=[("PDF files", "*.pdf")]
                    )
                    if not output:
                        return

                    styles = getSampleStyleSheet()
                    title_style = ParagraphStyle(
                        "FeeReminderTitle",
                        parent=styles["Title"],
                        alignment=TA_CENTER,
                        textColor=colors.HexColor("#183153"),
                        fontSize=18,
                        spaceAfter=10
                    )
                    body_style = ParagraphStyle(
                        "FeeReminderBody",
                        parent=styles["BodyText"],
                        fontSize=10,
                        leading=16,
                        spaceAfter=8
                    )
                    cell_style = ParagraphStyle(
                        "FeeReminderCell",
                        parent=styles["BodyText"],
                        fontSize=8,
                        leading=11
                    )

                    safe = lambda value: html.escape(str(value))
                    story = [
                        Paragraph("FEE REMINDER", title_style),
                        Paragraph(
                            f"<b>Date:</b> {safe(letter_date)}",
                            styles["Normal"]
                        ),
                        Spacer(1, 8 * mm),
                        Paragraph(
                            f"Respected Mr. {safe(guardian)},",
                            body_style
                        ),
                        Paragraph(
                            "This is a courteous reminder from the "
                            "institution regarding the outstanding fee "
                            "balance for your child. The following fee "
                            "records are currently showing an unpaid balance:",
                            body_style
                        )
                    ]

                    table_data = [[
                        "Fee Month", "Total Fee (PKR)",
                        "Paid (PKR)", "Balance (PKR)", "Due Date"
                    ]]

                    for record in outstanding:
                        table_data.append([
                            Paragraph(safe(record["fee_month"]), cell_style),
                            f'{Decimal(str(record["total"])):,.2f}',
                            f'{Decimal(str(record["paid"])):,.2f}',
                            f'{Decimal(str(record["balance"])):,.2f}',
                            Paragraph(safe(record["due_date"]), cell_style)
                        ])

                    table = Table(
                        table_data,
                        colWidths=[27*mm, 34*mm, 30*mm, 34*mm, 25*mm],
                        repeatRows=1
                    )
                    table.setStyle(TableStyle([
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#183153")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, -1), 8),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                            colors.white, colors.HexColor("#F1F5F9")
                        ]),
                        ("ALIGN", (1, 1), (3, -1), "RIGHT"),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 6),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                        ("TOPPADDING", (0, 0), (-1, -1), 8),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 8)
                    ]))

                    story.extend([
                        table,
                        Spacer(1, 7 * mm),
                        Paragraph(
                            f"<b>Total Outstanding Amount: "
                            f"PKR {total_balance:,.2f}</b>",
                            body_style
                        ),
                        Paragraph(
                            "We kindly request you to arrange payment "
                            "of the outstanding amount at your convenience. "
                            "If you have already made the payment, please "
                            "contact the institution office so that our "
                            "records can be updated.",
                            body_style
                        ),
                        Paragraph(
                            "Thank you for your cooperation and continued "
                            "support.",
                            body_style
                        ),
                        Spacer(1, 12 * mm),
                        Paragraph(
                            "Regards,<br/>Administration Office",
                            body_style
                        ),
                        Spacer(1, 8 * mm),
                        Paragraph(
                            "Authorized Signature: ____________________",
                            styles["Normal"]
                        )
                    ])

                    doc = SimpleDocTemplate(
                        output,
                        pagesize=A4,
                        rightMargin=20*mm,
                        leftMargin=20*mm,
                        topMargin=18*mm,
                        bottomMargin=18*mm
                    )
                    doc.build(story)

                    messagebox.showinfo(
                        "Reminder Letter Generated",
                        f"Fee reminder PDF saved successfully:\n{output}",
                        parent=popup
                    )
                    popup.destroy()

                except Exception as exc:
                    messagebox.showerror(
                        "Reminder Letter Error",
                        str(exc),
                        parent=popup
                    )

            ttk.Button(
                frame,
                text="Generate Reminder PDF",
                command=generate_pdf
            ).pack(anchor="e", pady=(15, 0))

        except Exception as exc:
            messagebox.showerror(
                "Fee Reminder Error",
                str(exc),
                parent=self.window
            )

    def show_payment_history(self):
        if not self.selected_student_id:
            messagebox.showinfo(
                "Select Student",
                "Please select a student first.",
                parent=self.window
            )
            return

        student_id = str(self.selected_student_id)
        year_start = f"{self.selected_academic_year}-01-01"
        year_end = f"{self.selected_academic_year}-12-31"
        fee_history = fee_records.get_student_fee_history(
            student_id, start_date=year_start, end_date=year_end
        )
        payments = fee_records.list_fee_payments(student_id=student_id)
        selected_fee_ids = {int(fee["id"]) for fee in fee_history}
        payments = [
            payment for payment in payments
            if int(payment["fee_record_id"]) in selected_fee_ids
        ]

        if not fee_history:
            messagebox.showinfo(
                "No Fee History",
                "No monthly fee records found for this student.",
                parent=self.window
            )
            return

        student_rows = self.students[
            self.students["Student_ID"].astype(str).str.strip() == student_id
        ]
        student_name = (
            str(student_rows.iloc[0].get("Name", student_id))
            if not student_rows.empty else student_id
        )
        guardian = (
            str(student_rows.iloc[0].get("Father_Guardian", ""))
            if not student_rows.empty else ""
        )

        history_window = tk.Toplevel(self.window)
        theme = self.theme_colors
        window_bg = theme["window"]
        panel_bg = theme["panel"]
        header_bg = theme["header"]
        header_fg = theme["header_fg"]
        muted_fg = theme["muted"]
        soft_bg = "#E2E8F0" if window_bg == "#F1F5F9" else "#243449"
        soft_fg = "#1E293B" if window_bg == "#F1F5F9" else "#CBD5E1"
        transaction_bg = "#F8FAFC" if window_bg == "#F1F5F9" else "#1B2A40"
        border_color = "#CBD5E1" if window_bg == "#F1F5F9" else "#334155"
        history_window.title(f"Payment History - {student_name}")
        history_window.geometry("1050x760")
        history_window.minsize(800, 550)
        history_window.configure(bg=window_bg)

        header = tk.Frame(history_window, bg="#17365D", padx=20, pady=14)
        header.pack(fill="x")
        tk.Label(
            header, text="STUDENT PAYMENT HISTORY",
            bg=header_bg, fg=header_fg,
            font=("Segoe UI", 18, "bold")
        ).pack(anchor="w")
        tk.Label(
            header,
            text=f"{student_name}   |   ID: {student_id}   |   Guardian: {guardian}",
            bg=header_bg, fg=muted_fg,
            font=("Segoe UI", 10, "bold")
        ).pack(anchor="w", pady=(5, 0))

        outer = tk.Frame(history_window, bg=window_bg)
        outer.pack(fill="both", expand=True, padx=14, pady=14)

        canvas = tk.Canvas(outer, bg=window_bg, highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        content = tk.Frame(canvas, bg=window_bg)
        content.bind(
            "<Configure>",
            lambda event: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas_window = canvas.create_window(
            (0, 0), window=content, anchor="nw"
        )
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(canvas_window, width=event.width)
        )
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        photo_refs = []
        history_window._photo_refs = photo_refs
        payments_by_fee = {}
        for payment in payments:
            payments_by_fee.setdefault(int(payment["fee_record_id"]), []).append(payment)

        palette = ["#17365D", "#0F766E", "#5B4B8A", "#9A5B13"]
        status_colors = {
            "paid": ("#DCFCE7", "#166534"),
            "partial": ("#FFEDD5", "#C2410C"),
            "unpaid": ("#FEE2E2", "#B91C1C"),
            "overdue": ("#7F1D1D", "white")
        }

        for index, fee in enumerate(fee_history):
            month = str(fee.get("fee_month", "Unknown Month"))
            month_payments = payments_by_fee.get(int(fee["id"]), [])
            status = str(fee.get("payment_status", "Unpaid")).lower()
            due_status = str(fee.get("due_status", ""))
            if status == "paid":
                bg, fg = status_colors["paid"]
                status_label = "PAID"
            elif status == "partial":
                bg, fg = status_colors["partial"]
                status_label = "PARTIAL PAYMENT"
            elif due_status.lower() == "overdue":
                bg, fg = status_colors["overdue"]
                status_label = "UNPAID - OVERDUE"
            else:
                bg, fg = status_colors["unpaid"]
                status_label = "UNPAID"

            section = tk.Frame(
                content, bg=panel_bg, highlightthickness=1,
                highlightbackground=border_color
            )
            section.pack(fill="x", padx=8, pady=10)

            try:
                month_title = datetime.strptime(month, "%Y-%m").strftime("%B %Y").upper()
            except ValueError:
                month_title = month.upper()

            tk.Label(
                section,
                text=f"  {month_title}  |  MONTHLY FEE RECORD  ",
                bg=palette[index % len(palette)], fg="white",
                font=("Segoe UI", 14, "bold"),
                anchor="center", pady=12
            ).pack(fill="x")

            body = tk.Frame(section, bg=panel_bg, padx=18, pady=15)
            body.pack(fill="x")

            project_root = Path(__file__).resolve().parents[2]
            monthly_dir = project_root / "data" / "fee_verification_photos" / student_id
            monthly_photo = monthly_dir / f"{month}.jpg"
            metadata_path = monthly_dir / f"{month}.json"
            registered_photo = project_root / "data" / "faces" / f"{student_id}.jpg"

            photo_container = tk.Frame(body, bg=panel_bg)
            photo_container.pack(fill="x", pady=(0, 12))

            photo_label = tk.Label(
                photo_container, text="MONTHLY PHOTO\nNOT AVAILABLE",
                bg=soft_bg, fg=muted_fg,
                font=("Segoe UI", 9, "bold"),
                width=19, height=9
            )
            photo_label.pack(anchor="center")

            if monthly_photo.exists():
                try:
                    image = Image.open(monthly_photo).convert("RGB")
                    image.thumbnail((180, 165))
                    photo = ImageTk.PhotoImage(image)
                    photo_refs.append(photo)
                    photo_label.configure(image=photo, text="", width=180, height=165)
                except Exception:
                    pass

            capture_text = (
                "MONTHLY FACE VERIFICATION PHOTO"
                if monthly_photo.exists()
                else "MONTHLY SCAN NOT AVAILABLE"
            )
            if monthly_photo.exists() and metadata_path.exists():
                try:
                    import json
                    metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
                    captured_at = metadata.get("captured_at", "")
                    if captured_at:
                        captured_at = datetime.fromisoformat(captured_at).strftime(
                            "%d %B %Y | %I:%M %p"
                        )
                        capture_text += f"\nVerified: {captured_at}"
                except Exception:
                    pass

            tk.Label(
                photo_container, text=capture_text,
                bg=panel_bg, fg=muted_fg,
                font=("Segoe UI", 9, "bold"),
                justify="center"
            ).pack(anchor="center", pady=(6, 0))

            details = tk.Frame(body, bg=panel_bg)
            details.pack(fill="both", expand=True)

            tk.Label(
                details, text=f"{student_name}  |  {student_id}",
                bg=panel_bg, fg=header_fg,
                font=("Segoe UI", 12, "bold")
            ).pack(anchor="w", pady=(0, 8))

            tk.Label(
                details, text=f"Fee Name: {fee.get('fee_name', 'Monthly Fee')}",
                bg=panel_bg, fg=header_fg, font=("Segoe UI", 10)
            ).pack(anchor="w", pady=2)

            tk.Label(
                details,
                text=f"Total Fee: PKR {fee.get('total', fee.get('amount', '0'))}    "
                     f"Paid: PKR {fee.get('paid', '0')}    "
                     f"Balance: PKR {fee.get('balance', '0')}",
                bg=panel_bg, fg=header_fg,
                font=("Segoe UI", 10, "bold")
            ).pack(anchor="w", pady=5)

            tk.Label(
                details, text=status_label,
                bg=bg, fg=fg, padx=12, pady=6,
                font=("Segoe UI", 10, "bold")
            ).pack(anchor="w", pady=5)

            tk.Label(
                details,
                text=f"Due Date: {fee.get('due_date', '-')}   |   Due Status: {due_status}",
                bg=panel_bg, fg=muted_fg,
                font=("Segoe UI", 9)
            ).pack(anchor="w", pady=2)

            tk.Label(
                section, text="PAYMENT TRANSACTIONS",
                bg=soft_bg, fg=soft_fg,
                font=("Segoe UI", 9, "bold"),
                anchor="w", padx=18, pady=7
            ).pack(fill="x")

            if month_payments:
                for payment in month_payments:
                    transaction = tk.Frame(section, bg=transaction_bg, padx=18, pady=9)
                    transaction.pack(fill="x", padx=12, pady=4)
                    tk.Label(
                        transaction,
                        text=f"Payment Date: {payment.get('payment_date', '-')}    "
                             f"Amount: PKR {payment.get('amount', '0')}",
                        bg=transaction_bg, fg="#166534",
                        font=("Segoe UI", 10, "bold")
                    ).pack(anchor="w")
                    tk.Label(
                        transaction,
                        text=f"Method: {payment.get('payment_method', '-')}    "
                             f"Reference: {payment.get('reference', '-') or '-'}",
                        bg=transaction_bg, fg=header_fg,
                        font=("Segoe UI", 9)
                    ).pack(anchor="w", pady=(3, 0))
                    if payment.get("remarks"):
                        tk.Label(
                            transaction, text=f"Remarks: {payment['remarks']}",
                            bg=transaction_bg, fg=muted_fg,
                            font=("Segoe UI", 9)
                        ).pack(anchor="w", pady=(2, 0))
            else:
                tk.Label(
                    section, text="No payment received for this month.",
                    bg="#FEF2F2", fg="#B91C1C",
                    font=("Segoe UI", 10, "bold"),
                    anchor="w", padx=18, pady=12
                ).pack(fill="x", padx=12, pady=(4, 12))

        footer = tk.Frame(history_window, bg=soft_bg, padx=14, pady=9)
        footer.pack(fill="x")
        tk.Button(
            footer, text="CLOSE", command=history_window.destroy,
            bg="#334155", fg="white", activebackground="#1E293B",
            activeforeground="white", relief="flat",
            font=("Segoe UI", 10, "bold"), padx=22, pady=8
        ).pack(side="right")

        def _wheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind_all("<MouseWheel>", _wheel)
        history_window.bind(
            "<Destroy>",
            lambda event: canvas.unbind_all("<MouseWheel>")
            if event.widget == history_window else None
        )

    def show_audit_history(self):
        if not self.selected_student_id:
            messagebox.showinfo(
                "Select Student",
                "Please select a student first.",
                parent=self.window
            )
            return

        year_start = f"{self.selected_academic_year}-01-01"
        year_end = f"{self.selected_academic_year}-12-31"
        records = fee_records.get_student_fee_history(
            self.selected_student_id,
            start_date=year_start,
            end_date=year_end
        )

        record_ids = {r["id"] for r in records}
        audit = []

        for record_id in record_ids:
            audit.extend(
                fee_records.list_fee_audit_log(
                    record_type="student_fee",
                    record_id=record_id
                )
            )

        payments = fee_records.list_fee_payments(
            student_id=self.selected_student_id
        )
        payments = [
            payment for payment in payments
            if int(payment.get("fee_record_id", -1)) in record_ids
        ]
        for payment in payments:
            audit.extend(
                fee_records.list_fee_audit_log(
                    record_type="payment",
                    record_id=payment["id"]
                )
            )

        audit.sort(
            key=lambda x: x["changed_at"],
            reverse=True
        )

        self.show_table_window(
            "Fee Correction Audit",
            ("Date", "Action", "Reason", "Changed By"),
            [
                (
                    a["changed_at"],
                    a["action"],
                    a["reason"],
                    a["changed_by"]
                )
                for a in audit
            ]
        )

    def show_table_window(self, title, columns, rows):
        popup = tk.Toplevel(self.window)
        popup.title(title)
        popup.geometry("850x450")

        tree = ttk.Treeview(
            popup, columns=columns, show="headings"
        )

        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=150)

        for row in rows:
            tree.insert("", "end", values=row)

        tree.pack(fill="both", expand=True, padx=10, pady=10)


def open_fee_management(parent, current_user=None):
    if not is_admin(current_user):
        messagebox.showwarning(
            "Access Restricted",
            "Fee Management is available to Admin only.",
            parent=parent
        )
        return

    return FeeManagement(parent, current_user)
