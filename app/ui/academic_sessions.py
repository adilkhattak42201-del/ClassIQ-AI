import os
import shutil
import tempfile
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import datetime, date
from openpyxl import load_workbook


PROJECT_ROOT = Path(__file__).resolve().parents[2]
BOOK = Path(os.environ.get("CLASSIQ_EXCEL_FILE", str(PROJECT_ROOT / "data" / "SMARTCLASS_AI.xlsx"))).resolve()
BACKUP_DIR = PROJECT_ROOT / "backups" / "excel_workbooks"
SHEET_NAME = "17_Academic_Sessions"

HEADERS = [
    "Session_ID",
    "Session_Name",
    "Start_Date",
    "End_Date",
    "Status",
    "Notes",
    "Created_At",
    "Updated_At",
]

STATUSES = ("Active", "Completed", "Archived")


def _date_value(value):
    """Convert a supported date input into YYYY-MM-DD."""
    value = str(value or "").strip()
    if not value:
        raise ValueError("Start Date aur End Date dono required hain.")

    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass

    raise ValueError(
        f"Invalid date: {value}\n"
        "Date format YYYY-MM-DD use karo, example 2026-10-18."
    )


def _read_sessions():
    """Read session records without changing the workbook."""
    if not BOOK.exists():
        raise FileNotFoundError(f"Workbook nahi mili:\n{BOOK}")

    wb = load_workbook(BOOK, read_only=True, data_only=True)
    try:
        if SHEET_NAME not in wb.sheetnames:
            return []

        ws = wb[SHEET_NAME]
        actual_headers = [cell.value for cell in ws[1]]
        if actual_headers != HEADERS:
            raise ValueError(
                f"{SHEET_NAME} ke columns expected format se match nahi karte."
            )

        return [
            list(row)
            for row in ws.iter_rows(min_row=2, values_only=True)
            if any(value is not None for value in row)
        ]
    finally:
        wb.close()


def _save_session(session_id, name, start_date, end_date, status, notes, set_current_year=False):
    """Safely create or update one session record."""
    if not BOOK.exists():
        return False, f"Workbook nahi mili:\n{BOOK}"

    name = name.strip()
    notes = notes.strip()

    if not name:
        return False, "Session Name required hai."

    try:
        start = _date_value(start_date)
        end = _date_value(end_date)
    except ValueError as exc:
        return False, str(exc)

    if end < start:
        return False, "End Date, Start Date se pehle nahi ho sakti."

    if status not in STATUSES:
        return False, "Valid session status select karo."

    temp_path = None
    wb = None

    try:
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup_path = BACKUP_DIR / f"SMARTCLASS_AI_PRE_SESSION_{timestamp}.xlsx"

        shutil.copy2(BOOK, backup_path)

        wb = load_workbook(BOOK)
        if "01_Students" not in wb.sheetnames:
            raise ValueError("Required sheet 01_Students workbook mein nahi hai.")
        if "14_System_Log" not in wb.sheetnames:
            raise ValueError("Required sheet 14_System_Log workbook mein nahi hai.")

        if SHEET_NAME in wb.sheetnames:
            ws = wb[SHEET_NAME]
            if [cell.value for cell in ws[1]] != HEADERS:
                raise ValueError(
                    f"{SHEET_NAME} already exists but its headers differ. "
                    "Workbook ko modify nahi kiya gaya."
                )
        else:
            ws = wb.create_sheet(SHEET_NAME)
            ws.append(HEADERS)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = "A1:F1"
            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        target_row = None

        if session_id:
            for row_num in range(2, ws.max_row + 1):
                if str(ws.cell(row_num, 1).value or "").strip() == session_id:
                    target_row = row_num
                    break
            if target_row is None:
                raise ValueError("Selected session record nahi mila.")

        else:
            for row_num in range(2, ws.max_row + 1):
                existing_id = ws.cell(row_num, 1).value
                existing_name = str(ws.cell(row_num, 2).value or "").strip().casefold()
                if existing_name == name.casefold():
                    raise ValueError("Is naam ka session pehle se maujood hai.")

            target_row = ws.max_row + 1
            session_id = f"SES-{datetime.now().strftime('%Y%m%d%H%M%S%f')}"

        # Prevent multiple Active sessions without silently changing history.
        if status == "Active":
            for row_num in range(2, ws.max_row + 1):
                if row_num == target_row:
                    continue
                other_status = str(ws.cell(row_num, 5).value or "").strip()
                if other_status == "Active":
                    other_name = str(ws.cell(row_num, 2).value or "").strip()
                    raise ValueError(
                        "Only one academic session can be Active at a time. "
                        f"'{other_name}' is already Active. "
                        "Update that session to Completed or Archived first."
                    )

        if target_row >= 2 and ws.cell(target_row, 1).value:
            created_at = ws.cell(target_row, 7).value or now
        else:
            created_at = now

        values = [
            session_id,
            name,
            start.isoformat(),
            end.isoformat(),
            status,
            notes,
            created_at,
            now,
        ]

        for col, value in enumerate(values, start=1):
            ws.cell(target_row, col).value = value

        # Update the current academic year only when the admin explicitly opts in.
        if set_current_year:
            if "13_Settings" not in wb.sheetnames:
                raise ValueError("Required sheet 13_Settings workbook mein nahi hai.")

            settings_ws = wb["13_Settings"]
            settings_headers = [cell.value for cell in settings_ws[1]]
            if settings_headers[:2] != ["Setting", "Value"]:
                raise ValueError("13_Settings ke headers expected format se match nahi karte.")

            year_row = None
            for row_num in range(2, settings_ws.max_row + 1):
                if str(settings_ws.cell(row_num, 1).value or "").strip() == "Academic_Year":
                    year_row = row_num
                    break

            if year_row is None:
                year_row = settings_ws.max_row + 1
                settings_ws.cell(year_row, 1).value = "Academic_Year"

            settings_ws.cell(year_row, 2).value = str(start.year)

        log_ws = wb["14_System_Log"]
        log_headers = [cell.value for cell in log_ws[1]]
        required_log_headers = ["Timestamp", "User", "Action", "Result", "Details"]

        if log_headers[:5] != required_log_headers:
            raise ValueError(
                "System Log headers expected format se match nahi karte. "
                "Workbook ko modify nahi kiya gaya."
            )

        action = "Academic Session Created" if created_at == now else "Academic Session Updated"
        log_ws.append([
            now,
            "Admin",
            action,
            "Success",
            f"{session_id} | {name} | {status}",
        ])

        fd, temp_name = tempfile.mkstemp(
            prefix="classiq_sessions_",
            suffix=".xlsx",
            dir=str(BOOK.parent),
        )
        os.close(fd)
        temp_path = Path(temp_name)

        wb.save(temp_path)
        wb.close()
        wb = None

        # Verify the temporary workbook before replacing the original.
        check = load_workbook(temp_path, read_only=True, data_only=True)
        try:
            if SHEET_NAME not in check.sheetnames:
                raise ValueError("Saved workbook verification failed: session sheet missing.")

            check_ws = check[SHEET_NAME]
            found = False
            for row in check_ws.iter_rows(min_row=2, values_only=True):
                if row and str(row[0] or "") == session_id:
                    if str(row[1]) != name or str(row[4]) != status:
                        raise ValueError("Saved session values failed verification.")
                    found = True
                    break

            if not found:
                raise ValueError("Saved session record failed verification.")

            if "01_Students" not in check.sheetnames or "08_Marks" not in check.sheetnames:
                raise ValueError("Workbook verification failed: existing sheets missing.")
        finally:
            check.close()

        os.replace(temp_path, BOOK)
        temp_path = None
        return True, f"Session {name} successfully save ho gaya.\nBackup: {backup_path.name}"

    except PermissionError:
        return False, "Workbook Excel mein open ho sakti hai. Excel band karke dobara try karo."
    except Exception as exc:
        return False, f"Session save nahi hua:\n{exc}"
    finally:
        if wb is not None:
            wb.close()
        if temp_path is not None:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass


def open_academic_sessions(parent=None):
    """Open ClassIQ AI Academic Session Management."""
    window = tk.Toplevel(parent) if parent is not None else tk.Tk()
    window.title("ClassIQ AI - Academic Session Management")
    # Fit the window to the available screen while preserving a usable minimum size.
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    window_width = min(1120, max(760, screen_width - 60))
    window_height = min(700, max(520, screen_height - 100))
    window.geometry(f"{window_width}x{window_height}")
    window.minsize(min(760, screen_width - 30), min(520, screen_height - 60))
    window.configure(bg="#F4F7FB")

    # Consistent modern styling for ttk widgets
    ui_style = ttk.Style(window)
    try:
        ui_style.theme_use("clam")
    except tk.TclError:
        pass

    ui_style.configure(
        "Treeview",
        background="#FFFFFF",
        foreground="#24364B",
        fieldbackground="#FFFFFF",
        font=("Segoe UI", 9),
        rowheight=30,
        borderwidth=0,
    )
    ui_style.configure(
        "Treeview.Heading",
        background="#17365D",
        foreground="#FFFFFF",
        font=("Segoe UI", 9, "bold"),
        padding=(8, 10),
        relief="flat",
    )
    ui_style.map(
        "Treeview",
        background=[("selected", "#D7E8FA")],
        foreground=[("selected", "#17365D")],
    )
    ui_style.configure(
        "TCombobox",
        padding=5,
        font=("Segoe UI", 10),
    )
    ui_style.configure(
        "TButton",
        font=("Segoe UI", 9, "bold"),
        padding=(10, 7),
    )

    outer = tk.Frame(window, bg="#F4F7FB", padx=14, pady=8)
    outer.pack(fill="both", expand=True)

    # Professional application banner
    banner = tk.Frame(outer, bg="#17365D", padx=18, pady=9)
    banner.pack(fill="x", pady=(0, 8))

    tk.Label(
        banner,
        text="CLASSIQ AI  /  ACADEMIC ADMINISTRATION",
        font=("Segoe UI", 9, "bold"),
        bg="#17365D",
        fg="#BBD7F4",
    ).pack(anchor="w")

    tk.Label(
        banner,
        text="Academic Session Management",
        font=("Segoe UI", 21, "bold"),
        bg="#17365D",
        fg="#FFFFFF",
    ).pack(anchor="w", pady=(5, 3))

    tk.Label(
        banner,
        text="Manage academic years and preserve historical student records.",
        font=("Segoe UI", 10),
        bg="#17365D",
        fg="#E2EAF5",
    ).pack(anchor="w")

    tk.Frame(outer, bg="#3B82F6", height=3).pack(
        fill="x", pady=(0, 6)
    )

    # Read-only indicator showing the currently active academic session.
    active_session_var = tk.StringVar(value="Checking active session...")

    active_session_banner = tk.Frame(
        outer, bg="#E8F2FF", highlightbackground="#B7D2F0",
        highlightthickness=1, padx=10, pady=5
    )
    active_session_banner.pack(fill="x", pady=(0, 7))

    tk.Label(
        active_session_banner,
        text="CURRENT ACADEMIC SESSION",
        font=("Segoe UI", 8, "bold"),
        bg="#E8F2FF",
        fg="#315A85",
    ).pack(anchor="w")

    active_session_label = tk.Label(
        active_session_banner,
        textvariable=active_session_var,
        font=("Segoe UI", 10, "bold"),
        bg="#E8F2FF",
        fg="#17365D",
        anchor="w",
        justify="left",
        wraplength=950,
    )
    active_session_label.pack(fill="x", pady=(3, 0))

    form = tk.LabelFrame(
        outer, text="Session Details", bg="#FFFFFF", fg="#183153",
        padx=10, pady=7, font=("Segoe UI", 10, "bold")
    )
    form.pack(fill="x", pady=(0, 7))

    session_id_var = tk.StringVar()
    name_var = tk.StringVar()
    start_var = tk.StringVar()
    end_var = tk.StringVar()
    status_var = tk.StringVar(value="Active")
    notes_var = tk.StringVar()
    set_current_year_var = tk.BooleanVar(value=False)

    fields = [
        ("Session Name", name_var),
        ("Start Date (YYYY-MM-DD)", start_var),
        ("End Date (YYYY-MM-DD)", end_var),
        ("Notes", notes_var),
    ]

    for index, (label, variable) in enumerate(fields):
        col = index % 2
        row = index // 2
        cell = tk.Frame(form, bg="#FFFFFF")
        cell.grid(row=row, column=col, sticky="ew", padx=8, pady=3)
        tk.Label(
            cell, text=label, bg="#FFFFFF", fg="#334155",
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w")
        tk.Entry(
            cell, textvariable=variable, font=("Segoe UI", 10),
            relief="solid", bd=1
        ).pack(fill="x", ipady=3, pady=(2, 0))

    form.columnconfigure(0, weight=1)
    form.columnconfigure(1, weight=1)

    status_frame = tk.Frame(form, bg="#FFFFFF")
    status_frame.grid(row=2, column=0, sticky="ew", padx=8, pady=3)
    tk.Label(
        status_frame, text="Status", bg="#FFFFFF", fg="#334155",
        font=("Segoe UI", 9, "bold")
    ).pack(anchor="w")
    ttk.Combobox(
        status_frame, textvariable=status_var, values=STATUSES,
        state="readonly", width=20
    ).pack(anchor="w", pady=(3, 0))

    tk.Checkbutton(
        form,
        text="After saving, set this session's start year as the current Academic Year",
        variable=set_current_year_var,
        bg="#FFFFFF",
        fg="#334155",
        activebackground="#FFFFFF",
        font=("Segoe UI", 9),
        wraplength=480,
        justify="left",
    ).grid(row=3, column=0, columnspan=2, sticky="w", padx=8, pady=(2, 0))

    # Search and status filters: display-only, no workbook edits.
    filter_frame = tk.Frame(outer, bg="#F4F7FB")
    filter_frame.pack(fill="x", pady=(0, 6))

    search_var = tk.StringVar()
    status_filter_var = tk.StringVar(value="All Statuses")

    tk.Label(
        filter_frame, text="SEARCH SESSIONS",
        bg="#F4F7FB", fg="#334155",
        font=("Segoe UI", 9, "bold")
    ).pack(side="left", padx=(0, 8))

    search_entry = ttk.Entry(
        filter_frame, textvariable=search_var, font=("Segoe UI", 10)
    )
    search_entry.pack(side="left", fill="x", expand=True, padx=(0, 12))

    tk.Label(
        filter_frame, text="STATUS",
        bg="#F4F7FB", fg="#334155",
        font=("Segoe UI", 9, "bold")
    ).pack(side="left", padx=(0, 8))

    status_filter = ttk.Combobox(
        filter_frame,
        textvariable=status_filter_var,
        values=("All Statuses",) + tuple(STATUSES),
        state="readonly",
        width=16,
    )
    status_filter.pack(side="left")

    columns = HEADERS
    # Reserve the bottom action-button row before allocating space to the table.
    buttons = tk.Frame(outer, bg="#F4F7FB")
    buttons.pack(side="bottom", fill="x", pady=(6, 0))

    table_frame = tk.Frame(outer, bg="#FFFFFF")
    table_frame.pack(side="top", fill="both", expand=True)

    tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings",
    height=8,
)
    tree.tag_configure("even", background="#FFFFFF")
    tree.tag_configure("odd", background="#F0F5FB")
    for column in columns:
        tree.heading(column, text=column.replace("_", " "))
        tree.column(column, width=125, minwidth=85, anchor="w")
    tree.column("Session_ID", width=190)
    tree.column("Session_Name", width=170)
    tree.column("Notes", width=190)

    ybar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
    xbar = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
    tree.grid(row=0, column=0, sticky="nsew")
    ybar.grid(row=0, column=1, sticky="ns")
    xbar.grid(row=1, column=0, sticky="ew")
    table_frame.rowconfigure(0, weight=1)
    table_frame.columnconfigure(0, weight=1)

    def refresh():
        tree.delete(*tree.get_children())
        try:
            records = _read_sessions()

            # Filter visible rows only. Workbook records remain unchanged.
            search_text = search_var.get().strip().casefold()
            selected_status = status_filter_var.get()
            visible_records = []

            for record in records:
                searchable_text = " ".join(
                    "" if value is None else
                    value.strftime("%Y-%m-%d")
                    if isinstance(value, (datetime, date)) else str(value)
                    for value in record
                ).casefold()

                status_matches = (
                    selected_status == "All Statuses"
                    or str(record[4] or "").strip() == selected_status
                )
                search_matches = (
                    not search_text or search_text in searchable_text
                )

                if status_matches and search_matches:
                    visible_records.append(record)

            active_records = [
                record for record in records
                if str(record[4] or "").strip().casefold() == "active"
            ]

            if len(active_records) == 1:
                active = active_records[0]
                session_name = str(active[1] or "Unnamed session").strip()

                def display_date(value):
                    if isinstance(value, (datetime, date)):
                        return value.strftime("%Y-%m-%d")
                    return str(value or "").strip()

                start_date = display_date(active[2])
                end_date = display_date(active[3])
                date_range = (
                    f"{start_date} to {end_date}"
                    if start_date and end_date
                    else "Dates not fully specified"
                )

                active_session_var.set(
                    f"Active: {session_name}  |  {date_range}"
                )
                active_session_banner.configure(
                    bg="#E8F7EE", highlightbackground="#9BD5AF"
                )
                active_session_label.configure(
                    bg="#E8F7EE", fg="#17643A"
                )

            elif len(active_records) == 0:
                active_session_var.set(
                    "No active academic session. Select a session and set its status to Active."
                )
                active_session_banner.configure(
                    bg="#FFF5E5", highlightbackground="#E8C98B"
                )
                active_session_label.configure(
                    bg="#FFF5E5", fg="#895B12"
                )

            else:
                active_session_var.set(
                    f"Warning: {len(active_records)} active sessions found. "
                    "Please review session statuses."
                )
                active_session_banner.configure(
                    bg="#FDECEC", highlightbackground="#E5A4A4"
                )
                active_session_label.configure(
                    bg="#FDECEC", fg="#A12626"
                )

            for row_index, record in enumerate(reversed(visible_records)):
                tree.insert(
                    "",
                    "end",
                    values=[
                        "" if value is None else
                        value.strftime("%Y-%m-%d")
                        if isinstance(value, (datetime, date)) else str(value)
                        for value in record
                    ],
                    tags=("even" if row_index % 2 == 0 else "odd",),
                )
        except Exception as exc:
            messagebox.showerror("Load Error", str(exc), parent=window)

    def clear_form():
        session_id_var.set("")
        name_var.set("")
        start_var.set("")
        end_var.set("")
        status_var.set("Active")
        notes_var.set("")
        for item in tree.selection():
            tree.selection_remove(item)

    def select_record(_event=None):
        selected = tree.selection()
        if not selected:
            return
        values = tree.item(selected[0], "values")
        session_id_var.set(values[0])
        name_var.set(values[1])
        start_var.set(values[2])
        end_var.set(values[3])
        status_var.set(values[4])
        notes_var.set(values[5])

    def save():
        existing_id = session_id_var.get().strip()
        if existing_id:
            prompt = (
                "Selected session update karna hai? Existing marks aur attendance "
                "modify nahi honge."
            )
        else:
            prompt = "Naya academic session create karna hai?"

        if not messagebox.askyesno("Confirm Session Save", prompt, parent=window):
            return

        ok, message = _save_session(
            existing_id,
            name_var.get(),
            start_var.get(),
            end_var.get(),
            status_var.get(),
            notes_var.get(),
            set_current_year=set_current_year_var.get(),
        )
        if ok:
            messagebox.showinfo("Success", message, parent=window)

            # Clear the form after a successful save.
            clear_form()

            # Reset filters so the newly saved session is visible.
            search_var.set("")
            status_filter_var.set("All Statuses")

            # Refresh after Tkinter finishes updating the widgets.
            window.after_idle(refresh)

        else:
            messagebox.showerror("Session Error", message, parent=window)
    tree.bind("<<TreeviewSelect>>", select_record)

    tk.Button(
        buttons, text="Create / Update Session", command=save,
        bg="#1769AA", fg="white", relief="flat", padx=16, pady=9,
        cursor="hand2", font=("Segoe UI", 10, "bold")
    ).pack(side="left")

    tk.Button(
        buttons, text="New / Clear", command=clear_form,
        bg="#64748B", fg="white", relief="flat", padx=16, pady=9,
        cursor="hand2", font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(8, 0))

    tk.Button(
        buttons, text="Refresh", command=refresh,
        bg="#0F766E", fg="white", relief="flat", padx=16, pady=9,
        cursor="hand2", font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(8, 0))

    tk.Button(
        buttons, text="Close", command=window.destroy,
        bg="#475569", fg="white", relief="flat", padx=16, pady=9,
        cursor="hand2", font=("Segoe UI", 10, "bold")
    ).pack(side="right")

    search_entry.bind("<KeyRelease>", lambda _event: refresh())
    status_filter.bind("<<ComboboxSelected>>", lambda _event: refresh())

    refresh()
    return window
