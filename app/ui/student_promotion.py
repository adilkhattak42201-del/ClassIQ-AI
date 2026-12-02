import os
import shutil
import tempfile
import tkinter as tk
from pathlib import Path
from datetime import datetime
from tkinter import ttk, messagebox
from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parents[2]
BOOK = Path(os.environ.get("CLASSIQ_EXCEL_FILE", str(PROJECT_ROOT / "data" / "SMARTCLASS_AI.xlsx"))).resolve()

STUDENT_HEADERS = [
    "Student_ID", "Name", "Father_Guardian", "Course", "Batch",
    "Section", "Joining_Date", "Face_Registered", "Active"
]
HISTORY_HEADERS = [
    "Timestamp", "Student_ID", "Name",
    "Previous_Course", "Previous_Batch", "Previous_Section",
    "New_Course", "New_Batch", "New_Section",
    "Academic_Year", "Notes", "Result"
]
LOG_HEADERS = ["Timestamp", "User", "Action", "Result", "Details"]


def header_map(ws):
    return {
        str(ws.cell(1, c).value or "").strip(): c
        for c in range(1, ws.max_column + 1)
        if ws.cell(1, c).value is not None
    }


def save_promotion(student_id, course, batch, section, year, notes):
    student_id = str(student_id).strip().upper()
    course, batch, section = (str(v).strip() for v in (course, batch, section))
    year, notes = str(year).strip(), str(notes).strip()

    if not all((student_id, course, batch, section)):
        raise ValueError("Student ID, new Course, Batch aur Section required hain.")
    if not BOOK.exists():
        raise FileNotFoundError(f"Workbook nahi mili: {BOOK}")

    temp_path = None
    wb = None
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    try:
        wb = load_workbook(BOOK)

        if "01_Students" not in wb.sheetnames or "14_System_Log" not in wb.sheetnames:
            raise ValueError("01_Students ya 14_System_Log sheet missing hai.")

        ws = wb["01_Students"]
        cols = header_map(ws)
        missing = [h for h in STUDENT_HEADERS if h not in cols]
        if missing:
            raise ValueError("Student sheet columns missing: " + ", ".join(missing))

        row = None
        for r in range(2, ws.max_row + 1):
            value = ws.cell(r, cols["Student_ID"]).value
            if str(value or "").strip().upper() == student_id:
                row = r
                break
        if row is None:
            raise ValueError(f"Student {student_id} nahi mila.")

        name = str(ws.cell(row, cols["Name"]).value or "").strip()
        old_course = str(ws.cell(row, cols["Course"]).value or "").strip()
        old_batch = str(ws.cell(row, cols["Batch"]).value or "").strip()
        old_section = str(ws.cell(row, cols["Section"]).value or "").strip()

        if (
            course.casefold() == old_course.casefold()
            and batch.casefold() == old_batch.casefold()
            and section.casefold() == old_section.casefold()
        ):
            raise ValueError("New Course, Batch aur Section current values jaisi hi hain.")

        history_name = "16_Student_Promotion_History"
        if history_name in wb.sheetnames:
            hist = wb[history_name]
            headers = [
                str(hist.cell(1, c).value or "").strip()
                for c in range(1, len(HISTORY_HEADERS) + 1)
            ]
            if headers != HISTORY_HEADERS:
                raise ValueError("Promotion history sheet ke headers unexpected hain.")
        else:
            hist = wb.create_sheet(history_name)
            hist.append(HISTORY_HEADERS)

        log = wb["14_System_Log"]
        log_cols = header_map(log)
        missing_log = [h for h in LOG_HEADERS if h not in log_cols]
        if missing_log:
            raise ValueError("System log columns missing: " + ", ".join(missing_log))

        # Create the safety backup only after all read-only validations pass.
        backup_dir = PROJECT_ROOT / "backups" / "excel_workbooks"
        backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup = backup_dir / f"SMARTCLASS_AI_PRE_PROMOTION_{stamp}.xlsx"
        shutil.copy2(BOOK, backup)

        # Sirf current Course, Batch aur Section update honge.
        # Existing marks aur attendance sheets change nahi hongi.
        ws.cell(row, cols["Course"]).value = course
        ws.cell(row, cols["Batch"]).value = batch
        ws.cell(row, cols["Section"]).value = section

        history_record = [
            timestamp, student_id, name,
            old_course, old_batch, old_section,
            course, batch, section, year, notes, "Success"
        ]
        hist.append(history_record)

        details = (
            f"{student_id} - {name}; "
            f"{old_course}/{old_batch}/{old_section} -> "
            f"{course}/{batch}/{section}"
        )
        log_row = [""] * log.max_column
        for key, value in {
            "Timestamp": timestamp,
            "User": "Admin",
            "Action": "Student Promotion",
            "Result": "Success",
            "Details": details
        }.items():
            log_row[log_cols[key] - 1] = value
        log.append(log_row)

        fd, name_temp = tempfile.mkstemp(
            prefix="SMARTCLASS_PROMOTION_",
            suffix=".xlsx",
            dir=str(BOOK.parent)
        )
        os.close(fd)
        temp_path = Path(name_temp)

        wb.save(temp_path)
        wb.close()
        wb = None

        # Verify the temporary workbook before replacing the original.
        check = load_workbook(temp_path, read_only=True, data_only=True)
        try:
            check_ws = check["01_Students"]
            check_cols = header_map(check_ws)
            found = False
            for r in range(2, check_ws.max_row + 1):
                value = check_ws.cell(r, check_cols["Student_ID"]).value
                if str(value or "").strip().upper() == student_id:
                    found = (
                        str(check_ws.cell(r, check_cols["Course"]).value or "").strip() == course
                        and str(check_ws.cell(r, check_cols["Batch"]).value or "").strip() == batch
                        and str(check_ws.cell(r, check_cols["Section"]).value or "").strip() == section
                    )
                    break
            if not found or history_name not in check.sheetnames:
                raise ValueError("Temporary workbook verification failed.")
            hist_check = check[history_name]
            verified_headers = tuple(
                str(hist_check.cell(1, c).value or "").strip()
                for c in range(1, len(HISTORY_HEADERS) + 1)
            )
            if verified_headers != tuple(HISTORY_HEADERS):
                raise ValueError("Promotion history headers verification failed.")

            expected_history = tuple(
                str(value or "").strip() for value in history_record
            )
            history_found = any(
                tuple(str(value or "").strip() for value in record)
                == expected_history
                for record in hist_check.iter_rows(
                    min_row=2, max_col=len(HISTORY_HEADERS), values_only=True
                )
            )
            if not history_found:
                raise ValueError("Exact promotion history record verification failed.")
        finally:
            check.close()

        os.replace(temp_path, BOOK)
        temp_path = None

        return (
            f"Promotion saved for {student_id} - {name}.\n\n"
            f"Course: {old_course} -> {course}\n"
            f"Batch: {old_batch} -> {batch}\n"
            f"Section: {old_section} -> {section}\n\n"
            f"Backup: {backup.name}\nHistory: {history_name}"
        )

    finally:
        if wb is not None:
            wb.close()
        if temp_path is not None and temp_path.exists():
            try:
                temp_path.unlink()
            except OSError:
                pass


def open_student_promotion(parent, student_id, on_success=None):
    student_id = str(student_id or "").strip().upper()
    if not student_id:
        messagebox.showwarning("Select Student", "Pehle student select karo.", parent=parent)
        return

    if not BOOK.exists():
        messagebox.showerror("Promotion Error", f"Workbook nahi mili:\n{BOOK}", parent=parent)
        return

    try:
        wb = load_workbook(BOOK, read_only=True, data_only=True)
        try:
            ws = wb["01_Students"]
            cols = header_map(ws)
            for required in ("Student_ID", "Name", "Course", "Batch", "Section"):
                if required not in cols:
                    raise ValueError(f"Required column missing: {required}")

            current = None
            for r in range(2, ws.max_row + 1):
                value = ws.cell(r, cols["Student_ID"]).value
                if str(value or "").strip().upper() == student_id:
                    current = {
                        key: ws.cell(r, cols[key]).value
                        for key in ("Name", "Course", "Batch", "Section")
                    }
                    break
        finally:
            wb.close()
        if current is None:
            raise ValueError(f"Student {student_id} nahi mila.")
    except Exception as exc:
        messagebox.showerror("Promotion Error", str(exc), parent=parent)
        return

    win = tk.Toplevel(parent)
    win.title("Student Promotion")
    win.geometry("570x540")
    win.minsize(500, 500)
    win.transient(parent)

    ttk.Label(win, text="STUDENT PROMOTION", font=("Segoe UI", 16, "bold")).pack(pady=(18, 6))
    ttk.Label(win, text=f"{student_id} | {current['Name'] or ''}").pack(pady=(0, 10))

    ttk.Label(
        win,
        text=(
            f"Current Course: {current['Course'] or ''}\n"
            f"Current Batch: {current['Batch'] or ''}\n"
            f"Current Section: {current['Section'] or ''}"
        ),
        justify="left"
    ).pack(anchor="w", padx=28, pady=10)

    form = ttk.Frame(win, padding=20)
    form.pack(fill="x")

    variables = {
        "New Course *": tk.StringVar(),
        "New Batch *": tk.StringVar(),
        "New Section *": tk.StringVar(),
        "Academic Year (optional)": tk.StringVar(),
        "Notes (optional)": tk.StringVar()
    }
    for i, (label, var) in enumerate(variables.items()):
        ttk.Label(form, text=label).grid(row=i, column=0, sticky="w", pady=7, padx=(0, 12))
        ttk.Entry(form, textvariable=var).grid(row=i, column=1, sticky="ew", pady=7)
    form.columnconfigure(1, weight=1)

    ttk.Label(
        win,
        text="A backup and history record will be created before saving."
    ).pack(pady=8)

    buttons = ttk.Frame(win)
    buttons.pack(pady=12)

    def submit():
        course = variables["New Course *"].get().strip()
        batch = variables["New Batch *"].get().strip()
        section = variables["New Section *"].get().strip()
        if not all((course, batch, section)):
            messagebox.showwarning(
                "Missing Information",
                "New Course, Batch aur Section fill karo.",
                parent=win
            )
            return

        confirmed = messagebox.askyesno(
            "Confirm Promotion",
            f"Promote {student_id} - {current['Name']}?\n\n"
            f"Course: {current['Course'] or ''} -> {course}\n"
            f"Batch: {current['Batch'] or ''} -> {batch}\n"
            f"Section: {current['Section'] or ''} -> {section}\n\n"
            "Existing marks and attendance records will not be edited. Continue?",
            parent=win
        )
        if not confirmed:
            return

        try:
            result = save_promotion(
                student_id, course, batch, section,
                variables["Academic Year (optional)"].get(),
                variables["Notes (optional)"].get()
            )
        except Exception as exc:
            messagebox.showerror(
                "Promotion Failed",
                f"Promotion save nahi hui:\n\n{exc}",
                parent=win
            )
            return

        messagebox.showinfo("Promotion Complete", result, parent=win)
        if callable(on_success):
            try:
                on_success()
            except Exception as exc:
                messagebox.showwarning("Refresh Warning", str(exc), parent=win)
        win.destroy()

    ttk.Button(buttons, text="Confirm Promotion", command=submit).pack(side="left", padx=6)
    ttk.Button(buttons, text="Cancel", command=win.destroy).pack(side="left", padx=6)


def open_promotion_history(parent):
    """Display saved student promotion history with live text search."""
    if not BOOK.exists():
        messagebox.showerror(
            "Promotion History",
            f"Workbook nahi mili:\\n{BOOK}",
            parent=parent
        )
        return

    win = tk.Toplevel(parent)
    win.title("ClassIQ AI - Student Promotion History")
    win.geometry("1250x620")
    win.minsize(850, 420)
    win.transient(parent)

    win.configure(bg="#F3F6FB")

    ttk.Label(
        win,
        text="STUDENT PROMOTION HISTORY",
        font=("Segoe UI", 16, "bold")
    ).pack(anchor="w", padx=16, pady=(14, 3))

    ttk.Label(
        win,
        text="Previous aur new class placement records dekhein; search kisi bhi field se karein.",
        font=("Segoe UI", 9)
    ).pack(anchor="w", padx=16, pady=(0, 10))

    search_frame = ttk.Frame(win, padding=(12, 0, 12, 8))
    search_frame.pack(fill="x")

    ttk.Label(search_frame, text="Search:").pack(side="left", padx=(0, 8))
    search_var = tk.StringVar()
    search_entry = ttk.Entry(
        search_frame, textvariable=search_var, width=42
    )
    search_entry.pack(side="left", fill="x", expand=True)

    table_frame = ttk.Frame(win, padding=(12, 0, 12, 8))
    table_frame.pack(fill="both", expand=True)

    columns = tuple(HISTORY_HEADERS)
    tree = ttk.Treeview(
        table_frame,
        columns=columns,
        show="headings",
        height=16
    )

    for col in columns:
        tree.heading(col, text=col.replace("_", " "))
        width = 115
        if col in ("Timestamp", "Academic_Year", "Student_ID"):
            width = 145 if col == "Timestamp" else 110
        elif col in ("Name", "Notes"):
            width = 180 if col == "Notes" else 150
        tree.column(col, width=width, minwidth=85, anchor="w", stretch=False)

    vertical = ttk.Scrollbar(
        table_frame, orient="vertical", command=tree.yview
    )
    horizontal = ttk.Scrollbar(
        table_frame, orient="horizontal", command=tree.xview
    )
    tree.configure(
        yscrollcommand=vertical.set,
        xscrollcommand=horizontal.set
    )

    tree.grid(row=0, column=0, sticky="nsew")
    vertical.grid(row=0, column=1, sticky="ns")
    horizontal.grid(row=1, column=0, sticky="ew")
    table_frame.rowconfigure(0, weight=1)
    table_frame.columnconfigure(0, weight=1)

    status_var = tk.StringVar(value="Loading promotion history...")
    ttk.Label(
        win, textvariable=status_var, anchor="w"
    ).pack(fill="x", padx=16, pady=(0, 10))

    records = []

    try:
        wb = load_workbook(BOOK, read_only=True, data_only=True)
        try:
            sheet_name = "16_Student_Promotion_History"
            if sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                actual_headers = [
                    str(ws.cell(1, c).value or "").strip()
                    for c in range(1, len(HISTORY_HEADERS) + 1)
                ]
                if actual_headers != HISTORY_HEADERS:
                    raise ValueError(
                        "Promotion history sheet ke headers expected format se match nahi karte."
                    )

                for values in ws.iter_rows(
                    min_row=2,
                    max_col=len(HISTORY_HEADERS),
                    values_only=True
                ):
                    if not any(value is not None for value in values):
                        continue
                    records.append(tuple(
                        "" if value is None else str(value)
                        for value in values
                    ))
        finally:
            wb.close()
    except Exception as exc:
        win.destroy()
        messagebox.showerror(
            "Promotion History Error",
            f"History load nahi ho saki:\\n\\n{exc}",
            parent=parent
        )
        return

    records.sort(key=lambda row: row[0], reverse=True)

    def refresh_rows(*_):
        query = search_var.get().strip().casefold()
        tree.delete(*tree.get_children())
        shown = 0

        for record in records:
            searchable = " ".join(record).casefold()
            if query and query not in searchable:
                continue
            tree.insert("", "end", values=record)
            shown += 1

        status_var.set(
            f"Records shown: {shown} / {len(records)}"
            if records else
            "Abhi koi promotion record nahi hai. Pehli successful promotion ke baad records yahan nazar aayenge."
        )

    search_var.trace_add("write", refresh_rows)
    refresh_rows()
    search_entry.focus_set()
