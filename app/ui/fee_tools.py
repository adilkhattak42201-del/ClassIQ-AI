"""ClassIQ AI - Fee Tools.

Three windows that sit on top of Fee Management:
  * Fee Overview      - billed / collected / outstanding, monthly chart
  * Create Fees       - create one month's fee for a whole class in one click
  * Defaulters List   - everybody who still owes fee, with export

Money is always calculated with Decimal through app.security.fee_extras.
"""

import calendar
import csv
from datetime import date, datetime
from decimal import Decimal
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd

from app.security import fee_records, fee_extras

BG = "#0B1220"
PANEL = "#111C2E"
CARD = "#142238"
INPUT = "#1E3350"
TEXT = "#E2E8F0"
MUTED = "#94A3B8"
ACCENT = "#38BDF8"
GOOD = "#22C55E"
WARN = "#F59E0B"
BAD = "#EF4444"

MONTH_NAMES = list(calendar.month_name)[1:]


# =============================================================
# helpers
# =============================================================

def _text(value):
    try:
        if value is None or pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    return "" if text.lower() in ("nan", "nat", "none") else text


def money(value):
    return f"PKR {Decimal(str(value)):,.2f}"


def student_list(fee_manager):
    """Students of the selected academic year, as simple dicts."""
    frame = getattr(fee_manager, "students", None)
    if frame is None or not hasattr(frame, "iterrows"):
        return []
    result = []
    for _, row in frame.iterrows():
        sid = _text(row.get("Student_ID", ""))
        if not sid:
            continue
        active = _text(row.get("Active", "YES")).upper()
        if active in ("NO", "FALSE", "0", "INACTIVE"):
            continue
        result.append({
            "id": sid,
            "name": _text(row.get("Name", "")),
            "course": _text(row.get("Course", "")),
            "batch": _text(row.get("Batch", "")),
            "section": _text(row.get("Section", "")),
        })
    result.sort(key=lambda item: item["id"].upper())
    return result


def _setup_style(window):
    style = ttk.Style(window)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure(
        "FeeTool.Treeview", background=PANEL, foreground=TEXT,
        fieldbackground=PANEL, rowheight=30, borderwidth=0,
        font=("Segoe UI", 9)
    )
    style.configure(
        "FeeTool.Treeview.Heading", background="#1E3A5F",
        foreground="#FFFFFF", font=("Segoe UI", 9, "bold"), padding=7
    )
    style.map(
        "FeeTool.Treeview",
        background=[("selected", "#2563EB")],
        foreground=[("selected", "#FFFFFF")]
    )
    style.configure(
        "FeeTool.TCombobox", fieldbackground=INPUT, background=INPUT,
        foreground="#FFFFFF", arrowcolor="#FFFFFF", padding=5
    )
    style.map(
        "FeeTool.TCombobox",
        fieldbackground=[("readonly", INPUT)],
        foreground=[("readonly", "#FFFFFF")]
    )


def _button(parent, text, command, color="#334155"):
    return tk.Button(
        parent, text=text, command=command, bg=color, fg="#FFFFFF",
        activebackground=color, activeforeground="#FFFFFF",
        relief="flat", bd=0, padx=14, pady=8, cursor="hand2",
        font=("Segoe UI", 9, "bold")
    )


def _label(parent, text, muted=False, size=9, bold=True):
    return tk.Label(
        parent, text=text, bg=parent["bg"],
        fg=MUTED if muted else TEXT,
        font=("Segoe UI", size, "bold" if bold else "normal")
    )


def _combo(parent, values, width=16):
    return ttk.Combobox(
        parent, values=list(values), width=width, state="readonly",
        style="FeeTool.TCombobox"
    )


def _open_window(fee_manager, title, size):
    window = tk.Toplevel(fee_manager.window)
    window.title(title)
    window.geometry(size)
    window.minsize(900, 560)
    window.configure(bg=BG)
    _setup_style(window)
    return window


def _header(window, title, subtitle):
    bar = tk.Frame(window, bg=BG)
    bar.pack(fill="x", padx=24, pady=(18, 8))
    left = tk.Frame(bar, bg=BG)
    left.pack(side="left")
    tk.Label(left, text=title, bg=BG, fg="#FFFFFF",
             font=("Segoe UI", 20, "bold")).pack(anchor="w")
    tk.Label(left, text=subtitle, bg=BG, fg=MUTED,
             font=("Segoe UI", 10)).pack(anchor="w", pady=(3, 0))
    _button(bar, "Close", window.destroy, "#475569").pack(side="right")
    return bar


def _make_table(parent, columns, widths, height=10):
    frame = tk.Frame(parent, bg=PANEL)
    tree = ttk.Treeview(
        frame, columns=columns, show="headings", height=height,
        style="FeeTool.Treeview"
    )
    for column in columns:
        tree.heading(column, text=column)
        tree.column(column, width=widths.get(column, 100), minwidth=60,
                    anchor="w" if column in ("Student", "Name") else "center")
    y_scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
    frame.grid_rowconfigure(0, weight=1)
    frame.grid_columnconfigure(0, weight=1)
    tree.grid(row=0, column=0, sticky="nsew")
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")
    return frame, tree


def _kpi_card(parent, title, accent):
    card = tk.Frame(parent, bg=CARD)
    card.pack(side="left", fill="both", expand=True, padx=(0, 10))
    tk.Frame(card, bg=accent, height=4).pack(fill="x")
    tk.Label(card, text=title, bg=CARD, fg=MUTED,
             font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=14, pady=(10, 2))
    value = tk.Label(card, text="-", bg=CARD, fg="#FFFFFF",
                     font=("Segoe UI", 17, "bold"))
    value.pack(anchor="w", padx=14, pady=(0, 12))
    return value


# =============================================================
# 1) FEE OVERVIEW
# =============================================================

def open_fee_overview(fee_manager):
    year = str(fee_manager.selected_academic_year)
    window = _open_window(fee_manager, f"Fee Overview - {year}", "1150x760")
    _header(window, "Fee Overview",
            f"Academic year {year}: what was billed, collected and is still due")

    try:
        data = fee_extras.year_overview(year)
    except Exception as exc:
        messagebox.showerror("Fee Overview", f"Could not read fee data.\n\n{exc}",
                             parent=window)
        return window

    cards = tk.Frame(window, bg=BG)
    cards.pack(fill="x", padx=24, pady=(4, 10))
    billed = _kpi_card(cards, "TOTAL BILLED", "#2563EB")
    collected = _kpi_card(cards, "COLLECTED", GOOD)
    outstanding = _kpi_card(cards, "STILL DUE", BAD)
    rate = _kpi_card(cards, "COLLECTION RATE", ACCENT)
    overdue = _kpi_card(cards, "OVERDUE STUDENTS", WARN)

    billed.config(text=money(data["billed"]))
    collected.config(text=money(data["collected"]), fg=GOOD)
    outstanding.config(text=money(data["outstanding"]),
                       fg=BAD if data["outstanding"] > 0 else GOOD)
    rate.config(text="-" if data["rate"] is None else f"{data['rate']:.1f}%")
    overdue.config(text=str(data["overdue_students"]))

    body = tk.Frame(window, bg=BG)
    body.pack(fill="both", expand=True, padx=24, pady=(0, 18))

    chart_box = tk.Frame(body, bg=PANEL)
    chart_box.pack(side="left", fill="both", expand=True, padx=(0, 10))
    _label(chart_box, "BILLED VS COLLECTED BY MONTH", muted=True, size=8).pack(
        anchor="w", padx=14, pady=(12, 0))
    chart_frame = tk.Frame(chart_box, bg=PANEL)
    chart_frame.pack(fill="both", expand=True, padx=8, pady=8)

    if data["records"] == 0:
        tk.Label(
            chart_frame,
            text="No fees yet for this year.\nUse 'Create Fees for Class' to start.",
            bg=PANEL, fg=MUTED, font=("Segoe UI", 11), justify="center"
        ).pack(pady=60)
    else:
        try:
            from matplotlib.figure import Figure
            from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
            figure = Figure(figsize=(6.4, 3.6), dpi=100, facecolor=PANEL)
            axis = figure.add_subplot(111)
            axis.set_facecolor(PANEL)
            positions = list(range(12))
            labels = [m["label"] for m in data["monthly"]]
            axis.bar([p - 0.2 for p in positions],
                     [float(m["billed"]) for m in data["monthly"]],
                     width=0.4, color="#3B82F6", label="Billed")
            axis.bar([p + 0.2 for p in positions],
                     [float(m["collected"]) for m in data["monthly"]],
                     width=0.4, color=GOOD, label="Collected")
            axis.set_xticks(positions)
            axis.set_xticklabels(labels)
            axis.tick_params(colors=MUTED, labelsize=8)
            axis.grid(axis="y", color=INPUT, linestyle="--", linewidth=0.5)
            axis.set_axisbelow(True)
            for side in ("top", "right"):
                axis.spines[side].set_visible(False)
            for side in ("left", "bottom"):
                axis.spines[side].set_color(INPUT)
            legend = axis.legend(frameon=False, fontsize=8)
            for item in legend.get_texts():
                item.set_color(TEXT)
            figure.tight_layout(pad=1.2)
            canvas = FigureCanvasTkAgg(figure, master=chart_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill="both", expand=True)
            window._chart_canvas = canvas
        except Exception:
            tk.Label(chart_frame, text="The chart needs matplotlib.",
                     bg=PANEL, fg=MUTED).pack(pady=60)

    recent_box = tk.Frame(body, bg=PANEL)
    recent_box.pack(side="left", fill="both", expand=True)
    _label(recent_box, "LATEST PAYMENTS", muted=True, size=8).pack(
        anchor="w", padx=14, pady=(12, 6))
    columns = ("Date", "Student", "Amount", "Method")
    frame, tree = _make_table(
        recent_box, columns,
        {"Date": 90, "Student": 90, "Amount": 110, "Method": 100}, height=12)
    frame.pack(fill="both", expand=True, padx=10, pady=(0, 12))
    for payment in data["recent"]:
        tree.insert("", "end", values=(
            payment["payment_date"], payment["student_id"],
            money(payment["amount"]), payment["payment_method"] or "-"
        ))
    return window


# =============================================================
# 2) CREATE FEES FOR A CLASS
# =============================================================

def open_bulk_generator(fee_manager):
    year = str(fee_manager.selected_academic_year)
    structures = fee_records.list_fee_structures(active_only=True, academic_year=year)
    if not structures:
        messagebox.showwarning(
            "No Fee Structure",
            "Please add a fee structure first (button: Add Fee Structure).",
            parent=fee_manager.window)
        return None

    students = student_list(fee_manager)
    if not students:
        messagebox.showinfo(
            "No Students", "No students were found for this academic year.",
            parent=fee_manager.window)
        return None

    window = _open_window(fee_manager, "Create Fees for Class", "900x640")
    _header(window, "Create Fees for a Class",
            "Create one month's fee for many students in a single step")

    panel = tk.Frame(window, bg=PANEL)
    panel.pack(fill="x", padx=24, pady=(6, 10))

    names = [f'{item["fee_name"]}  |  PKR {item["amount"]}' for item in structures]
    structure_box = _combo(panel, names, 34)
    structure_box.set(names[0])
    month_box = _combo(panel, MONTH_NAMES, 14)
    today = date.today()
    default_month = today.month if today.year == int(year) else 1
    month_box.set(MONTH_NAMES[default_month - 1])

    def entry(width):
        return tk.Entry(panel, width=width, bg=INPUT, fg="#FFFFFF",
                        insertbackground="#FFFFFF", relief="flat", bd=0,
                        font=("Segoe UI", 10))

    due_entry = entry(14)
    discount_entry = entry(12)
    discount_entry.insert(0, "0")
    remarks_entry = entry(30)

    course_box = _combo(panel, ["All"] + sorted({s["course"] for s in students if s["course"]}), 24)
    batch_box = _combo(panel, ["All"] + sorted({s["batch"] for s in students if s["batch"]}), 12)
    section_box = _combo(panel, ["All"] + sorted({s["section"] for s in students if s["section"]}), 10)
    for box in (course_box, batch_box, section_box):
        box.set("All")

    def put(column, row, title, widget):
        _label(panel, title, muted=True).grid(
            row=row, column=column, sticky="w", padx=(16, 8), pady=(12, 3))
        widget.grid(row=row + 1, column=column, sticky="w", padx=(16, 8), pady=(0, 6))

    put(0, 0, "Fee structure", structure_box)
    put(1, 0, "Fee month", month_box)
    put(2, 0, "Due date (YYYY-MM-DD)", due_entry)
    put(0, 2, "Discount for everyone (PKR)", discount_entry)
    put(1, 2, "Remarks (optional)", remarks_entry)
    put(0, 4, "Course", course_box)
    put(1, 4, "Batch", batch_box)
    put(2, 4, "Section", section_box)

    state = {"selected": [], "already": 0}
    preview_var = tk.StringVar(master=window, value="")

    def fee_month_value():
        number = MONTH_NAMES.index(month_box.get()) + 1
        return f"{int(year):04d}-{number:02d}"

    def default_due_date():
        number = MONTH_NAMES.index(month_box.get()) + 1
        try:
            day = int(fee_records.get_fee_setting("default_due_day", "10"))
        except (TypeError, ValueError):
            day = 10
        last = calendar.monthrange(int(year), number)[1]
        return date(int(year), number, max(1, min(day, last))).isoformat()

    def selected_students():
        result = []
        for item in students:
            if course_box.get() != "All" and item["course"] != course_box.get():
                continue
            if batch_box.get() != "All" and item["batch"] != batch_box.get():
                continue
            if section_box.get() != "All" and item["section"] != section_box.get():
                continue
            result.append(item)
        return result

    def refresh_preview(event=None):
        state["selected"] = selected_students()
        existing = fee_extras.students_with_fee_for_month(fee_month_value())
        state["already"] = sum(1 for s in state["selected"] if s["id"].upper() in existing)
        new_count = len(state["selected"]) - state["already"]
        preview_var.set(
            f"{len(state['selected'])} students selected   |   "
            f"{new_count} will get a new fee   |   "
            f"{state['already']} already have a fee for this month (skipped)")
        rows.delete(*rows.get_children())
        for item in state["selected"][:200]:
            rows.insert("", "end", values=(
                item["id"], item["name"], item["course"], item["batch"], item["section"],
                "Already has fee" if item["id"].upper() in existing else "New fee"))

    def month_changed(event=None):
        due_entry.delete(0, tk.END)
        due_entry.insert(0, default_due_date())
        refresh_preview()

    for box in (month_box, course_box, batch_box, section_box):
        box.bind("<<ComboboxSelected>>", month_changed if box is month_box else refresh_preview)

    tk.Label(window, textvariable=preview_var, bg=BG, fg=ACCENT,
             font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=26, pady=(0, 6))

    columns = ("Student ID", "Name", "Course", "Batch", "Section", "Result")
    frame, rows = _make_table(
        window, columns,
        {"Student ID": 90, "Name": 200, "Course": 190, "Batch": 90, "Section": 80, "Result": 130},
        height=9)
    frame.pack(fill="both", expand=True, padx=24, pady=(0, 8))

    def create_fees():
        try:
            structure = structures[names.index(structure_box.get())]
        except ValueError:
            messagebox.showwarning("Fee Structure", "Please choose a fee structure.",
                                   parent=window)
            return
        due_text = due_entry.get().strip()
        try:
            datetime.strptime(due_text, "%Y-%m-%d")
        except ValueError:
            messagebox.showwarning("Due Date", "Enter the due date as YYYY-MM-DD.",
                                   parent=window)
            return
        try:
            discount = Decimal(discount_entry.get().strip() or "0")
            if discount < 0:
                raise ValueError
        except Exception:
            messagebox.showwarning("Discount", "Discount must be a number (0 or more).",
                                   parent=window)
            return

        refresh_preview()
        new_count = len(state["selected"]) - state["already"]
        if new_count <= 0:
            messagebox.showinfo(
                "Nothing to Create",
                "Every selected student already has a fee for this month.",
                parent=window)
            return

        if not messagebox.askyesno(
            "Confirm",
            f"Create {structure['fee_name']} (PKR {structure['amount']}) for "
            f"{MONTH_NAMES.index(month_box.get()) + 1:02d}/{year} "
            f"for {new_count} student(s)?\n\nDue date: {due_text}\n"
            f"Discount: PKR {discount}\n\n"
            f"{state['already']} student(s) who already have this month are skipped.",
            parent=window
        ):
            return

        created, skipped, failures = fee_extras.bulk_create_fees(
            state["selected"], structure, fee_month_value(), due_text,
            discount=str(discount), remarks=remarks_entry.get().strip(),
            changed_by=str(fee_manager.current_user.get("username", "Admin")))

        summary = f"{created} fee(s) created."
        if skipped:
            summary += f"\n{skipped} skipped (already existed)."
        if failures:
            summary += "\n\nNot created:\n" + "\n".join(failures[:8])
            if len(failures) > 8:
                summary += f"\n...and {len(failures) - 8} more"
        (messagebox.showwarning if failures else messagebox.showinfo)(
            "Result", summary, parent=window)
        try:
            fee_manager.refresh_history()
        except Exception:
            pass
        refresh_preview()

    bar = tk.Frame(window, bg=BG)
    bar.pack(fill="x", padx=24, pady=(0, 16))
    _button(bar, "Create Fees", create_fees, "#16A34A").pack(side="right")

    month_changed()
    return window


# =============================================================
# 3) DEFAULTERS LIST
# =============================================================

def open_defaulters(fee_manager):
    year = str(fee_manager.selected_academic_year)
    window = _open_window(fee_manager, f"Defaulters List - {year}", "1200x720")
    _header(window, "Defaulters List",
            f"Students who still owe fee in {year}")

    info = {student["id"].upper(): student for student in student_list(fee_manager)}
    state = {"rows": []}

    filters = tk.Frame(window, bg=PANEL)
    filters.pack(fill="x", padx=24, pady=(6, 8))

    course_box = _combo(filters, ["All"] + sorted({s["course"] for s in info.values() if s["course"]}), 24)
    batch_box = _combo(filters, ["All"] + sorted({s["batch"] for s in info.values() if s["batch"]}), 12)
    section_box = _combo(filters, ["All"] + sorted({s["section"] for s in info.values() if s["section"]}), 10)
    for box in (course_box, batch_box, section_box):
        box.set("All")
    search_entry = tk.Entry(filters, width=24, bg=INPUT, fg="#FFFFFF",
                            insertbackground="#FFFFFF", relief="flat", bd=0,
                            font=("Segoe UI", 10))
    overdue_var = tk.BooleanVar(master=window, value=False)
    overdue_check = tk.Checkbutton(
        filters, text="Only overdue", variable=overdue_var,
        command=lambda: refresh(), bg=PANEL, fg=TEXT, selectcolor=INPUT,
        activebackground=PANEL, activeforeground=TEXT, font=("Segoe UI", 9, "bold"))

    for column, (title, widget) in enumerate((
        ("Course", course_box), ("Batch", batch_box),
        ("Section", section_box), ("Find student", search_entry),
    )):
        _label(filters, title, muted=True).grid(
            row=0, column=column, sticky="w", padx=(16, 8), pady=(10, 3))
        widget.grid(row=1, column=column, sticky="w", padx=(16, 8), pady=(0, 10), ipady=0)
    overdue_check.grid(row=1, column=4, sticky="w", padx=(16, 8), pady=(0, 10))

    total_var = tk.StringVar(master=window, value="")
    tk.Label(window, textvariable=total_var, bg=BG, fg=ACCENT,
             font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=26, pady=(0, 6))

    columns = ("Student ID", "Name", "Class", "Months Due", "Balance",
               "Oldest Due", "Days Overdue", "Status")
    frame, tree = _make_table(
        window, columns,
        {"Student ID": 90, "Name": 210, "Class": 170, "Months Due": 90,
         "Balance": 130, "Oldest Due": 100, "Days Overdue": 100, "Status": 110},
        height=16)
    frame.pack(fill="both", expand=True, padx=24, pady=(0, 8))
    tree.tag_configure("overdue", foreground="#FCA5A5")
    tree.tag_configure("notdue", foreground="#FDE68A")

    def class_text(student):
        parts = [student.get("course", ""), student.get("batch", ""), student.get("section", "")]
        return " | ".join(part for part in parts if part) or "-"

    def refresh(event=None):
        try:
            data = fee_extras.student_outstanding(year)
        except Exception as exc:
            messagebox.showerror("Defaulters", f"Could not read fee data.\n\n{exc}",
                                 parent=window)
            return
        needle = _text(search_entry.get()).casefold()
        rows = []
        for item in data:
            student = info.get(item["student_id"].upper(), {})
            if course_box.get() != "All" and student.get("course") != course_box.get():
                continue
            if batch_box.get() != "All" and student.get("batch") != batch_box.get():
                continue
            if section_box.get() != "All" and student.get("section") != section_box.get():
                continue
            if overdue_var.get() and item["max_overdue_days"] <= 0:
                continue
            name = student.get("name", "")
            if needle and needle not in f"{item['student_id']} {name}".casefold():
                continue
            rows.append((item, name, class_text(student)))
        state["rows"] = rows

        tree.delete(*tree.get_children())
        total = Decimal("0")
        for index, (item, name, klass) in enumerate(rows):
            total += item["balance"]
            tree.insert("", "end", iid=str(index), values=(
                item["student_id"], name or "(not in this year)", klass,
                item["month_count"], money(item["balance"]),
                item["oldest_due"] or "-", item["max_overdue_days"], item["status"]),
                tags=("overdue" if item["max_overdue_days"] > 0 else "notdue",))
        total_var.set(f"{len(rows)} student(s)   |   Total still due: {money(total)}")

    for box in (course_box, batch_box, section_box):
        box.bind("<<ComboboxSelected>>", refresh)
    search_entry.bind("<KeyRelease>", refresh)

    def selected_student_id():
        selection = tree.selection()
        if not selection:
            messagebox.showinfo("Select a Student",
                                "Please select a student in the table first.",
                                parent=window)
            return None
        return state["rows"][int(selection[0])][0]["student_id"]

    def focus_in_fee_management():
        sid = selected_student_id()
        if sid is None:
            return None
        try:
            fee_manager.search_var.set("")
            fee_manager.search_students()
            if fee_manager.student_tree.exists(sid):
                fee_manager.student_tree.selection_set(sid)
                fee_manager.student_tree.focus(sid)
                fee_manager.student_tree.see(sid)
            fee_manager.window.lift()
        except Exception:
            pass
        return sid

    def open_reminder():
        if focus_in_fee_management() is not None:
            fee_manager.open_fee_reminder_letter()

    def export_csv():
        if not state["rows"]:
            messagebox.showinfo("Export", "There is nothing to export.", parent=window)
            return
        path = filedialog.asksaveasfilename(
            parent=window, title="Export Defaulters", defaultextension=".csv",
            filetypes=[("CSV (Excel)", "*.csv")], initialfile=f"Defaulters_{year}.csv")
        if not path:
            return
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as handle:
                writer = csv.writer(handle)
                writer.writerow(columns)
                for item, name, klass in state["rows"]:
                    writer.writerow([
                        item["student_id"], name, klass, item["month_count"],
                        f"{item['balance']:.2f}", item["oldest_due"] or "",
                        item["max_overdue_days"], item["status"]])
            messagebox.showinfo("Export", f"Saved:\n{path}", parent=window)
        except Exception as exc:
            messagebox.showerror("Export Failed", str(exc), parent=window)

    def export_pdf():
        if not state["rows"]:
            messagebox.showinfo("Export", "There is nothing to export.", parent=window)
            return
        path = filedialog.asksaveasfilename(
            parent=window, title="Save Defaulters PDF", defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")], initialfile=f"Defaulters_{year}.pdf")
        if not path:
            return
        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib.units import mm
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

            styles = getSampleStyleSheet()
            data = [list(columns)]
            total = Decimal("0")
            for item, name, klass in state["rows"]:
                total += item["balance"]
                data.append([
                    item["student_id"], name, klass, str(item["month_count"]),
                    f"{item['balance']:,.2f}", item["oldest_due"] or "-",
                    str(item["max_overdue_days"]), item["status"]])
            data.append(["TOTAL", "", "", "", f"{total:,.2f}", "", "", ""])
            table = Table(data, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#183153")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -2),
                 [colors.white, colors.HexColor("#F1F5F9")]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))
            SimpleDocTemplate(
                path, pagesize=landscape(A4), leftMargin=12 * mm,
                rightMargin=12 * mm, topMargin=12 * mm, bottomMargin=12 * mm
            ).build([
                Paragraph(f"Fee Defaulters - {year}", styles["Title"]),
                Paragraph(f"Generated {datetime.now():%d %B %Y}", styles["Normal"]),
                Spacer(1, 6 * mm), table])
            messagebox.showinfo("Export", f"Saved:\n{path}", parent=window)
        except Exception as exc:
            messagebox.showerror("Export Failed", str(exc), parent=window)

    bar = tk.Frame(window, bg=BG)
    bar.pack(fill="x", padx=24, pady=(0, 16))
    _button(bar, "Open in Fee Management", focus_in_fee_management, "#2563EB").pack(side="left")
    _button(bar, "Reminder Letter", open_reminder, "#B45309").pack(side="left", padx=8)
    _button(bar, "Refresh", refresh, "#475569").pack(side="left")
    _button(bar, "Export PDF", export_pdf, "#7C3AED").pack(side="right")
    _button(bar, "Export CSV", export_csv, "#0F766E").pack(side="right", padx=8)

    refresh()
    return window


# =============================================================
# 4) CANCEL A PAYMENT
# =============================================================

def open_cancel_payment(fee_manager):
    if not fee_manager.selected_student_id:
        messagebox.showinfo("Select Student", "Please select a student first.",
                            parent=fee_manager.window)
        return None
    selection = fee_manager.history_tree.selection()
    if not selection:
        messagebox.showinfo(
            "Select Fee Record",
            "Please select the monthly fee record whose payment you want to cancel.",
            parent=fee_manager.window)
        return None

    record_id = int(selection[0])
    payments = [
        item for item in fee_records.list_fee_payments(
            student_id=fee_manager.selected_student_id)
        if int(item["fee_record_id"]) == record_id
    ]
    cancelled = fee_extras.cancelled_payment_ids(payments)
    active = [
        item for item in payments
        if Decimal(str(item["amount"])) > 0 and str(item["id"]) not in cancelled
    ]
    if not active:
        messagebox.showinfo(
            "No Payment", "This fee has no payment that can be cancelled.",
            parent=fee_manager.window)
        return None

    window = _open_window(fee_manager, "Cancel Payment", "900x560")
    _header(window, "Cancel a Payment",
            "The payment is not deleted. A reversing entry is added with your reason.")

    columns = ("Payment ID", "Date", "Amount", "Method", "Reference")
    frame, tree = _make_table(
        window, columns,
        {"Payment ID": 90, "Date": 100, "Amount": 130, "Method": 110, "Reference": 200},
        height=8)
    frame.pack(fill="x", padx=24, pady=(6, 10))
    for item in active:
        tree.insert("", "end", iid=str(item["id"]), values=(
            item["id"], item["payment_date"], money(item["amount"]),
            item["payment_method"] or "-", item["reference"] or "-"))

    box = tk.Frame(window, bg=PANEL)
    box.pack(fill="x", padx=24, pady=(0, 10))
    _label(box, "Reason for cancellation (required)", muted=True).pack(
        anchor="w", padx=16, pady=(12, 4))
    reason_entry = tk.Entry(box, width=70, bg=INPUT, fg="#FFFFFF",
                            insertbackground="#FFFFFF", relief="flat", bd=0,
                            font=("Segoe UI", 10))
    reason_entry.pack(anchor="w", padx=16, pady=(0, 14), ipady=6)

    def cancel_selected():
        chosen = tree.selection()
        if not chosen:
            messagebox.showinfo("Select a Payment",
                                "Please select the payment to cancel.", parent=window)
            return
        reason = reason_entry.get().strip()
        if not reason:
            messagebox.showwarning("Reason Required",
                                   "Please write why this payment is cancelled.",
                                   parent=window)
            return
        values = tree.item(chosen[0], "values")
        if not messagebox.askyesno(
            "Confirm Cancellation",
            f"Cancel payment #{values[0]} of {values[2]} ({values[1]})?\n\n"
            f"Reason: {reason}\n\nThe fee balance will go back up by this amount.",
            icon="warning", parent=window
        ):
            return
        try:
            fee_extras.cancel_payment(
                int(chosen[0]), reason,
                changed_by=str(fee_manager.current_user.get("username", "Admin")))
        except Exception as exc:
            messagebox.showerror("Cancel Failed", str(exc), parent=window)
            return
        window.destroy()
        try:
            fee_manager.refresh_history()
        except Exception:
            pass
        messagebox.showinfo("Payment Cancelled",
                            "The payment was cancelled and recorded in the audit history.",
                            parent=fee_manager.window)

    bar = tk.Frame(window, bg=BG)
    bar.pack(fill="x", padx=24, pady=(0, 16))
    _button(bar, "Cancel Selected Payment", cancel_selected, "#B91C1C").pack(side="left")
    return window
