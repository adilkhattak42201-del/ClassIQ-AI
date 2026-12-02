from pathlib import Path
import json
import uuid
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from datetime import datetime
from urllib.parse import quote
import pandas as pd
import os
import webbrowser
from xml.sax.saxutils import escape
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

from app.security.fee_records import list_student_fees, list_fee_payments

ROOT = Path(__file__).resolve().parents[2]


def _connect_selected_academic_year():
    try:
        value = (DATA_DIR / "classiq_selected_academic_year.txt").read_text(
            encoding="utf-8"
        ).strip()
        if value.isdigit() and 1900 <= int(value) <= 9999:
            return value
    except Exception:
        pass
    return str(datetime.now().year)


def _connect_filter_academic_year(frame, date_column=None):
    if frame is None or frame.empty:
        return frame.copy() if frame is not None else pd.DataFrame()

    data = frame.copy()
    selected = _connect_selected_academic_year()

    if "Academic_Year" in data.columns:
        values = data["Academic_Year"].astype(str).str.strip()
        valid = values.str.fullmatch(r"\d{4}").fillna(False)
        mask = valid & values.eq(selected)
        missing = ~valid
        if date_column and date_column in data.columns:
            dates = pd.to_datetime(data[date_column], errors="coerce")
            mask |= missing & dates.dt.year.eq(int(selected))
        return data.loc[mask].copy()

    if "Year" in data.columns:
        years = data["Year"].astype(str).str.extract(
            r"((?:19|20)\d{2})", expand=False
        )
        return data.loc[years.eq(selected)].copy()

    if not date_column or date_column not in data.columns:
        return data.iloc[0:0].copy()

    if date_column == "Month":
        years = data[date_column].astype(str).str.extract(
            r"((?:19|20)\d{2})", expand=False
        )
        return data.loc[years.eq(selected)].copy()

    dates = pd.to_datetime(data[date_column], errors="coerce")
    return data.loc[dates.dt.year.eq(int(selected))].copy()


def _connect_filter_sheet_year(frame, sheet_name, read_sheet=None):
    date_columns = {
        "02_Attendance": "Date",
        "08_Marks": "Assessment_Date",
        "09_Leaves": "Start_Date",
        "10_Monthly_Report": "Month",
        "15_Academic_Calendar": "Date",
        "03_Assignments": "Issue_Date",
        "05_Tests": "Test_Date",
        "06_Module_Papers": "Paper_Date",
        "07_Exams": "Exam_Date",
    }

    if sheet_name == "04_Assignment_Status":
        if frame is None or frame.empty or read_sheet is None:
            return frame.iloc[0:0].copy()
        if "Assignment_ID" not in frame.columns:
            return frame.iloc[0:0].copy()

        catalogue = read_sheet("03_Assignments")
        if catalogue.empty or "Assignment_ID" not in catalogue.columns:
            return frame.iloc[0:0].copy()

        date_col = next(
            (c for c in ("Issue_Date", "Due_Date") if c in catalogue.columns),
            None
        )
        if date_col is None:
            return frame.iloc[0:0].copy()

        lookup = pd.Series(
            catalogue[date_col].values,
            index=catalogue["Assignment_ID"].astype(str).str.strip()
        )
        data = frame.copy()
        data["__connect_year_date"] = (
            data["Assignment_ID"].astype(str).str.strip().map(lookup)
        )
        return _connect_filter_academic_year(
            data, "__connect_year_date"
        ).drop(columns=["__connect_year_date"], errors="ignore")

    return _connect_filter_academic_year(
        frame, date_columns.get(sheet_name)
    )

EXCEL_FILE = Path(os.environ.get("CLASSIQ_EXCEL_FILE", str(ROOT / "data" / "SMARTCLASS_AI.xlsx"))).resolve()
DATA_DIR = ROOT / "data"
CHAT_FILE = DATA_DIR / "classiq_connect_demo_messages.json"
CONTACT_FILE = DATA_DIR / "classiq_connect_contacts.json"

BG = "#eef2f7"
GREEN = "#075e54"
GREEN2 = "#128c7e"
TEXT = "#172033"
MUTED = "#64748b"


def read_json(path, default):
    try:
        if path.exists():
            value = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(value, type(default)):
                return value
    except Exception:
        pass
    return default


def write_json(path, value):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(path.suffix + ".tmp")
    temp.write_text(
        json.dumps(value, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )
    temp.replace(path)


def open_classiq_connect(parent=None, current_user=None):
    app_root = parent if parent is not None else tk.Tk()
    win = tk.Toplevel(app_root) if parent is not None else app_root

    win.title("ClassIQ Smart Share | School & Parent Communication")
    win.geometry("1250x800")
    win.minsize(850, 600)
    win.configure(bg=BG)

    try:
        win.state("zoomed")
    except tk.TclError:
        pass

    # Load student records without modifying the Excel workbook.
    students = []
    all_students_df = None
    try:
        all_students_df = pd.read_excel(EXCEL_FILE, sheet_name="01_Students")
        df = all_students_df.copy()

        if current_user and current_user.get("role") == "teacher":
            from app.security.teacher_access import filter_students_for_user
            df = filter_students_for_user(df, current_user)
        elif not current_user or current_user.get("role") != "admin":
            df = df.iloc[0:0].copy()

        for _, row in df.iterrows():
            sid = str(row.get("Student_ID", "")).strip()
            name = str(row.get("Name", "")).strip()
            if sid and sid.lower() != "nan":
                students.append({
                    "id": sid,
                    "name": name if name and name.lower() != "nan" else "Student",
                    "kind": "Student",
                    "phone": "",
                    "custom": False
                })
    except Exception as exc:
        messagebox.showwarning(
            "Student Records",
            f"Excel student list could not be loaded:\n{exc}",
            parent=win
        )

    conversations = read_json(CHAT_FILE, {})
    contact_data = read_json(CONTACT_FILE, {
        "custom": [],
        "overrides": {},
        "hidden": []
    })

    # Recover from incomplete or older contact settings.
    if not isinstance(contact_data, dict):
        contact_data = {}
    contact_data.setdefault("custom", [])
    contact_data.setdefault("overrides", {})
    contact_data.setdefault("hidden", [])

    if not isinstance(conversations, dict):
        conversations = {}

    selected = {"id": None, "attachment": None, "message_id": None}
    visible_contacts = []
    contact_rows = {}

    def refresh_connect_session():
        """Revalidate the account and refresh its authorized student list."""
        try:
            from app.security.teacher_auth import get_active_teacher_session
            from app.security.teacher_access import filter_students_for_user

            if not isinstance(current_user, dict) or all_students_df is None:
                return False

            if current_user.get("teacher_id") == "LOCAL_OPEN_ACCESS":
                latest_user = current_user.copy()
            else:
                latest_user = get_active_teacher_session(
                    current_user.get("teacher_id")
                )
            if not latest_user:
                return False

            role = str(latest_user.get("role", "")).strip().casefold()
            if role not in ("admin", "teacher"):
                return False

            current_user.clear()
            current_user.update(latest_user)

            fresh_df = all_students_df.copy()
            if role == "teacher":
                fresh_df = filter_students_for_user(fresh_df, current_user)

            refreshed_students = []
            for _, row in fresh_df.iterrows():
                sid = str(row.get("Student_ID", "")).strip()
                name = str(row.get("Name", "")).strip()
                if sid and sid.lower() != "nan":
                    refreshed_students.append({
                        "id": sid,
                        "name": name if name and name.lower() != "nan" else "Student",
                        "kind": "Student",
                        "phone": "",
                        "custom": False
                    })

            students[:] = refreshed_students
            return True

        except Exception:
            return False

    def persist_chats():
        try:
            write_json(CHAT_FILE, conversations)
            return True
        except Exception as exc:
            messagebox.showerror(
                "Save Error", f"Could not save chat history:\n{exc}", parent=win
            )
            return False

    def persist_contacts():
        try:
            write_json(CONTACT_FILE, contact_data)
            return True
        except Exception as exc:
            messagebox.showerror(
                "Save Error", f"Could not save contacts:\n{exc}", parent=win
            )
            return False

    def all_contacts():
        result = []
        role = str((current_user or {}).get("role", "")).strip().casefold()

        if role not in ("admin", "teacher"):
            return result

        hidden = set(str(x) for x in contact_data["hidden"])

        for student in students:
            cid = student["id"]
            if cid in hidden:
                continue
            override = contact_data["overrides"].get(cid, {})
            item = dict(student)
            item["name"] = override.get("name", item["name"])
            item["phone"] = override.get("phone", item["phone"])
            item["kind"] = override.get("kind", item["kind"])
            result.append(item)

        existing_ids = {x["id"] for x in result}
        allowed_student_ids = {str(student["id"]).strip() for student in students}

        for custom in contact_data["custom"]:
            if not isinstance(custom, dict):
                continue

            linked_student_id = str(custom.get("linked_student_id", "")).strip()
            if role == "teacher":
                if not linked_student_id or linked_student_id not in allowed_student_ids:
                    continue

            cid = str(custom.get("id", "")).strip()
            if cid and cid not in hidden and cid not in existing_ids:
                result.append({
                    "id": cid,
                    "name": str(custom.get("name", "Contact")),
                    "kind": str(custom.get("kind", "Parent")),
                    "phone": str(custom.get("phone", "")),
                    "linked_student_id": str(custom.get("linked_student_id", "")),
                    "relationship": str(custom.get("relationship", "")),
                    "custom": True
                })
        return result

    # ---------- Header ----------
    header = tk.Frame(win, bg=GREEN, height=82)
    header.pack(fill="x")
    header.pack_propagate(False)

    logo = tk.Canvas(
        header, width=48, height=48, bg=GREEN2, highlightthickness=0
    )
    logo.pack(side="left", padx=(20, 12), pady=15)
    logo.create_oval(5, 4, 42, 39, fill="white", outline="white")
    logo.create_polygon(10, 34, 7, 44, 19, 38, fill="white", outline="white")
    for x in (16, 23, 30):
        logo.create_oval(x - 1.5, 19, x + 1.5, 22, fill=GREEN2, outline=GREEN2)

    heading = tk.Frame(header, bg=GREEN)
    heading.pack(side="left", pady=12)

    tk.Label(
        heading, text="ClassIQ Connect",
        font=("Segoe UI", 20, "bold"), bg=GREEN, fg="white"
    ).pack(anchor="w")

    tk.Label(
        heading, text="CONTACT DETAILS | PDF REPORTS & SHARING",
        font=("Segoe UI", 9, "bold"), bg=GREEN, fg="#d1fae5"
    ).pack(anchor="w")



    # CLASSIQ_CONNECT_PRO_UPGRADE_V1: return to the existing dashboard.
    tk.Button(
        header,
        text="? Back to Dashboard",
        command=win.destroy,
        bg="#ffffff",
        fg=GREEN,
        activebackground="#d1fae5",
        relief="flat",
        font=("Segoe UI", 9, "bold"),
        padx=12,
        pady=8,
        cursor="hand2"
    ).pack(side="right", padx=8)

    # ---------- Main layout ----------
    body = tk.Frame(win, bg=BG)
    body.pack(fill="both", expand=True, padx=14, pady=14)

    sidebar = tk.Frame(body, bg="white", width=300)
    sidebar.pack(side="left", fill="y", padx=(0, 12))
    sidebar.pack_propagate(False)

    tk.Label(
        sidebar, text="CONTACTS",
        font=("Segoe UI", 15, "bold"), bg="white", fg=TEXT
    ).pack(anchor="w", padx=16, pady=(16, 2))

    tk.Label(
        sidebar, text="Students and local parent contacts",
        font=("Segoe UI", 9), bg="white", fg=MUTED
    ).pack(anchor="w", padx=16, pady=(0, 12))

    search_var = tk.StringVar()
    search = ttk.Entry(sidebar, textvariable=search_var)
    search.pack(fill="x", padx=12, pady=(0, 9))
    search.insert(0, "")

    contact_buttons = tk.Frame(sidebar, bg="white")
    # Contact-management extras intentionally hidden from the simplified UI.

    tk.Button(
        contact_buttons, text="+ New Contact",
        command=lambda: add_contact(),
        bg=GREEN2, fg="white", relief="flat", cursor="hand2",
        font=("Segoe UI", 9, "bold"), padx=7, pady=7
    ).pack(side="left", fill="x", expand=True, padx=(0, 4))

    tk.Button(
        contact_buttons, text="Rename",
        command=lambda: rename_contact(),
        bg="#e2e8f0", fg=TEXT, relief="flat", cursor="hand2",
        padx=7, pady=7
    ).pack(side="left", padx=3)

    tk.Button(
        contact_buttons, text="Remove",
        command=lambda: delete_contact(),
        bg="#fee2e2", fg="#991b1b", relief="flat", cursor="hand2",
        padx=7, pady=7
    ).pack(side="left", padx=(3, 0))

    list_frame = tk.Frame(sidebar, bg="white")
    list_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    contact_list = tk.Listbox(
        list_frame, font=("Segoe UI", 10),
        bg="white", fg=TEXT, relief="flat",
        activestyle="none", selectbackground="#d1fae5",
        selectforeground=TEXT, exportselection=False
    )
    contact_scroll = ttk.Scrollbar(
        list_frame, orient="vertical", command=contact_list.yview
    )
    contact_list.configure(yscrollcommand=contact_scroll.set)
    contact_scroll.pack(side="right", fill="y")
    contact_list.pack(side="left", fill="both", expand=True)



    # ---------- Chat area ----------
    chat = tk.Frame(body, bg="white")
    chat.pack(side="left", fill="both", expand=True)

    chat_top = tk.Frame(chat, bg="white")
    chat_top.pack(fill="x", padx=18, pady=(15, 10))

    title_label = tk.Label(
        chat_top, text="Choose a contact",
        font=("Segoe UI", 16, "bold"), bg="white", fg=TEXT
    )
    title_label.pack(anchor="w")

    subtitle_label = tk.Label(
        chat_top, text="Select a student/contact to manage details and create PDFs.",
        font=("Segoe UI", 9), bg="white", fg=MUTED
    )
    subtitle_label.pack(anchor="w", pady=(3, 0))


    def open_forward_data():
        """Build the PDF creation and sharing tools inside the main page."""
        panel = chat
        panel.configure(bg=BG)
        selected_pdf = {"path": None}

        header = tk.Frame(panel, bg=GREEN, padx=20, pady=12)
        header.pack(fill="x")

        header_top = tk.Frame(header, bg=GREEN)
        header_top.pack(fill="x", pady=(0, 8))

        tk.Button(
            header_top, text="Contact Details",
            command=lambda: manage_parent_contact(),
            bg="#d1fae5", fg="#065f46", relief="flat",
            font=("Segoe UI", 9, "bold"), padx=11, pady=7,
            cursor="hand2"
        ).pack(side="left")

        tk.Button(
            header_top, text="ALL PDF",
            command=lambda: create_and_select_pdf(
                lambda: generate_full_student_pdf(False)
            ),
            bg="#1d4ed8", fg="white", relief="flat",
            font=("Segoe UI", 10, "bold"), padx=14, pady=7,
            cursor="hand2"
        ).pack(side="right")

        tk.Label(
            header, text="CONTACT DETAILS & FORWARD DATA",
            font=("Segoe UI", 18, "bold"), bg=GREEN, fg="white"
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Manage the selected contact, create PDFs, preview, print or share.",
            font=("Segoe UI", 10), bg=GREEN, fg="white"
        ).pack(anchor="w", pady=(4, 0))

        scroll_area = tk.Frame(panel, bg=BG)
        scroll_area.pack(fill="both", expand=True)

        canvas = tk.Canvas(
            scroll_area, bg=BG, highlightthickness=0, borderwidth=0
        )
        scrollbar = ttk.Scrollbar(
            scroll_area, orient="vertical", command=canvas.yview
        )
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        body = tk.Frame(canvas, bg=BG, padx=18, pady=14)
        body_window = canvas.create_window((0, 0), window=body, anchor="nw")

        def update_scroll_region(_event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def resize_scroll_body(event):
            canvas.itemconfigure(body_window, width=event.width)

        body.bind("<Configure>", update_scroll_region)
        canvas.bind("<Configure>", resize_scroll_body)

        def _table_first_wheel(event, table, canvas):
            try:
                if event.widget.winfo_toplevel() != canvas.winfo_toplevel():
                    return

                widget = event.widget
                target = None
                while widget is not None:
                    if isinstance(widget, ttk.Treeview):
                        target = widget
                        break
                    if widget == canvas:
                        break
                    widget = getattr(widget, "master", None)

                if getattr(event, "num", None) == 4:
                    units = -1
                elif getattr(event, "num", None) == 5:
                    units = 1
                else:
                    delta = getattr(event, "delta", 0)
                    if not delta:
                        return "break"
                    units = int(-delta / 120)
                    if units == 0:
                        units = -1 if delta > 0 else 1

                # Table ko scroll karo; agar woh aage nahi ja sakti,
                # to outer Forward Data panel ko scroll karo.
                if target is not None:
                    before = target.yview()
                    target.yview_scroll(units, "units")
                    after = target.yview()
                    if before != after:
                        return "break"

                canvas.yview_scroll(units, "units")
                return "break"
            except (tk.TclError, AttributeError):
                return

        def share_panel_mousewheel(event):
            return _table_first_wheel(event, None, canvas)

        for wheel_event in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            canvas.bind_all(wheel_event, share_panel_mousewheel, add="+")


        selected_label = tk.Label(
            body, text="No PDF selected for sharing",
            font=("Segoe UI", 9), bg="white", fg=MUTED,
            anchor="w", padx=10, pady=9, wraplength=640
        )
        selected_label.pack(fill="x", pady=(0, 10))

        def browse_pdf(category=None):
            title = f"Choose {category} PDF" if category else "Choose a PDF to share"
            path = filedialog.askopenfilename(
                parent=panel,
                title=title,
                filetypes=[("PDF documents", "*.pdf")]
            )
            if path:
                selected_pdf["path"] = path
                name = Path(path).name
                selected_label.config(
                    text=f"{category}: {name}" if category else "Selected PDF: " + name,
                    fg=TEXT
                )
        def require_selected_pdf():
            path = selected_pdf.get("path")
            if not path or not Path(path).is_file():
                messagebox.showinfo(
                    "Choose PDF",
                    "Pehle Browse PDF se existing PDF select karein.",
                    parent=panel
                )
                return None
            return Path(path)

        def preview_pdf():
            path = require_selected_pdf()
            if path is None:
                return
            try:
                os.startfile(str(path))
            except OSError as exc:
                messagebox.showerror(
                    "Preview PDF",
                    f"PDF open nahi ho saka:\n{exc}",
                    parent=panel
                )

        def save_pdf_copy():
            source = require_selected_pdf()
            if source is None:
                return
            destination = filedialog.asksaveasfilename(
                parent=panel,
                title="Save a Copy of PDF",
                initialfile=source.name,
                defaultextension=".pdf",
                filetypes=[("PDF documents", "*.pdf")]
            )
            if not destination:
                return
            target = Path(destination)
            try:
                if source.resolve() == target.resolve():
                    messagebox.showinfo(
                        "Save a Copy",
                        "Copy ke liye doosra filename ya location choose karein.",
                        parent=panel
                    )
                    return
                target.write_bytes(source.read_bytes())
                messagebox.showinfo(
                    "Copy Saved",
                    f"PDF copy save ho gayi:\n{target}",
                    parent=panel
                )
            except OSError as exc:
                messagebox.showerror(
                    "Save PDF",
                    f"PDF copy save nahi ho saki:\n{exc}",
                    parent=panel
                )

        def print_pdf():
            path = require_selected_pdf()
            if path is None:
                return
            if not messagebox.askyesno(
                "Print PDF",
                f"Default PDF application ko print request bhejein?\n\n{path.name}",
                parent=panel
            ):
                return
            try:
                os.startfile(str(path), "print")
            except OSError as exc:
                messagebox.showerror(
                    "Print PDF",
                    "Print request nahi chal saki. PDF viewer mein khol kar Print use karein.\n\n"
                    f"{exc}",
                    parent=panel
                )
        def create_and_select_pdf(generator):
            """Generate a PDF and select its valid path for sharing."""
            # Clear any previous selection so an old PDF is never shared by mistake.
            selected_pdf["path"] = None
            selected_label.config(
                text="No PDF selected for sharing",
                fg=MUTED
            )

            path = generator()
            if path:
                generated_path = Path(path).expanduser().resolve()
                if generated_path.is_file():
                    selected_pdf["path"] = str(generated_path)
                    selected_label.config(
                        text="Selected PDF: " + generated_path.name,
                        fg=TEXT
                    )

        def share_pdf(method):
            """Open the selected contact's WhatsApp chat or email draft."""
            path = selected_pdf.get("path")
            if not path or not Path(path).is_file():
                messagebox.showinfo(
                    "Choose PDF",
                    "Pehle PDF generate karein ya Browse PDF se select karein.",
                    parent=panel
                )
                return

            path = Path(path).resolve()
            item = selected_contact()
            if item is None:
                messagebox.showinfo(
                    "Select Contact",
                    "Pehle main screen par student ya parent contact select karein.",
                    parent=panel
                )
                return

            sid = str(item.get("id", "")).strip()
            override = contact_data.get("overrides", {}).get(sid, {})
            phone = str(override.get("phone", item.get("phone", ""))).strip()
            email = str(override.get("email", item.get("email", ""))).strip()
            student_name = str(item.get("name", "Student")).strip()

            if method == "whatsapp":
                digits = "".join(ch for ch in phone if ch.isdigit())
                if digits.startswith("00"):
                    digits = digits[2:]
                if digits.startswith("0") and len(digits) >= 10:
                    digits = "92" + digits[1:]

                if not digits or not (8 <= len(digits) <= 15):
                    messagebox.showwarning(
                        "Phone Number Required",
                        "Selected contact ka valid phone number check karein.",
                        parent=panel
                    )
                    return

                message = (
                    f"Assalam-o-Alaikum. {student_name} ke liye "
                    f"ClassIQ AI report ({path.name}) tayyar hai."
                )
                opened = webbrowser.open(
                    "https://wa.me/" + digits + "?text=" + quote(message)
                )
                if not opened:
                    messagebox.showwarning(
                        "WhatsApp Not Opened",
                        "WhatsApp chat open nahi hui. PDF saved hai:\n" + str(path),
                        parent=panel
                    )

            elif method == "email":
                if not email or "@" not in email:
                    messagebox.showwarning(
                        "Email Not Available",
                        "Selected contact ka email address Parent Details mein add karein.",
                        parent=panel
                    )
                    return

                mailto = (
                    "mailto:" + quote(email, safe="@") +
                    "?subject=" + quote(
                        f"ClassIQ AI Student Report - {student_name}"
                    ) +
                    "&body=" + quote(
                        f"Assalam-o-Alaikum,\n\n"
                        f"{student_name} ki ClassIQ AI report tayyar hai.\n"
                        f"PDF file: {path.name}\n\n"
                        "Please report PDF attach karke email send karein."
                    )
                )
                if not webbrowser.open(mailto):
                    messagebox.showwarning(
                        "Email Could Not Be Opened",
                        "Email draft open nahi hua. PDF saved hai:\n" + str(path),
                        parent=panel
                    )

        pdf_tools = tk.Frame(body, bg=BG)
        pdf_tools.pack(fill="x", pady=(0, 10))
        for label, action, color in (
            ("Preview PDF", preview_pdf, "#e0f2fe"),
            ("Save a Copy", save_pdf_copy, "#dcfce7"),
            ("Print PDF", print_pdf, "#dbeafe"),
        ):
            tk.Button(
                pdf_tools, text=label, command=action,
                bg=color, fg=TEXT, relief="flat",
                font=("Segoe UI", 9, "bold"), padx=8, pady=8,
                cursor="hand2"
            ).pack(side="left", fill="x", expand=True, padx=3)
        tk.Button(
            body, text="Browse PDF to Share",
            command=browse_pdf, bg=GREEN2, fg="white",
            relief="flat", font=("Segoe UI", 10, "bold"),
            padx=12, pady=8, cursor="hand2"
        ).pack(fill="x", pady=(0, 12))

        tk.Label(
            body, text="CREATE A STUDENT PDF",
            font=("Segoe UI", 10, "bold"), bg=BG, fg=TEXT
        ).pack(anchor="w", pady=(0, 7))

        categories = tk.Frame(body, bg=BG)
        categories.pack(fill="x")

        category_items = [
            ("Attendance PDF", lambda: create_and_select_pdf(
                lambda: generate_student_pdf("attendance")
            )),
            ("Marks PDF", lambda: create_and_select_pdf(
                lambda: generate_student_pdf("marks")
            )),
            ("Full Student Report", lambda: create_and_select_pdf(
                lambda: generate_full_student_pdf(False)
            )),
        ]
        for label, action in category_items:
            tk.Button(
                categories, text=label, command=action,
                bg="white", fg=TEXT, relief="flat",
                font=("Segoe UI", 10, "bold"), padx=10, pady=10,
                cursor="hand2"
            ).pack(fill="x", pady=3)

        tk.Label(
            body, text="OTHER DOCUMENTS",
            font=("Segoe UI", 10, "bold"), bg=BG, fg=TEXT
        ).pack(anchor="w", pady=(14, 7))

        other_categories = tk.Frame(body, bg=BG)
        other_categories.pack(fill="x")
        for label in (
            "Tests", "Exams", "Assignments", "Presentations",
            "Certificates", "Other Reports"
        ):
            tk.Button(
                other_categories, text=f"{label} | Browse PDF",
                command=lambda category=label: browse_pdf(category),
                bg="#e0f2fe", fg="#075985",
                relief="flat", font=("Segoe UI", 9, "bold"),
                padx=8, pady=7, cursor="hand2"
            ).pack(fill="x", pady=2)

        share_row = tk.Frame(body, bg=BG)
        share_row.pack(fill="x", pady=(14, 5))
        tk.Button(
            share_row, text="Share via WhatsApp",
            command=lambda: share_pdf("whatsapp"),
            bg=GREEN, fg="white", relief="flat",
            font=("Segoe UI", 10, "bold"), padx=12, pady=9,
            cursor="hand2"
        ).pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(
            share_row, text="Prepare Email",
            command=lambda: share_pdf("email"),
            bg="#1d4ed8", fg="white", relief="flat",
            font=("Segoe UI", 10, "bold"), padx=12, pady=9,
            cursor="hand2"
        ).pack(side="left", fill="x", expand=True, padx=(5, 0))

        tk.Label(
            body,
            text="Note: Test/exam etc. ke liye existing PDF choose karein. "
                 "WhatsApp/email PDF automatically attach ya send nahi karte.",
            font=("Segoe UI", 8), bg=BG, fg=MUTED,
            wraplength=650, justify="left"
        ).pack(anchor="w", pady=(7, 0))

    action_bar = tk.Frame(chat_top, bg="white")
    # Old chat action bar intentionally not displayed.

    # CLASSIQ_CONNECT_PRO_UPGRADE_V1: parent and report actions.
    tk.Button(
        action_bar, text="Parent Details",
        command=lambda: manage_parent_contact(),
        bg="#d1fae5", fg="#065f46", relief="flat",
        font=("Segoe UI", 9, "bold"), padx=9, pady=6,
        cursor="hand2"
    ).pack(side="left", padx=(0, 6))

    tk.Button(
        action_bar, text="Parents Contacts",
        command=lambda: manage_parents_directory(),
        bg="#dcfce7", fg="#166534", relief="flat",
        font=("Segoe UI", 9, "bold"), padx=9, pady=6,
        cursor="hand2"
    ).pack(side="left", padx=(0, 6))




    tk.Button(
        action_bar, text="Forward Data",
        command=open_forward_data,
        bg=GREEN, fg="white", relief="flat",
        font=("Segoe UI", 10, "bold"), padx=14, pady=8,
        cursor="hand2"
    ).pack(side="left", padx=(0, 6))

    action_bar2 = tk.Frame(chat_top, bg="white")
    # Old chat action bar intentionally not displayed.


    tk.Button(
        action_bar2, text="Open Reports Folder",
        command=lambda: open_reports_folder(),
        bg="#f1f5f9", fg=TEXT, relief="flat",
        font=("Segoe UI", 9, "bold"), padx=9, pady=6,
        cursor="hand2"
    ).pack(side="left", padx=(0, 6))

    # Keep essential chat controls in the upper action area.
    tk.Button(
        action_bar2, text="Send as School",
        command=lambda: send_school_message(),
        bg=GREEN2, fg="white", relief="flat",
        font=("Segoe UI", 9, "bold"), padx=9, pady=6,
        cursor="hand2"
    ).pack(side="left", padx=(0, 6))

    tk.Button(
        action_bar2, text="Save Chat",
        command=lambda: save_chat_now(),
        bg="#dcfce7", fg="#166534", relief="flat",
        font=("Segoe UI", 9, "bold"), padx=9, pady=6,
        cursor="hand2"
    ).pack(side="left", padx=(0, 6))

    tk.Button(
        action_bar2, text="Simulate Parent Reply",
        command=lambda: simulate_parent_reply(),
        bg="#dbeafe", fg="#1d4ed8", relief="flat",
        font=("Segoe UI", 9, "bold"), padx=9, pady=6,
        cursor="hand2"
    ).pack(side="left", padx=(0, 6))

    tk.Button(
        action_bar2, text="Clear Chat",
        command=lambda: clear_chat(),
        bg="#fee2e2", fg="#991b1b", relief="flat",
        font=("Segoe UI", 9, "bold"), padx=9, pady=6,
        cursor="hand2"
    ).pack(side="left")

    # Scrollable message canvas.
    history_frame = tk.Frame(chat, bg="#eaf2ef")
    # Conversation history is retained internally but not displayed.

    canvas = tk.Canvas(
        history_frame, bg="#eaf2ef", highlightthickness=0, bd=0
    )
    history_scroll = ttk.Scrollbar(
        history_frame, orient="vertical", command=canvas.yview
    )
    canvas.configure(yscrollcommand=history_scroll.set)
    history_scroll.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    messages_frame = tk.Frame(canvas, bg="#eaf2ef")
    canvas_window = canvas.create_window(
        (0, 0), window=messages_frame, anchor="nw"
    )

    def update_scroll_region(_event=None):
        canvas.configure(scrollregion=canvas.bbox("all"))

    def fit_messages(event):
        canvas.itemconfigure(canvas_window, width=event.width)

    messages_frame.bind("<Configure>", update_scroll_region)
    canvas.bind("<Configure>", fit_messages)

    def on_mousewheel(event):
        return _table_first_wheel(event, None, canvas)

    for wheel_event in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
        canvas.bind_all(wheel_event, on_mousewheel, add="+")


    # ---------- Message composer ----------
    composer = tk.Frame(chat, bg="white")
    # Message composer intentionally not displayed.

    attachment_label = tk.Label(
        composer, text="No attachment selected",
        font=("Segoe UI", 9), bg="white", fg=MUTED
    )
    attachment_label.pack(anchor="w", pady=(0, 5))

    message_entry = tk.Text(
        composer, height=4, wrap="word",
        font=("Segoe UI", 11), relief="solid", bd=1,
        padx=10, pady=8, undo=True
    )
    message_entry.pack(fill="x", pady=(0, 8))

    tk.Label(
        composer,
        text="Enter = send  •  Ctrl+Enter = new line  •  Demo messages only",
        font=("Segoe UI", 8), bg="white", fg=MUTED
    ).pack(anchor="w", pady=(0, 6))

    button_row = tk.Frame(composer, bg="white")
    button_row.pack(fill="x")

    def show_emoji_menu():
        menu = tk.Menu(win, tearoff=0)
        for emoji in (
            "😊", "😀", "🌸", "💚", "❤️", "🙏", "📚", "📅",
            "📊", "📝", "📄", "🎉", "✨", "👍", "🤝", "🏖️"
        ):
            menu.add_command(
                label=emoji,
                command=lambda value=emoji: message_entry.insert("insert", value)
            )
        try:
            menu.tk_popup(
                win.winfo_pointerx(),
                win.winfo_pointery()
            )
        finally:
            menu.grab_release()

    def save_chat_now():
        if not refresh_connect_session():
            messagebox.showwarning(
                "Session Expired",
                "Your account is inactive or unavailable. Please log in again.",
                parent=win
            )
            return

        chats_ok = persist_chats()
        contacts_ok = persist_contacts()
        if chats_ok and contacts_ok:
            messagebox.showinfo(
                "Saved 💾",
                "Chat history aur contact data local files mein save ho gaya. 💚",
                parent=win
            )

    # ---------- Contact and message operations ----------
    def selected_contact():
        cid = selected["id"]
        if not cid:
            messagebox.showinfo(
                "Choose Contact", "Please select a contact first.", parent=win
            )
            return None
        for item in all_contacts():
            if item["id"] == cid:
                return item
        messagebox.showwarning(
            "Contact Unavailable", "This contact is no longer available.", parent=win
        )
        return None

    def selected_index():
        value = contact_list.curselection()
        return value[0] if value else None

    def refresh_contacts(keep_id=None):
        nonlocal visible_contacts
        visible_contacts = []
        contact_rows.clear()
        contact_list.delete(0, "end")
        query = search_var.get().strip().casefold()

        for item in all_contacts():
            searchable = (
                item["name"] + " " + item["id"] + " " +
                item.get("phone", "") + " " + item.get("kind", "")
            ).casefold()
            if query and query not in searchable:
                continue

            visible_contacts.append(item)
            marker = "●" if conversations.get(item["id"]) else "○"
            identifier = f' ({item["id"]})' if item.get("kind", "").casefold() == "student" else ""
            display = f'{marker}  {item["name"]}{identifier}  |  {item["kind"]}'
            contact_list.insert("end", display)
            contact_rows[item["id"]] = len(visible_contacts) - 1

        target = keep_id or selected["id"]
        if target in contact_rows:
            index = contact_rows[target]
            contact_list.selection_set(index)
            contact_list.activate(index)
        elif visible_contacts:
            contact_list.selection_set(0)
            contact_list.activate(0)
            selected["id"] = visible_contacts[0]["id"]
        else:
            selected["id"] = None

        if selected["id"]:
            render_history()
        else:
            title_label.config(text="No contacts found")
            subtitle_label.config(text="Add a contact or change the search.")
            clear_message_view()

    def clear_message_view():
        for widget in messages_frame.winfo_children():
            widget.destroy()
        tk.Label(
            messages_frame,
            text="No conversation selected.",
            font=("Segoe UI", 11), bg="#eaf2ef", fg=MUTED, pady=30
        ).pack(fill="x")

    def render_history():
        for widget in messages_frame.winfo_children():
            widget.destroy()

        item = selected_contact()
        if item is None:
            title_label.config(text="Choose a contact")
            subtitle_label.config(text="Select a contact on the left.")
            clear_message_view()
            return

        title_label.config(text=f'{item["name"]}  ·  {item["id"]}')
        detail = item.get("phone") or "No phone number saved"
        subtitle_label.config(
            text=f'{item.get("kind", "Contact")} | {detail} | Contact details & PDF reports'
        )

        records = conversations.get(item["id"], [])
        if not records:
            tk.Label(
                messages_frame,
                text="This is a new conversation.\nWrite a message below to begin.",
                font=("Segoe UI", 11), bg="#eaf2ef", fg=MUTED, pady=30
            ).pack(fill="x")
        else:
            for record in records:
                if not isinstance(record, dict):
                    continue

                role = record.get("role", "System")
                stamp = record.get("time", "")
                text = str(record.get("text", ""))
                mid = record.get("mid")
                is_school = role == "School"

                row = tk.Frame(messages_frame, bg="#eaf2ef")
                row.pack(fill="x", padx=12, pady=5)

                bubble_bg = "#d9fdd3" if is_school else "#ffffff"
                bubble = tk.Frame(row, bg=bubble_bg, padx=10, pady=7)
                bubble.pack(
                    side="right" if is_school else "left",
                    anchor="e" if is_school else "w"
                )

                role_label = tk.Label(
                    bubble, text=role,
                    font=("Segoe UI", 9, "bold"),
                    bg=bubble_bg, fg=GREEN if is_school else "#1d4ed8"
                )
                role_label.pack(anchor="w")

                body_label = tk.Label(
                    bubble, text=text, font=("Segoe UI", 11),
                    bg=bubble_bg, fg=TEXT, justify="left",
                    anchor="w", wraplength=650
                )
                body_label.pack(anchor="w", pady=(3, 3))

                tk.Label(
                    bubble, text=stamp, font=("Segoe UI", 8),
                    bg=bubble_bg, fg=MUTED
                ).pack(anchor="e")

                controls = tk.Frame(bubble, bg=bubble_bg)
                controls.pack(anchor="e", pady=(4, 0))

                tk.Button(
                    controls, text="Edit",
                    command=lambda message_id=mid: edit_message(message_id),
                    font=("Segoe UI", 8), relief="flat",
                    bg=bubble_bg, fg="#1d4ed8", cursor="hand2"
                ).pack(side="left", padx=2)

                tk.Button(
                    controls, text="Delete",
                    command=lambda message_id=mid: delete_message(message_id),
                    font=("Segoe UI", 8), relief="flat",
                    bg=bubble_bg, fg="#b91c1c", cursor="hand2"
                ).pack(side="left", padx=2)

        canvas.update_idletasks()
        canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.yview_moveto(1.0)

    def add_message(role, text):
        item = selected_contact()
        if item is None:
            return False

        # Keep a reference to the existing conversation so a failed save
        # can remove only the new message without losing earlier messages.
        key = item["id"]
        existing = conversations.get(key)
        conversation_existed = existing is not None

        if existing is None:
            existing = []
            conversations[key] = existing

        message = {
            "mid": uuid.uuid4().hex,
            "role": role,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "text": text
        }
        existing.append(message)

        if persist_chats():
            refresh_contacts(key)
            return True

        # Roll back the unsaved message in memory as well.
        existing[:] = [
            record for record in existing
            if record.get("mid") != message["mid"]
        ]

        if not conversation_existed and not existing:
            conversations.pop(key, None)

        render_history()
        refresh_contacts(key)
        return False

    def send_school_message():
        if not refresh_connect_session():
            messagebox.showwarning(
                "Session Expired",
                "Your account is inactive or unavailable. Please log in again.",
                parent=win
            )
            return

        item = selected_contact()
        if item is None:
            return

        text = message_entry.get("1.0", "end-1c").strip()
        attachment = selected["attachment"]

        if not text and not attachment:
            messagebox.showinfo(
                "Empty Message", "Write a message or select an attachment.", parent=win
            )
            return

        parts = []
        if text:
            parts.append(text)
        if attachment:
            parts.append(f"[Local attachment selected: {Path(attachment).name}]")

        if add_message("School", "\n".join(parts)):
            message_entry.delete("1.0", "end")
            selected["attachment"] = None
            attachment_label.config(text="No attachment selected")

    def chatbot_reply_for_parent(parent_text, item):
        """Local rule-based ClassIQ AI reply using recorded workbook data."""
        import re

        q = str(parent_text or "").casefold()
        sid = str(
            item.get("linked_student_id")
            or item.get("id")
            or ""
        ).strip()

        def read_sheet(sheet_name):
            try:
                frame = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name)
                frame.columns = [str(c).strip() for c in frame.columns]
                return frame
            except Exception:
                return pd.DataFrame()

        def student_rows(sheet_name):
            frame = read_sheet(sheet_name)
            if frame.empty or "Student_ID" not in frame.columns:
                return frame.iloc[0:0]
            frame = frame[
                frame["Student_ID"].astype(str).str.strip().str.casefold()
                == sid.casefold()
            ].copy()
            return _connect_filter_sheet_year(frame, sheet_name, read_sheet)

        def fmt_date(value):
            try:
                if pd.isna(value):
                    return ""
                return pd.to_datetime(value).strftime("%d %b %Y")
            except Exception:
                return str(value)

        def fmt_value(value):
            try:
                if pd.isna(value):
                    return "Not recorded"
            except Exception:
                pass
            return str(value)

        greeting = any(word in q for word in (
            "salam", "assalam", "hello", "hi ", "hey", "aoa",
            "السلام", "اسلام علیکم", "assalamu"
        ))
        attendance_question = any(word in q for word in (
            "attendance", "present", "absent", "late", "hazir",
            "ghair hazir", "school aya", "school aaya",
            "حاضری", "غیر حاضر"
        ))
        marks_question = any(word in q for word in (
            "marks", "result", "grade", "score", "percentage",
            "number", "exam", "test", "quiz", "نمبر", "نتیجہ"
        ))
        assignment_question = any(word in q for word in (
            "assignment", "homework", "task", "اسائنمنٹ", "ہوم ورک"
        ))
        leave_question = any(word in q for word in (
            "leave", "chutti", "chhutti", "absent application",
            "چھٹی", "رخصت"
        ))
        report_question = any(word in q for word in (
            "report", "pdf", "progress", "performance", "رپورٹ"
        ))
        thanks = any(word in q for word in (
            "thank", "thanks", "shukriya", "meharbani", "شکریہ"
        ))

        if thanks:
            return (
                "Aapka bohat shukriya! 😊💚\n\n"
                "ClassIQ AI aapki madad ke liye hazir hai. "
                "Mazeed sawal ho to zaroor batayein. 📚✨"
            )

        if greeting and not any((
            attendance_question, marks_question,
            assignment_question, leave_question, report_question
        )):
            return (
                "🌸 وعلیکم السلام، Dear Parent!\n\n"
                "ClassIQ AI mein khush aamdeed! 💚📚\n\n"
                "Aap attendance 📅, marks 📊, assignments 📝, "
                "leave 🏖️ ya student progress report 📄 ke baare mein "
                "pooch sakte hain.\n\n"
                "Main available school record ke mutabiq madad karunga. "
                "Agar kisi baat ki tasdeeq zaroori hui to teacher se "
                "verify karwaya jayega. 😊"
            )

        if attendance_question:
            df = student_rows("02_Attendance")
            if df.empty:
                return (
                    "📅 Attendance ke baare mein aapka sawal mil gaya.\n\n"
                    "Is student ke liye attendance sheet mein matching "
                    "record nahi mila. Is liye main present ya absent ka "
                    "andaza nahi lagaunga. 🙏\n\n"
                    "Teacher record verify karke aapko jawab denge. 💚"
                )

            date_col = "Date" if "Date" in df.columns else None
            if date_col:
                df = df.sort_values(date_col, ascending=False, na_position="last")

            lines = []
            for _, row in df.head(5).iterrows():
                date = fmt_date(row.get("Date", ""))
                status = fmt_value(row.get("Status", "Not recorded"))
                lines.append(f"• {date or 'Date not recorded'} — {status}")

            return (
                "📅 Student Attendance Update\n\n"
                + "\n".join(lines)
                + "\n\nℹ️ Ye sirf workbook mein maujood recorded entries hain. "
                "Jis din ka record nahi hai usay absent nahi maana gaya.\n\n"
                "Mazeed tasdeeq chahiye ho to teacher se rabta kar sakte hain. 💚"
            )

        if marks_question:
            df = student_rows("08_Marks")
            if df.empty:
                return (
                    "📊 Marks/result ke baare mein aapka sawal mil gaya.\n\n"
                    "Is student ke liye matching marks record nahi mila. "
                    "Main koi number ya result khud se nahi banaunga. 🙏\n\n"
                    "Teacher se result verify karwaya jayega. 📚💚"
                )

            lines = []
            for _, row in df.tail(8).iloc[::-1].iterrows():
                kind = fmt_value(row.get("Type", "Assessment"))
                topic = fmt_value(row.get("Topic", ""))
                obtained = fmt_value(row.get("Obtained_Marks", ""))
                total = fmt_value(row.get("Total_Marks", ""))
                pct = fmt_value(row.get("Percentage", ""))
                date = fmt_date(row.get("Assessment_Date", ""))

                line = f"• {kind}"
                if topic not in ("", "nan", "None", "Not recorded"):
                    line += f" — {topic}"
                line += f": {obtained}/{total}"
                if pct not in ("", "nan", "None", "Not recorded"):
                    line += f" ({pct}%)"
                if date:
                    line += f" — {date}"
                lines.append(line)

            return (
                "📊 Recorded Assessment Details\n\n"
                + "\n".join(lines)
                + "\n\nℹ️ Ye available recorded marks hain; missing "
                "information ko result nahi samjha gaya.\n"
                "Kisi correction ya confirmation ke liye teacher verify karenge. 💚"
            )

        if assignment_question:
            df = student_rows("04_Assignment_Status")
            if df.empty:
                return (
                    "📝 Assignment ke baare mein aapka sawal mil gaya.\n\n"
                    "Filhal is student ka assignment-status record "
                    "available nahi mila. Is liye main pending ya submitted "
                    "hone ka andaza nahi lagaunga. 🙏\n\n"
                    "Teacher se status confirm karwaya jayega. 📚"
                )

            lines = []
            for _, row in df.tail(8).iloc[::-1].iterrows():
                title = fmt_value(row.get("Assignment_ID", "Assignment"))
                status = fmt_value(row.get("Status", "Not recorded"))
                lines.append(f"• {title}: {status}")

            return (
                "📝 Assignment Status\n\n"
                + "\n".join(lines)
                + "\n\nAgar kisi specific assignment ki tafseel chahiye "
                "to uska naam/ID bhej dein. 😊💚"
            )

        if leave_question:
            df = student_rows("09_Leaves")
            if df.empty:
                return (
                    "🏖️ Leave record ke baare mein aapka sawal mil gaya.\n\n"
                    "Workbook mein is student ka matching leave record "
                    "nahi mila. Iska matlab ye nahi ke leave request zaroor "
                    "reject hui hai ya submit nahi hui.\n\n"
                    "Teacher se tasdeeq karwa lete hain. 💚"
                )

            lines = []
            for _, row in df.tail(5).iloc[::-1].iterrows():
                start_date = fmt_date(row.get("Start_Date", ""))
                end_date = fmt_date(row.get("End_Date", ""))
                status = fmt_value(row.get("Status", "Not recorded"))
                lines.append(
                    f"• {start_date or 'Start date unavailable'}"
                    f" to {end_date or 'End date unavailable'} — {status}"
                )

            return (
                "🏖️ Recorded Leave Details\n\n"
                + "\n".join(lines)
                + "\n\nKisi update ke liye teacher se verify karwaya jayega. 😊"
            )

        if report_question:
            return (
                "📄 Student Progress Report\n\n"
                "Report banane ke liye teacher ClassIQ Connect mein "
                "'Full Report PDF' select kar sakte hain. 📊\n\n"
                "Report share karne se pehle records verify karna zaroori hai. "
                "Aap report ke liye teacher se request bhi kar sakte hain. 💚"
            )

        return (
            "🌸 Assalam-o-Alaikum, Dear Parent!\n\n"
            "Aapka message mil gaya. 💚😊\n\n"
            "Main aapki baat samajhne ki koshish kar raha hoon, lekin "
            "is sawal ka verified jawab available information se tayyar "
            "nahi kar sakta.\n\n"
            "📚 Aap attendance, marks/result, assignment status, leave "
            "ya progress report ke baare mein pooch sakte hain.\n\n"
            "Agar sawal in mein se kisi topic se related nahi hai, to "
            "teacher aapko tasdeeq karke jawab denge. 🤝"
        )

    def simulate_parent_reply():
        if not refresh_connect_session():
            messagebox.showwarning(
                "Session Expired",
                "Your account is inactive or unavailable. Please log in again.",
                parent=win
            )
            return

        item = selected_contact()
        if item is None:
            return

        text = message_entry.get("1.0", "end-1c").strip()
        if not text:
            messagebox.showinfo(
                "Parent Message Demo",
                "Message box mein parent ka sample message likhein, "
                "phir 'Simulate Parent Reply' dabayein.",
                parent=win
            )
            return

        if add_message("Parent (demo)", text):
            message_entry.delete("1.0", "end")
            reply = chatbot_reply_for_parent(text, item)
            add_message("ClassIQ AI (local demo)", reply)

    def require_connect_admin(action="this action"):
        """Allow shared contact/chat modifications only for an active Admin."""
        try:
            from app.security.teacher_auth import get_active_teacher_session

            if (
                isinstance(current_user, dict)
                and current_user.get("teacher_id") == "LOCAL_OPEN_ACCESS"
            ):
                latest_user = current_user.copy()
            elif not isinstance(current_user, dict):
                latest_user = None
            else:
                latest_user = get_active_teacher_session(
                    current_user.get("teacher_id")
                )

            if not latest_user:
                messagebox.showwarning(
                    "Session Expired",
                    "Your account is unavailable or inactive. Please log in again.",
                    parent=win
                )
                return False

            current_user.clear()
            current_user.update(latest_user)

            if str(current_user.get("role", "")).casefold() != "admin":
                messagebox.showwarning(
                    "Admin Only",
                    f"Only an active Admin can perform {action}.",
                    parent=win
                )
                return False

            return True

        except Exception as exc:
            messagebox.showerror(
                "Access Check Failed",
                f"Permission could not be verified. Action blocked.\\n{exc}",
                parent=win
            )
            return False

    def edit_message(message_id):
        if not require_connect_admin("editing messages"):
            return

        item = selected_contact()
        if item is None or not message_id:
            return

        records = conversations.get(item["id"], [])
        record = next(
            (r for r in records if r.get("mid") == message_id), None
        )
        if record is None:
            messagebox.showwarning(
                "Message", "This message could not be found.", parent=win
            )
            return

        new_text = simpledialog.askstring(
            "Edit Message",
            "Update this local demo message:",
            initialvalue=record.get("text", ""),
            parent=win
        )
        if new_text is None:
            return

        new_text = new_text.strip()
        if not new_text:
            messagebox.showinfo(
                "Empty Message", "A message cannot be empty.", parent=win
            )
            return

        record["text"] = new_text
        record["edited"] = True
        record["edited_time"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        if persist_chats():
            render_history()

    def delete_message(message_id):
        if not require_connect_admin("deleting messages"):
            return
        item = selected_contact()
        if item is None or not message_id:
            return

        if not messagebox.askyesno(
            "Delete Message",
            "Delete this message from the local demo history?",
            parent=win
        ):
            return

        key = item["id"]
        conversations[key] = [
            r for r in conversations.get(key, [])
            if r.get("mid") != message_id
        ]
        if persist_chats():
            refresh_contacts(key)

    def clear_chat():
        if not require_connect_admin("clearing conversations"):
            return
        item = selected_contact()
        if item is None:
            return

        if not conversations.get(item["id"]):
            messagebox.showinfo("Clear Chat", "This conversation is already empty.", parent=win)
            return

        if messagebox.askyesno(
            "Clear Conversation",
            f'Permanently delete all local messages for {item["name"]}?',
            parent=win
        ):
            conversations[item["id"]] = []
            if persist_chats():
                render_history()
                refresh_contacts(item["id"])

    def add_contact():
        if not require_connect_admin("adding contacts"):
            return
        name = simpledialog.askstring(
            "New Contact", "Enter student or parent contact name:", parent=win
        )
        if name is None:
            return
        name = name.strip()
        if not name:
            messagebox.showinfo("New Contact", "Name cannot be empty.", parent=win)
            return

        phone = simpledialog.askstring(
            "Contact Number", "Enter phone number (optional):", parent=win
        )
        phone = (phone or "").strip()
        kind = simpledialog.askstring(
            "Contact Type", "Enter contact type (Parent / Guardian / Other):",
            initialvalue="Parent", parent=win
        )
        kind = (kind or "Parent").strip() or "Parent"

        cid = "LOCAL-" + uuid.uuid4().hex[:8].upper()
        contact_data["custom"].append({
            "id": cid,
            "name": name,
            "phone": phone,
            "kind": kind,
            "created": datetime.now().strftime("%Y-%m-%d %H:%M")
        })
        if persist_contacts():
            refresh_contacts(cid)

    def rename_contact():
        if not require_connect_admin("renaming contacts"):
            return
        item = selected_contact()
        if item is None:
            return

        name = simpledialog.askstring(
            "Rename Contact", "Enter the new display name:",
            initialvalue=item["name"], parent=win
        )
        if name is None:
            return
        name = name.strip()
        if not name:
            messagebox.showinfo("Rename Contact", "Name cannot be empty.", parent=win)
            return

        cid = item["id"]
        override = contact_data["overrides"].setdefault(cid, {})
        override["name"] = name

        phone = simpledialog.askstring(
            "Contact Number",
            "Update phone number (leave blank to keep existing):",
            initialvalue=item.get("phone", ""), parent=win
        )
        if phone is not None and phone.strip():
            override["phone"] = phone.strip()

        if persist_contacts():
            refresh_contacts(cid)

    def delete_contact():
        if not require_connect_admin("removing contacts"):
            return
        item = selected_contact()
        if item is None:
            return

        if not messagebox.askyesno(
            "Remove Contact",
            f'Remove {item["name"]} from ClassIQ Connect and delete its local chat history?\n\n'
            "This does not delete the original Excel student record.",
            parent=win
        ):
            return

        cid = item["id"]
        if item.get("custom"):
            contact_data["custom"] = [
                c for c in contact_data["custom"] if c.get("id") != cid
            ]
        else:
            if cid not in contact_data["hidden"]:
                contact_data["hidden"].append(cid)

        contact_data["overrides"].pop(cid, None)
        conversations.pop(cid, None)
        selected["id"] = None

        if persist_contacts() and persist_chats():
            refresh_contacts()

    # CLASSIQ_CONNECT_PRO_UPGRADE_V1
    def open_reports_folder():
        """Open the dedicated local folder for ClassIQ Connect PDF reports."""
        folder = ROOT / "exports" / "ClassIQ_Connect_Reports"
        try:
            folder.mkdir(parents=True, exist_ok=True)
            os.startfile(str(folder))
        except Exception as exc:
            messagebox.showerror(
                "Reports Folder",
                f"Could not open the reports folder:\n{exc}",
                parent=win
            )

    def manage_parent_contact():
        """Save one preferred parent/guardian contact for an Excel student."""
        try:
            from app.security.teacher_auth import get_active_teacher_session

            if (
                isinstance(current_user, dict)
                and current_user.get("teacher_id") == "LOCAL_OPEN_ACCESS"
            ):
                latest_user = current_user.copy()
            elif not isinstance(current_user, dict):
                latest_user = None
            else:
                latest_user = get_active_teacher_session(
                    current_user.get("teacher_id")
                )

            if not latest_user:
                messagebox.showwarning(
                    "Session Expired",
                    "Your account is unavailable or inactive. Please log in again.",
                    parent=win
                )
                return

            current_user.clear()
            current_user.update(latest_user)

            if str(current_user.get("role", "")).casefold() not in ("admin", "teacher"):
                messagebox.showwarning(
                    "Access Denied",
                    "Only an active Admin or Teacher can manage parent details.",
                    parent=win
                )
                return

        except Exception as exc:
            messagebox.showerror(
                "Access Check Failed",
                f"Permission could not be verified. Action blocked.\\n{exc}",
                parent=win
            )
            return

        item = selected_contact()
        if item is None:
            return

        if item.get("custom"):
            messagebox.showinfo(
                "Parent Details",
                "Select the student's Excel contact first. "
                "Parent details are linked to student records.",
                parent=win
            )
            return

        cid = item["id"]
        override = contact_data["overrides"].setdefault(cid, {})

        parent_name = simpledialog.askstring(
            "Parent Details",
            "Mother or Father's name:",
            initialvalue=override.get("parent_name", ""),
            parent=win
        )
        if parent_name is None:
            return
        parent_name = parent_name.strip()
        if not parent_name:
            messagebox.showinfo(
                "Parent Details", "Parent name is required.", parent=win
            )
            return

        relation = simpledialog.askstring(
            "Parent Relationship",
            "Enter Mother or Father:",
            initialvalue=override.get("parent_relation", "Father"),
            parent=win
        )
        if relation is None:
            return
        relation = relation.strip().title()
        if relation not in ("Mother", "Father"):
            messagebox.showinfo(
                "Parent Relationship",
                "Please enter Mother or Father.",
                parent=win
            )
            return

        phone = simpledialog.askstring(
            "Parent Phone Number",
            "Enter the parent's phone number:",
            initialvalue=override.get("phone", item.get("phone", "")),
            parent=win
        )
        if phone is None:
            return
        phone = phone.strip()
        if not phone:
            messagebox.showinfo(
                "Parent Phone Number",
                "Please enter a phone number.",
                parent=win
            )
            return

        email = simpledialog.askstring(
            "Parent Email (Optional)",
            "Enter parent's email address (optional):",
            initialvalue=override.get("email", ""),
            parent=win
        )
        if email is None:
            return
        email = email.strip()
        if email and ("@" not in email or "." not in email.rsplit("@", 1)[-1]):
            messagebox.showwarning(
                "Invalid Email",
                "Email address check karein, ya field blank chhor dein.",
                parent=win
            )
            return

        # Store details in the local Connect contacts JSON, not in Excel.
        override["parent_name"] = parent_name
        override["parent_relation"] = relation
        override["phone"] = phone
        override["email"] = email
        override["kind"] = "Parent"

        if persist_contacts():
            render_history()
            messagebox.showinfo(
                "Parent Details Saved",
                f"{relation}: {parent_name}\n"
                f"Number: {phone}\n"
                f"Email: {email or '(Not provided)'}\n\n"
                "Details saved locally. Real WhatsApp/email delivery "
                "is not enabled by this local demo.",
                parent=win
            )

    def generate_student_pdf(report_kind):
        """Create a professionally styled student attendance or marks PDF."""
        if not refresh_connect_session():
            messagebox.showwarning(
                "Session Expired",
                "Your account is inactive or unavailable. Please log in again.",
                parent=win
            )
            return

        item = selected_contact()
        if item is None:
            messagebox.showwarning(
                "Select Student",
                "Please select a student first.",
                parent=win
            )
            return

        if item.get("custom"):
            messagebox.showinfo(
                "Select Student",
                "Please select a student loaded from the Excel student sheet.",
                parent=win
            )
            return

        if report_kind == "attendance":
            sheet_name = "02_Attendance"
            title = "STUDENT ATTENDANCE REPORT"
            wanted_columns = [
                "Date", "Status", "Time", "Verification", "Remarks"
            ]
        elif report_kind == "marks":
            sheet_name = "08_Marks"
            title = "STUDENT ACADEMIC PERFORMANCE REPORT"
            wanted_columns = [
                "Assessment_Date", "Type", "Topic", "Total_Marks",
                "Obtained_Marks", "Percentage", "Grade"
            ]
        else:
            messagebox.showerror(
                "PDF Report", "Unknown report type.", parent=win
            )
            return

        try:
            students_df = pd.read_excel(
                EXCEL_FILE, sheet_name="01_Students"
            )
            data_df = pd.read_excel(
                EXCEL_FILE, sheet_name=sheet_name
            )

            student_rows = students_df[
                students_df["Student_ID"].astype(str).str.strip()
                == str(item["id"]).strip()
            ]

            if student_rows.empty:
                messagebox.showwarning(
                    "Student Not Found",
                    "Selected student ID was not found in the workbook.",
                    parent=win
                )
                return

            student_row = student_rows.iloc[0]
            records = data_df[
                data_df["Student_ID"].astype(str).str.strip()
                == str(item["id"]).strip()
            ].copy()
            records = _connect_filter_sheet_year(records, sheet_name)

            output_folder = ROOT / "exports" / "ClassIQ_Connect_Reports"
            output_folder.mkdir(parents=True, exist_ok=True)

            safe_id = "".join(
                char for char in str(item["id"])
                if char.isalnum() or char in ("-", "_")
            ) or "student"

            default_name = (
                f"{safe_id}_{report_kind}_"
                f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            )

            # Automatically save each generated report without overwriting
            # an earlier report. "Save a Copy" remains available separately.
            candidate = output_folder / default_name
            original_stem = candidate.stem
            original_suffix = candidate.suffix or ".pdf"
            counter = 2

            while candidate.exists():
                candidate = output_folder / (
                    f"{original_stem}_{counter}{original_suffix}"
                )
                counter += 1

            output_path = str(candidate)

            styles = getSampleStyleSheet()

            navy = colors.HexColor("#142D4E")
            green = colors.HexColor("#087F68")
            pale_green = colors.HexColor("#E8F5F0")
            pale_blue = colors.HexColor("#EEF3F9")
            border = colors.HexColor("#CFD8E3")
            muted = colors.HexColor("#526174")
            white = colors.white

            title_style = ParagraphStyle(
                "ClassIQReportTitle",
                parent=styles["Title"],
                fontName="Helvetica-Bold",
                fontSize=17,
                leading=21,
                textColor=white,
                alignment=0,
                spaceAfter=3
            )

            subtitle_style = ParagraphStyle(
                "ClassIQReportSubtitle",
                parent=styles["Normal"],
                fontName="Helvetica",
                fontSize=8,
                leading=11,
                textColor=white
            )

            section_style = ParagraphStyle(
                "ClassIQSection",
                parent=styles["Heading3"],
                fontName="Helvetica-Bold",
                fontSize=10,
                leading=13,
                textColor=navy,
                spaceBefore=5,
                spaceAfter=6
            )

            body_style = ParagraphStyle(
                "ClassIQReportBody",
                parent=styles["BodyText"],
                fontName="Helvetica",
                fontSize=8,
                leading=11,
                textColor=navy,
                wordWrap="CJK"
            )

            small_style = ParagraphStyle(
                "ClassIQReportSmall",
                parent=body_style,
                fontSize=7,
                leading=9,
                textColor=muted
            )

            table_header_style = ParagraphStyle(
                "ClassIQTableHeader",
                parent=small_style,
                fontName="Helvetica-Bold",
                textColor=white,
                fontSize=7,
                leading=9
            )

            def clean_value(value):
                try:
                    if pd.isna(value):
                        return "-"
                except (TypeError, ValueError):
                    pass
                return str(value)

            def safe_paragraph(value, style=body_style):
                return Paragraph(escape(clean_value(value)), style)

            generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            # Read parent details from the local contacts file, not Excel.
            override = contact_data.get("overrides", {}).get(
                str(item["id"]), {}
            )
            parent_name = override.get("parent_name", "")
            parent_relation = override.get("parent_relation", "Parent")
            parent_phone = override.get("phone", "")

            page_width, _ = landscape(A4)
            usable_width = page_width - 32 * mm

            story = []

            # Professional banner with a compact ClassIQ brand mark.
            brand_mark = Paragraph(
                "<b>CI</b>",
                ParagraphStyle(
                    "ClassIQBrandMark",
                    parent=title_style,
                    fontSize=19,
                    leading=23,
                    alignment=1
                )
            )

            banner_text = [
                Paragraph("CLASSIQ AI", title_style),
                Paragraph(
                    "SCHOOL MANAGEMENT & ACADEMIC REPORTING",
                    subtitle_style
                ),
                Spacer(1, 3 * mm),
                Paragraph(escape(title), subtitle_style)
            ]

            banner = Table(
                [[brand_mark, banner_text]],
                colWidths=[23 * mm, usable_width - 23 * mm]
            )
            banner.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), navy),
                ("BACKGROUND", (0, 0), (0, 0), green),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 11),
                ("RIGHTPADDING", (0, 0), (-1, -1), 11),
                ("TOPPADDING", (0, 0), (-1, -1), 12),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 12),
            ]))
            story.extend([banner, Spacer(1, 6 * mm)])

            story.append(Paragraph("STUDENT INFORMATION", section_style))

            student_info = [
                [
                    safe_paragraph("STUDENT NAME", small_style),
                    safe_paragraph(
                        student_row.get("Name", item["name"])
                    ),
                    safe_paragraph("STUDENT ID", small_style),
                    safe_paragraph(item["id"])
                ],
                [
                    safe_paragraph("COURSE", small_style),
                    safe_paragraph(student_row.get("Course", "-")),
                    safe_paragraph("BATCH", small_style),
                    safe_paragraph(student_row.get("Batch", "-"))
                ],
                [
                    safe_paragraph("SECTION", small_style),
                    safe_paragraph(student_row.get("Section", "-")),
                    safe_paragraph("GENERATED", small_style),
                    safe_paragraph(generated_at)
                ]
            ]

            info_table = Table(
                student_info,
                colWidths=[
                    usable_width * 0.16,
                    usable_width * 0.34,
                    usable_width * 0.15,
                    usable_width * 0.35
                ]
            )
            info_table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), pale_blue),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#E1EAF4")),
                ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#E1EAF4")),
                ("GRID", (0, 0), (-1, -1), 0.5, border),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ]))
            story.extend([info_table, Spacer(1, 5 * mm)])

            if parent_name or parent_phone:
                story.append(Paragraph("PARENT / GUARDIAN CONTACT", section_style))

                parent_info = [[
                    safe_paragraph("PARENT NAME", small_style),
                    safe_paragraph(parent_name or "-"),
                    safe_paragraph("RELATIONSHIP", small_style),
                    safe_paragraph(parent_relation or "Parent"),
                    safe_paragraph("CONTACT", small_style),
                    safe_paragraph(parent_phone or "-")
                ]]

                parent_widths = [
                    usable_width * 0.14,
                    usable_width * 0.22,
                    usable_width * 0.14,
                    usable_width * 0.15,
                    usable_width * 0.12,
                    usable_width * 0.23
                ]

                parent_table = Table(
                    parent_info,
                    colWidths=parent_widths
                )
                parent_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), pale_green),
                    ("GRID", (0, 0), (-1, -1), 0.5, border),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 7),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                ]))
                story.extend([parent_table, Spacer(1, 5 * mm)])

            story.append(Paragraph("REPORT SUMMARY", section_style))

            if report_kind == "attendance":
                if not records.empty and "Status" in records.columns:
                    statuses = records["Status"].fillna("").astype(str).str.upper()
                    present_count = int(statuses.isin(["PRESENT", "P"]).sum())
                    late_count = int(statuses.isin(["LATE", "TARDY"]).sum())
                    absent_count = int(statuses.isin(["ABSENT", "A"]).sum())
                else:
                    present_count = late_count = absent_count = 0

                summary_data = [[
                    safe_paragraph("TOTAL RECORDS", small_style),
                    safe_paragraph(len(records)),
                    safe_paragraph("PRESENT", small_style),
                    safe_paragraph(present_count),
                    safe_paragraph("LATE", small_style),
                    safe_paragraph(late_count),
                    safe_paragraph("ABSENT", small_style),
                    safe_paragraph(absent_count)
                ]]
                summary_widths = [
                    usable_width * 0.15, usable_width * 0.08,
                    usable_width * 0.12, usable_width * 0.08,
                    usable_width * 0.08, usable_width * 0.08,
                    usable_width * 0.12, usable_width * 0.29
                ]
                summary_table = Table(
                    summary_data, colWidths=summary_widths
                )
                summary_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), pale_green),
                    ("GRID", (0, 0), (-1, -1), 0.5, border),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("TOPPADDING", (0, 0), (-1, -1), 7),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                ]))
                story.extend([summary_table, Spacer(1, 5 * mm)])

            story.append(Paragraph("DETAILED RECORDS", section_style))

            available_columns = [
                col for col in wanted_columns if col in records.columns
            ]

            if not available_columns:
                # Keep a visible table structure even when there are no rows.
                available_columns = wanted_columns

            table_data = [[
                safe_paragraph(col.replace("_", " "), table_header_style)
                for col in available_columns
            ]]

            if records.empty:
                empty_message = (
                    "No Attendance Records Found"
                    if report_kind == "attendance"
                    else "No Marks Records Found"
                )
                table_data.append([
                    Paragraph(
                        escape(empty_message)
                        + "<br/><font size='7'>No matching records were "
                          "found for this student in the "
                        + escape(sheet_name)
                        + " sheet. Please verify the source records.</font>",
                        body_style
                    )
                ] + [""] * (len(available_columns) - 1))
            else:
                for _, record in records.iterrows():
                    table_data.append([
                        safe_paragraph(record[col])
                        if col in records.columns
                        else safe_paragraph("-")
                        for col in available_columns
                    ])

            col_width = usable_width / max(1, len(available_columns))
            report_table = Table(
                table_data,
                colWidths=[col_width] * len(available_columns),
                repeatRows=1,
                splitByRow=1
            )

            table_commands = [
                ("BACKGROUND", (0, 0), (-1, 0), green),
                ("TEXTCOLOR", (0, 0), (-1, 0), white),
                ("GRID", (0, 0), (-1, -1), 0.5, border),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ]

            for row_index in range(1, len(table_data)):
                if row_index % 2 == 0:
                    table_commands.append((
                        "BACKGROUND", (0, row_index),
                        (-1, row_index), pale_blue
                    ))
                else:
                    table_commands.append((
                        "BACKGROUND", (0, row_index),
                        (-1, row_index), white
                    ))

            if records.empty:
                table_commands.append((
                    "SPAN", (0, 1), (-1, 1)
                ))
                table_commands.append((
                    "BACKGROUND", (0, 1), (-1, 1),
                    colors.HexColor("#F8FAFC")
                ))

            report_table.setStyle(TableStyle(table_commands))
            story.extend([report_table, Spacer(1, 8 * mm)])

            story.append(Paragraph(
                "CONFIDENTIAL SCHOOL REPORT",
                ParagraphStyle(
                    "ClassIQConfidential",
                    parent=small_style,
                    fontName="Helvetica-Bold",
                    textColor=green,
                    alignment=1
                )
            ))
            story.append(Spacer(1, 3 * mm))
            story.append(Paragraph(
                "Generated locally by ClassIQ Connect. Verify the report "
                "before sharing it with a recipient.",
                small_style
            ))

            # Watermark and footer are drawn on every page.
            from reportlab.pdfgen import canvas as pdf_canvas

            class NumberedCanvas(pdf_canvas.Canvas):
                def __init__(self, *args, **kwargs):
                    pdf_canvas.Canvas.__init__(self, *args, **kwargs)
                    self._saved_page_states = []

                def showPage(self):
                    self._saved_page_states.append(dict(self.__dict__))
                    self._startPage()

                def save(self):
                    total_pages = len(self._saved_page_states)
                    for state in self._saved_page_states:
                        self.__dict__.update(state)
                        self.draw_page_decoration(total_pages)
                        pdf_canvas.Canvas.showPage(self)
                    pdf_canvas.Canvas.save(self)

                def draw_page_decoration(self, total_pages):
                    width, height = landscape(A4)
                    self.saveState()

                    # Light, diagonal watermark behind the page content.
                    self.setFillColor(colors.HexColor("#F0F3F6"))
                    self.setFont("Helvetica-Bold", 30)
                    self.translate(width / 2, height / 2)
                    self.rotate(32)
                    self.drawCentredString(0, 0, "CLASSIQ AI OFFICIAL")
                    self.restoreState()

                    self.setStrokeColor(border)
                    self.setLineWidth(0.5)
                    self.line(
                        16 * mm, 12 * mm,
                        width - 16 * mm, 12 * mm
                    )

                    self.setFillColor(muted)
                    self.setFont("Helvetica", 7)
                    self.drawString(
                        16 * mm, 7 * mm,
                        "Generated: " + generated_at
                    )
                    self.drawRightString(
                        width - 16 * mm, 7 * mm,
                        f"Page {self._pageNumber} of {total_pages}"
                    )

                    # Signature area at the lower-right of the page.
                    self.setStrokeColor(muted)
                    signature_x = width - 66 * mm
                    signature_y = 23 * mm
                    self.line(
                        signature_x, signature_y,
                        width - 16 * mm, signature_y
                    )
                    self.setFont("Helvetica", 7)
                    self.drawCentredString(
                        (signature_x + width - 16 * mm) / 2,
                        18 * mm,
                        "Principal / Authorized Signature"
                    )

            document = SimpleDocTemplate(
                output_path,
                pagesize=landscape(A4),
                rightMargin=16 * mm,
                leftMargin=16 * mm,
                topMargin=14 * mm,
                bottomMargin=30 * mm,
                title=title,
                author="ClassIQ AI"
            )

            document.build(story, canvasmaker=NumberedCanvas)

            messagebox.showinfo(
                "PDF Created",
                f"Professional report saved successfully:\n{output_path}\n\n"
                "Please open and verify the report before sharing.",
                parent=win
            )
            return output_path

        except Exception as exc:
            messagebox.showerror(
                "PDF Report Error",
                f"Could not generate the report:\n{exc}",
                parent=win
            )


    # CLASSIQ_PARENT_DIRECTORY_V1
    def manage_parents_directory():
        """Manage local parent contacts linked to a student; Excel is read-only."""
        if not refresh_connect_session():
            messagebox.showwarning(
                "Session Expired",
                "Your account is inactive or unavailable. Please log in again.",
                parent=win
            )
            return

        role = str((current_user or {}).get("role", "")).strip().casefold()
        if role not in ("admin", "teacher"):
            messagebox.showwarning(
                "Access Denied", "You are not authorized to access parent contacts.",
                parent=win
            )
            return

        directory = tk.Toplevel(win)
        directory.title("ClassIQ AI | Parents Contacts")
        directory.geometry("760x470")
        directory.minsize(560, 350)
        directory.configure(bg=BG)

        tk.Label(
            directory, text="Parents Contacts",
            font=("Segoe UI", 17, "bold"), bg=BG, fg=TEXT
        ).pack(anchor="w", padx=18, pady=(16, 2))
        tk.Label(
            directory,
            text="Parent numbers are saved locally and linked to a student ID.",
            font=("Segoe UI", 9), bg=BG, fg=MUTED
        ).pack(anchor="w", padx=18, pady=(0, 12))

        search_frame = tk.Frame(directory, bg=BG)
        search_frame.pack(fill="x", padx=18, pady=(0, 8))

        tk.Label(
            search_frame,
            text="Search contacts:",
            bg=BG,
            fg=TEXT,
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 8))

        parent_search_var = tk.StringVar()
        parent_search_entry = ttk.Entry(
            search_frame,
            textvariable=parent_search_var
        )
        parent_search_entry.pack(side="left", fill="x", expand=True)

        table_frame = tk.Frame(directory, bg="white")
        table_frame.pack(fill="both", expand=True, padx=18, pady=(0, 12))

        columns = ("parent", "phone", "email", "student", "student_id")
        tree = ttk.Treeview(
            table_frame, columns=columns, show="headings", height=10
        )
        headings = {
            "parent": ("Parent / Guardian", 165),
            "phone": ("Mobile Number", 125),
            "email": ("Email Address", 190),
            "student": ("Student", 165),
            "student_id": ("Student ID", 90),
        }
        for col, (label, width) in headings.items():
            tree.heading(col, text=label)
            tree.column(col, width=width, minwidth=75, anchor="w")

        scroll = ttk.Scrollbar(
            table_frame, orient="vertical", command=tree.yview
        )
        horizontal_scroll = ttk.Scrollbar(
            table_frame, orient="horizontal", command=tree.xview
        )
        tree.configure(
            yscrollcommand=scroll.set,
            xscrollcommand=horizontal_scroll.set,
        )
        scroll.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        horizontal_scroll.pack(side="bottom", fill="x")

        def populate():
            tree.delete(*tree.get_children())
            # Include saved student-linked parent details.
            overrides = contact_data.get("overrides", {})
            allowed_student_ids = {
                str(student["id"]).strip() for student in students
            }
            for sid, override in overrides.items():
                if str(sid).strip() not in allowed_student_ids:
                    continue
                if not isinstance(override, dict):
                    continue
                phone = str(override.get("phone", "")).strip()
                pname = str(override.get("parent_name", "")).strip()
                if not (phone or pname):
                    continue
                student = next(
                    (s for s in students if str(s["id"]) == str(sid)), None
                )
                tree.insert(
                    "", "end",
                    values=(
                        pname or "(Name not set)",
                        phone or "(Number not set)",
                        str(override.get("email", "")).strip(),
                        student["name"] if student else "(Student not found)",
                        sid
                    )
                )

            # Include standalone contacts explicitly linked to a student.
            for contact in contact_data.get("custom", []):
                if not isinstance(contact, dict):
                    continue
                if str(contact.get("kind", "Parent")).casefold() not in (
                    "parent", "guardian", "mother", "father"
                ):
                    continue
                sid = str(contact.get("linked_student_id", "")).strip()
                if not sid or sid not in allowed_student_ids:
                    continue
                student = next(
                    (s for s in students if str(s["id"]) == sid), None
                )
                tree.insert(
                    "", "end",
                    values=(
                        contact.get("name", "Parent"),
                        contact.get("phone", ""),
                        str(contact.get("email", "")).strip(),
                        student["name"] if student else "(Student not found)",
                        sid
                    )
                )

            query = parent_search_var.get().strip().casefold()
            if query:
                for item_id in tree.get_children():
                    row_values = tree.item(item_id, "values")
                    searchable_text = " ".join(
                        str(value) for value in row_values
                    ).casefold()
                    if query not in searchable_text:
                        tree.delete(item_id)

        parent_search_var.trace_add("write", lambda *_: populate())

        def _on_parent_contacts_mousewheel(event):
            try:
                if event.widget.winfo_toplevel() != tree.winfo_toplevel():
                    return

                if getattr(event, "num", None) == 4:
                    units = -1
                elif getattr(event, "num", None) == 5:
                    units = 1
                else:
                    delta = getattr(event, "delta", 0)
                    if not delta:
                        return "break"
                    units = int(-delta / 120)
                    if units == 0:
                        units = -1 if delta > 0 else 1

                tree.yview_scroll(units, "units")
                return "break"
            except (tk.TclError, AttributeError):
                return

        for wheel_event in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            tree.bind(wheel_event, _on_parent_contacts_mousewheel)


        def add_parent():
            current = selected_contact()
            default_student_id = ""
            if current and not current.get("custom"):
                default_student_id = str(current["id"])

            sid = simpledialog.askstring(
                "Link Student",
                "Enter the student's exact ID / roll number:",
                initialvalue=default_student_id,
                parent=directory
            )
            if sid is None:
                return
            sid = sid.strip()
            student = next((s for s in students if str(s["id"]) == sid), None)
            if not student:
                messagebox.showwarning(
                    "Student Not Found",
                    "ID workbook ki 01_Students sheet mein nahi mila.",
                    parent=directory
                )
                return

            pname = simpledialog.askstring(
                "Parent Name", "Enter parent / guardian name:", parent=directory
            )
            if pname is None:
                return
            pname = pname.strip()
            if not pname:
                messagebox.showwarning(
                    "Parent Name", "Parent name zaroori hai.", parent=directory
                )
                return

            relation = simpledialog.askstring(
                "Relationship", "Enter Mother, Father or Guardian:",
                initialvalue="Father", parent=directory
            )
            if relation is None:
                return
            relation = relation.strip().title()
            if relation not in ("Mother", "Father", "Guardian"):
                messagebox.showwarning(
                    "Relationship",
                    "Mother, Father ya Guardian mein se select/enter karo.",
                    parent=directory
                )
                return

            phone = simpledialog.askstring(
                "Mobile Number", "Enter parent's mobile number:",
                parent=directory
            )
            if phone is None:
                return
            phone = phone.strip()
            if not phone:
                messagebox.showwarning(
                    "Mobile Number", "Mobile number zaroori hai.", parent=directory
                )
                return

            email = simpledialog.askstring(
                "Parent Email (Optional)",
                "Enter parent's email address, or leave blank:",
                parent=directory
            )
            if email is None:
                return
            email = email.strip()
            if email and (
                "@" not in email or "." not in email.rsplit("@", 1)[-1]
            ):
                messagebox.showwarning(
                    "Invalid Email",
                    "Email address check karein, ya field blank chhor dein.",
                    parent=directory
                )
                return

            # Revalidate the active account and student assignment before saving.
            if not refresh_connect_session():
                messagebox.showwarning(
                    "Session Expired",
                    "Your account is inactive or unavailable. Please log in again.",
                    parent=directory
                )
                return

            student = next(
                (s for s in students if str(s.get("id", "")).strip() == sid),
                None
            )
            if not student:
                messagebox.showwarning(
                    "Access Changed",
                    "This student is no longer assigned to your account.",
                    parent=directory
                )
                return

            # Keep the existing student override structure compatible.
            override = contact_data["overrides"].setdefault(sid, {})
            override["parent_name"] = pname
            override["parent_relation"] = relation
            override["phone"] = phone
            override["email"] = email
            override["kind"] = "Parent"

            # Keep a directory entry linked to the workbook student.
            # Updating the same parent/student pair avoids accidental duplicates.
            existing = next(
                (
                    c for c in contact_data["custom"]
                    if isinstance(c, dict)
                    and str(c.get("linked_student_id", "")) == sid
                    and str(c.get("phone", "")).strip() == phone
                ),
                None
            )
            entry = existing if existing is not None else {
                "id": "PARENT-" + uuid.uuid4().hex[:8].upper(),
                "created": datetime.now().strftime("%Y-%m-%d %H:%M")
            }
            entry.update({
                "name": pname,
                "phone": phone,
                "kind": "Parent",
                "relationship": relation,
                "linked_student_id": sid,
                "email": email
            })
            if existing is None:
                contact_data["custom"].append(entry)

            if persist_contacts():
                populate()
                refresh_contacts(selected["id"])
                messagebox.showinfo(
                    "Saved",
                    f"Parent contact saved locally.\n\n"
                    f"Student: {student['name']} ({sid})\n"
                    f"Parent: {pname}\nNumber: {phone}",
                    parent=directory
                )

        buttons = tk.Frame(directory, bg=BG)
        buttons.pack(fill="x", padx=18, pady=(0, 16))
        tk.Button(
            buttons, text="Save / Add Parent",
            command=add_parent, bg=GREEN2, fg="white",
            relief="flat", padx=13, pady=8, cursor="hand2"
        ).pack(side="left", padx=(0, 8))
        tk.Button(
            buttons, text="Refresh",
            command=populate, bg="#e2e8f0", fg=TEXT,
            relief="flat", padx=13, pady=8, cursor="hand2"
        ).pack(side="left")
        tk.Button(
            buttons, text="Close",
            command=directory.destroy, bg="#e2e8f0", fg=TEXT,
            relief="flat", padx=13, pady=8, cursor="hand2"
        ).pack(side="right")

        populate()

    # CLASSIQ_PARENT_DIRECTORY_V1_END


    # CLASSIQ_FULL_STUDENT_REPORT_V1
    def generate_full_student_pdf(forward=False):
        """Create a student report from existing workbook records only."""
        if not refresh_connect_session():
            messagebox.showwarning(
                "Session Expired",
                "Your account is inactive or unavailable. Please log in again.",
                parent=win
            )
            return

        item = selected_contact()
        if item is None:
            messagebox.showinfo(
                "Select a Student",
                "Pehle left side se student ya us se linked parent select karo.",
                parent=win
            )
            return

        # Resolve the selected contact to a real student ID.
        sid = str(item.get("id", "")).strip()
        known_student = next(
            (x for x in students if str(x.get("id", "")).strip() == sid),
            None
        )
        if known_student is None:
            sid = str(item.get("linked_student_id", "")).strip()
            known_student = next(
                (x for x in students if str(x.get("id", "")).strip() == sid),
                None
            )

        # A parent contact may be selected before the list-link is refreshed.
        if known_student is None:
            for student in students:
                ov = contact_data.get("overrides", {}).get(str(student["id"]), {})
                if str(ov.get("phone", "")).strip() == str(item.get("phone", "")).strip() and item.get("phone"):
                    known_student = student
                    sid = str(student["id"])
                    break

        if known_student is None:
            messagebox.showwarning(
                "Student Link Required",
                "Is contact ka linked student nahi mila. Student contact select karo "
                "ya Parents Contacts mein sahi Student ID link karo.",
                parent=win
            )
            return

        def clean(value):
            try:
                if pd.isna(value):
                    return ""
            except Exception:
                pass
            if hasattr(value, "strftime"):
                try:
                    return value.strftime("%Y-%m-%d")
                except Exception:
                    pass
            return str(value).strip()

        def read_sheet(name):
            try:
                df = pd.read_excel(EXCEL_FILE, sheet_name=name)
                df.columns = [str(c).strip() for c in df.columns]
                return df
            except Exception:
                return pd.DataFrame()

        def rows_for_student(sheet, id_column="Student_ID"):
            df = read_sheet(sheet)
            if df.empty or id_column not in df.columns:
                return df.iloc[0:0].copy()
            df = df[
                df[id_column].astype(str).str.strip() == str(sid).strip()
            ].copy()
            return _connect_filter_sheet_year(df, sheet, read_sheet)

        def safe_num(value):
            try:
                if pd.isna(value) or str(value).strip() == "":
                    return None
                return float(value)
            except Exception:
                return None

        def display(value):
            return clean(value) if clean(value) else "Not recorded"

        out_dir = ROOT / "exports" / "ClassIQ_Connect_Reports"
        out_dir.mkdir(parents=True, exist_ok=True)
        default_name = (
            f"ClassIQ_AI_Student_Report_{sid}_"
            f"{datetime.now():%Y%m%d_%H%M%S}.pdf"
        )
        # Forward workflow: save directly to the reports folder.
        # Normal PDF workflow: let the user choose the save location.
        if forward:
            # Never overwrite an earlier forwarded report.
            candidate = out_dir / default_name
            original_stem = candidate.stem
            original_suffix = candidate.suffix or ".pdf"
            counter = 2

            while candidate.exists():
                candidate = out_dir / (
                    f"{original_stem}_{counter}{original_suffix}"
                )
                counter += 1

            output_path = str(candidate)
        else:
            output_path = filedialog.asksaveasfilename(
                parent=win,
                title="Save Full Student Report PDF",
                initialdir=str(out_dir),
                initialfile=default_name,
                defaultextension=".pdf",
                filetypes=[("PDF document", "*.pdf")]
            )
            if not output_path:
                return

        try:
            from reportlab.lib.enums import TA_LEFT, TA_CENTER
            from reportlab.platypus import KeepTogether, HRFlowable
            from reportlab.pdfbase.pdfmetrics import stringWidth

            profile = known_student
            override = contact_data.get("overrides", {}).get(sid, {})
            student_name = str(profile.get("name", item.get("name", "Student")))
            parent_name = str(override.get("parent_name", "")).strip()
            parent_relation = str(override.get("parent_relation", "")).strip()
            parent_phone = str(override.get("phone", item.get("phone", ""))).strip()

            attendance = rows_for_student("02_Attendance")
            marks = rows_for_student("08_Marks")
            assignment_status = rows_for_student("04_Assignment_Status")
            leaves = rows_for_student("09_Leaves")
            monthly = rows_for_student("10_Monthly_Report")
            performance = rows_for_student("11_Performance")

            # Parse dates without treating missing/unrecorded days as absences.
            if not attendance.empty and "Date" in attendance.columns:
                attendance["_parsed_date"] = pd.to_datetime(
                    attendance["Date"], errors="coerce"
                )
                attendance = attendance.sort_values(
                    "_parsed_date", na_position="last"
                )

            present_count = late_count = absent_count = leave_count = 0
            monthly_counts = {}
            if not attendance.empty and "Status" in attendance.columns:
                for _, row in attendance.iterrows():
                    status = clean(row.get("Status", "")).upper()
                    if status in ("PRESENT", "P"):
                        present_count += 1
                    elif status in ("LATE", "TARDY", "T"):
                        late_count += 1
                    elif status in ("ABSENT", "A"):
                        absent_count += 1
                    elif status in ("LEAVE", "ON LEAVE"):
                        leave_count += 1

                    date_val = row.get("_parsed_date")
                    if pd.notna(date_val):
                        key = date_val.strftime("%Y-%m")
                        monthly_counts.setdefault(
                            key, {"Present": 0, "Late": 0, "Absent": 0,
                                  "Leave": 0, "Recorded": 0}
                        )
                        monthly_counts[key]["Recorded"] += 1
                        if status in ("PRESENT", "P"):
                            monthly_counts[key]["Present"] += 1
                        elif status in ("LATE", "TARDY", "T"):
                            monthly_counts[key]["Late"] += 1
                        elif status in ("ABSENT", "A"):
                            monthly_counts[key]["Absent"] += 1
                        elif status in ("LEAVE", "ON LEAVE"):
                            monthly_counts[key]["Leave"] += 1

            styles = getSampleStyleSheet()
            styles.add(ParagraphStyle(
                name="CI_Title", parent=styles["Title"],
                fontName="Helvetica-Bold", fontSize=22, leading=26,
                textColor=colors.HexColor("#075e54"), alignment=TA_LEFT,
                spaceAfter=5
            ))
            styles.add(ParagraphStyle(
                name="CI_Sub", parent=styles["Normal"],
                fontSize=9, leading=13, textColor=colors.HexColor("#64748b"),
                spaceAfter=8
            ))
            styles.add(ParagraphStyle(
                name="CI_Section", parent=styles["Heading2"],
                fontName="Helvetica-Bold", fontSize=12, leading=15,
                textColor=colors.HexColor("#075e54"),
                spaceBefore=12, spaceAfter=6
            ))
            styles.add(ParagraphStyle(
                name="CI_Small", parent=styles["Normal"],
                fontSize=7.5, leading=10, textColor=colors.HexColor("#172033")
            ))

            story = []
            story.append(Paragraph("ClassIQ AI", styles["CI_Title"]))
            story.append(Paragraph(
                "FULL STUDENT PROGRESS REPORT  |  Generated " +
                datetime.now().strftime("%d %b %Y, %I:%M %p"),
                styles["CI_Sub"]
            ))
            story.append(HRFlowable(
                width="100%", thickness=1.5,
                color=colors.HexColor("#128c7e"), spaceAfter=10
            ))

            story.append(Paragraph("1. Student Profile", styles["CI_Section"]))
            profile_rows = [
                ["Student Name", student_name, "Student ID", sid],
                ["Course / Class", display(profile.get("course", "")),
                 "Batch / Section", display(profile.get("batch", "")) +
                 (" / " + clean(profile.get("section", "")) if clean(profile.get("section", "")) else "")],
                ["Parent / Guardian", parent_name or display(profile.get("Father_Guardian", "")),
                 "Relationship", parent_relation or "—"],
                ["Parent Mobile", parent_phone or "—",
                 "Joining Date", display(profile.get("Joining_Date", ""))]
            ]
            t = Table(profile_rows, colWidths=[27*mm, 56*mm, 27*mm, 64*mm])
            t.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#e6f4f1")),
                ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#e6f4f1")),
                ("TEXTCOLOR", (0,0), (0,-1), colors.HexColor("#075e54")),
                ("TEXTCOLOR", (2,0), (2,-1), colors.HexColor("#075e54")),
                ("FONTNAME", (0,0), (-1,-1), "Helvetica"),
                ("FONTNAME", (0,0), (0,-1), "Helvetica-Bold"),
                ("FONTNAME", (2,0), (2,-1), "Helvetica-Bold"),
                ("FONTSIZE", (0,0), (-1,-1), 8),
                ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                ("VALIGN", (0,0), (-1,-1), "TOP"),
                ("LEFTPADDING", (0,0), (-1,-1), 6),
                ("RIGHTPADDING", (0,0), (-1,-1), 6),
                ("TOPPADDING", (0,0), (-1,-1), 6),
                ("BOTTOMPADDING", (0,0), (-1,-1), 6),
            ]))
            story.append(t)

            story.append(Paragraph("2. Attendance Overview", styles["CI_Section"]))
            recorded = len(attendance)
            attendance_rows = [
                ["Recorded Entries", "Present", "Late", "Absent", "Leave"],
                [str(recorded), str(present_count), str(late_count),
                 str(absent_count), str(leave_count)]
            ]
            t = Table(attendance_rows, colWidths=[35*mm]*5)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#075e54")),
                ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                ("ALIGN", (0,0), (-1,-1), "CENTER"),
                ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#d7e2e8")),
                ("FONTSIZE", (0,0), (-1,-1), 8),
                ("TOPPADDING", (0,0), (-1,-1), 6),
                ("BOTTOMPADDING", (0,0), (-1,-1), 6),
            ]))
            story.append(t)
            story.append(Paragraph(
                "Important: totals above count only attendance entries found in the workbook. "
                "A date without an attendance entry is not assumed to be absent.",
                styles["CI_Sub"]
            ))

            story.append(Paragraph("Monthly Recorded Attendance", styles["CI_Section"]))
            if monthly_counts:
                data = [["Month", "Present", "Late", "Absent", "Leave",
                         "Total Recorded", "Visual Summary"]]
                for month, counts in sorted(monthly_counts.items()):
                    total = counts["Recorded"]
                    present_pct = (counts["Present"] / total * 100) if total else 0
                    bar = Table([[" "] * 10], colWidths=[max(3, present_pct/10)*2.0*mm] +
                                [1*mm] * 9)
                    bar.setStyle(TableStyle([
                        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#d1fae5")),
                        ("LINEBELOW", (0,0), (-1,-1), 0.4, colors.HexColor("#128c7e"))
                    ]))
                    data.append([
                        month, str(counts["Present"]), str(counts["Late"]),
                        str(counts["Absent"]), str(counts["Leave"]), str(total),
                        f'{present_pct:.0f}% present among recorded entries'
                    ])
                t = Table(data, repeatRows=1, colWidths=[
                    23*mm, 19*mm, 15*mm, 17*mm, 15*mm, 25*mm, 60*mm
                ])
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#e6f4f1")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.HexColor("#075e54")),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,-1), 7.5),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                    ("VALIGN", (0,0), (-1,-1), "TOP"),
                    ("TOPPADDING", (0,0), (-1,-1), 5),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 5),
                ]))
                story.append(t)
            else:
                story.append(Paragraph(
                    "No dated attendance entries were found for this student.",
                    styles["CI_Sub"]
                ))


            # CLASSIQ_MONTHLY_ATTENDANCE_CHARTS_V1
            # Monthly attendance report based only on recorded workbook data.
            # A missing attendance record is NOT automatically an absence.

            from reportlab.lib import colors as monthly_colors
            from reportlab.lib.units import mm as monthly_mm
            from reportlab.platypus import Table as MonthlyTable
            from reportlab.platypus import TableStyle as MonthlyTableStyle
            from reportlab.graphics.shapes import Drawing as MonthlyDrawing
            from reportlab.graphics.charts.barcharts import VerticalBarChart
            from reportlab.graphics.charts.legends import Legend
            import pandas as monthly_pd

            story.append(
                Paragraph(
                    "Monthly Attendance Overview",
                    styles["CI_Section"]
                )
            )

            story.append(
                Paragraph(
                    "This section counts only calendar working days up to "
                    "today. Dates without an attendance entry are labelled "
                    "'Not Recorded'; they are not automatically treated as "
                    "absences. Future dates are excluded.",
                    styles["Normal"]
                )
            )

            monthly_today = monthly_pd.Timestamp.today().normalize()

            # Read the academic calendar.
            monthly_calendar = _connect_filter_sheet_year(
                read_sheet("15_Academic_Calendar"), "15_Academic_Calendar"
            )

            if (
                "Date" in monthly_calendar.columns
                and "Working_Day" in monthly_calendar.columns
            ):
                monthly_calendar["_date"] = monthly_pd.to_datetime(
                    monthly_calendar["Date"],
                    errors="coerce"
                ).dt.normalize()

                monthly_calendar["_working"] = (
                    monthly_calendar["Working_Day"]
                    .astype(str)
                    .str.strip()
                    .str.upper()
                    .isin(["YES", "Y", "TRUE", "1", "WORKING"])
                )

                monthly_calendar = monthly_calendar[
                    monthly_calendar["_working"]
                    & monthly_calendar["_date"].notna()
                    & (monthly_calendar["_date"] <= monthly_today)
                ].copy()

                monthly_calendar["_month"] = (
                    monthly_calendar["_date"].dt.strftime("%Y-%m")
                )

            else:
                monthly_calendar = monthly_pd.DataFrame(
                    columns=["_date", "_month"]
                )

            # Read this student's attendance records.
            monthly_attendance = _connect_filter_sheet_year(
                read_sheet("02_Attendance"), "02_Attendance"
            )

            if (
                "Student_ID" in monthly_attendance.columns
                and "Date" in monthly_attendance.columns
            ):
                monthly_attendance = monthly_attendance[
                    monthly_attendance["Student_ID"]
                    .astype(str)
                    .str.strip()
                    == str(sid).strip()
                ].copy()

                monthly_attendance["_date"] = monthly_pd.to_datetime(
                    monthly_attendance["Date"],
                    errors="coerce"
                ).dt.normalize()

                monthly_attendance = monthly_attendance[
                    monthly_attendance["_date"].notna()
                    & (monthly_attendance["_date"] <= monthly_today)
                ].copy()

                monthly_attendance["_month"] = (
                    monthly_attendance["_date"].dt.strftime("%Y-%m")
                )

            else:
                monthly_attendance = monthly_pd.DataFrame(
                    columns=["_date", "_month", "Status"]
                )

            # Only entries on expected working dates count towards the
            # monthly working-day attendance summary.
            monthly_working_dates = set(
                monthly_calendar["_date"].dropna().tolist()
            )

            monthly_attendance = monthly_attendance[
                monthly_attendance["_date"].isin(
                    monthly_working_dates
                )
            ].copy()

            monthly_months = sorted(
                set(monthly_calendar["_month"].tolist())
                | set(monthly_attendance["_month"].tolist())
            )

            monthly_rows = []
            monthly_chart_months = []
            monthly_present = []
            monthly_late = []
            monthly_absent = []
            monthly_leave = []
            monthly_not_recorded = []

            for monthly_key in monthly_months:
                expected_dates = set(
                    monthly_calendar.loc[
                        monthly_calendar["_month"] == monthly_key,
                        "_date"
                    ].tolist()
                )

                month_attendance = monthly_attendance[
                    monthly_attendance["_month"] == monthly_key
                ].copy()

                recorded_dates = set(
                    month_attendance["_date"].dropna().tolist()
                )

                # A date counts as recorded if it has at least one
                # attendance entry. It is not counted twice.
                recorded_working_dates = (
                    expected_dates & recorded_dates
                )

                working_count = len(expected_dates)
                recorded_count = len(recorded_working_dates)

                not_recorded_count = max(
                    0,
                    working_count - recorded_count
                )

                status_values = (
                    month_attendance["Status"]
                    .astype(str)
                    .str.strip()
                    .str.upper()
                    if "Status" in month_attendance.columns
                    else monthly_pd.Series(dtype=str)
                )

                present_count = int(
                    status_values.isin(
                        ["PRESENT", "P"]
                    ).sum()
                )

                late_count = int(
                    status_values.isin(
                        ["LATE", "TARDY"]
                    ).sum()
                )

                absent_count = int(
                    status_values.isin(
                        ["ABSENT", "A"]
                    ).sum()
                )

                leave_count = int(
                    status_values.isin(
                        ["LEAVE", "ON LEAVE"]
                    ).sum()
                )

                month_label = monthly_pd.to_datetime(
                    monthly_key + "-01"
                ).strftime("%b %Y")

                monthly_rows.append([
                    month_label,
                    working_count,
                    recorded_count,
                    not_recorded_count,
                    present_count,
                    late_count,
                    absent_count,
                    leave_count,
                ])

                monthly_chart_months.append(month_label)
                monthly_present.append(present_count)
                monthly_late.append(late_count)
                monthly_absent.append(absent_count)
                monthly_leave.append(leave_count)
                monthly_not_recorded.append(not_recorded_count)

            if monthly_rows:
                monthly_table_data = [[
                    "Month",
                    "Working Days",
                    "Recorded",
                    "Not Recorded",
                    "Present",
                    "Late",
                    "Absent",
                    "Leave",
                ]] + monthly_rows

                monthly_table = MonthlyTable(
                    monthly_table_data,
                    colWidths=[
                        25 * monthly_mm,
                        22 * monthly_mm,
                        20 * monthly_mm,
                        25 * monthly_mm,
                        17 * monthly_mm,
                        14 * monthly_mm,
                        18 * monthly_mm,
                        14 * monthly_mm,
                    ],
                    repeatRows=1,
                    hAlign="LEFT",
                )

                monthly_table.setStyle(
                    MonthlyTableStyle([
                        (
                            "BACKGROUND",
                            (0, 0),
                            (-1, 0),
                            monthly_colors.HexColor("#17365D")
                        ),
                        (
                            "TEXTCOLOR",
                            (0, 0),
                            (-1, 0),
                            monthly_colors.white
                        ),
                        (
                            "FONTNAME",
                            (0, 0),
                            (-1, 0),
                            "Helvetica-Bold"
                        ),
                        (
                            "FONTSIZE",
                            (0, 0),
                            (-1, -1),
                            7
                        ),
                        (
                            "LEADING",
                            (0, 0),
                            (-1, -1),
                            9
                        ),
                        (
                            "GRID",
                            (0, 0),
                            (-1, -1),
                            0.35,
                            monthly_colors.HexColor("#B8C7D9")
                        ),
                        (
                            "VALIGN",
                            (0, 0),
                            (-1, -1),
                            "MIDDLE"
                        ),
                        (
                            "ALIGN",
                            (1, 1),
                            (-1, -1),
                            "CENTER"
                        ),
                        (
                            "ROWBACKGROUNDS",
                            (0, 1),
                            (-1, -1),
                            [
                                monthly_colors.white,
                                monthly_colors.HexColor("#F0F5FA"),
                            ]
                        ),
                        (
                            "LEFTPADDING",
                            (0, 0),
                            (-1, -1),
                            3
                        ),
                        (
                            "RIGHTPADDING",
                            (0, 0),
                            (-1, -1),
                            3
                        ),
                    ])
                )

                story.append(monthly_table)
                story.append(Spacer(1, 5 * monthly_mm))

                story.append(
                    Paragraph(
                        "Monthly Attendance Chart",
                        styles["CI_Section"]
                    )
                )

                monthly_drawing = MonthlyDrawing(
                    165 * monthly_mm,
                    68 * monthly_mm
                )

                monthly_chart = VerticalBarChart()
                monthly_chart.x = 8 * monthly_mm
                monthly_chart.y = 15 * monthly_mm
                monthly_chart.width = 145 * monthly_mm
                monthly_chart.height = 40 * monthly_mm

                monthly_chart.data = (
                    monthly_present,
                    monthly_late,
                    monthly_absent,
                    monthly_leave,
                    monthly_not_recorded,
                )

                monthly_chart.categoryAxis.categoryNames = (
                    monthly_chart_months
                )

                monthly_chart.categoryAxis.labels.fontSize = 6
                monthly_chart.categoryAxis.labels.angle = 25
                monthly_chart.categoryAxis.labels.dy = -8

                monthly_chart.valueAxis.valueMin = 0
                monthly_chart.valueAxis.labels.fontSize = 7
                monthly_chart.valueAxis.valueStep = 1

                monthly_chart.bars[0].fillColor = (
                    monthly_colors.HexColor("#2E8B57")
                )
                monthly_chart.bars[1].fillColor = (
                    monthly_colors.HexColor("#E6A23C")
                )
                monthly_chart.bars[2].fillColor = (
                    monthly_colors.HexColor("#D9534F")
                )
                monthly_chart.bars[3].fillColor = (
                    monthly_colors.HexColor("#4A90E2")
                )
                monthly_chart.bars[4].fillColor = (
                    monthly_colors.HexColor("#8A8F98")
                )

                monthly_chart.groupSpacing = 4

                monthly_legend = Legend()
                monthly_legend.x = 8 * monthly_mm
                monthly_legend.y = 2 * monthly_mm
                monthly_legend.fontSize = 6
                monthly_legend.columnMaximum = 5
                monthly_legend.colorNamePairs = [
                    (
                        monthly_colors.HexColor("#2E8B57"),
                        "Present",
                    ),
                    (
                        monthly_colors.HexColor("#E6A23C"),
                        "Late",
                    ),
                    (
                        monthly_colors.HexColor("#D9534F"),
                        "Absent",
                    ),
                    (
                        monthly_colors.HexColor("#4A90E2"),
                        "Leave",
                    ),
                    (
                        monthly_colors.HexColor("#8A8F98"),
                        "Not Recorded",
                    ),
                ]

                monthly_drawing.add(monthly_chart)
                monthly_drawing.add(monthly_legend)
                story.append(monthly_drawing)

            else:
                story.append(
                    Paragraph(
                        "No past or current working dates were found "
                        "in the academic calendar. No monthly chart "
                        "could be generated.",
                        styles["Normal"]
                    )
                )

            story.append(
                Paragraph(
                    "Important: 'Not Recorded' means the workbook has "
                    "no attendance entry for an expected working date. "
                    "It does not prove that the student was absent. "
                    "Only explicit ABSENT entries are counted as absences.",
                    styles["Normal"]
                )
            )

            # END CLASSIQ_MONTHLY_ATTENDANCE_CHARTS_V1

            story.append(Paragraph("Attendance Detail", styles["CI_Section"]))
            if not attendance.empty:
                att_data = [["Date", "Status", "Time", "Verification", "Remarks"]]
                for _, row in attendance.iterrows():
                    att_data.append([
                        display(row.get("Date", "")),
                        display(row.get("Status", "")),
                        display(row.get("Time", "")),
                        display(row.get("Verification", "")),
                        display(row.get("Remarks", ""))
                    ])
                t = Table(att_data, repeatRows=1, colWidths=[
                    28*mm, 24*mm, 23*mm, 38*mm, 80*mm
                ])
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#075e54")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,-1), 7.5),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                    ("VALIGN", (0,0), (-1,-1), "TOP"),
                    ("ROWBACKGROUNDS", (0,1), (-1,-1),
                     [colors.white, colors.HexColor("#f5faf9")]),
                    ("TOPPADDING", (0,0), (-1,-1), 4),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                ]))
                story.append(t)
            else:
                story.append(Paragraph("No attendance detail is recorded.", styles["CI_Sub"]))

            story.append(Paragraph("3. Assessments & Marks", styles["CI_Section"]))
            if not marks.empty:
                mark_data = [[
                    "Date", "Assessment Type", "Topic", "Total",
                    "Obtained", "Percentage", "Grade"
                ]]
                for _, row in marks.iterrows():
                    mark_data.append([
                        display(row.get("Assessment_Date", "")),
                        display(row.get("Type", "")),
                        display(row.get("Topic", "")),
                        display(row.get("Total_Marks", "")),
                        display(row.get("Obtained_Marks", "")),
                        display(row.get("Percentage", "")),
                        display(row.get("Grade", ""))
                    ])
                t = Table(mark_data, repeatRows=1, colWidths=[
                    25*mm, 29*mm, 42*mm, 19*mm, 22*mm, 25*mm, 20*mm
                ])
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#075985")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,-1), 7.5),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                    ("VALIGN", (0,0), (-1,-1), "TOP"),
                    ("TOPPADDING", (0,0), (-1,-1), 4),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                ]))
                story.append(t)
                types = {}
                for _, row in marks.iterrows():
                    typ = display(row.get("Type", "Other"))
                    types[typ] = types.get(typ, 0) + 1
                story.append(Paragraph(
                    "Assessment records by type: " +
                    " | ".join(f"{k}: {v}" for k, v in sorted(types.items())),
                    styles["CI_Sub"]
                ))
            else:
                story.append(Paragraph(
                    "No student-specific marks records were found.",
                    styles["CI_Sub"]
                ))


            # PERFORMANCE CHART: calculate category percentages from actual
            # student-specific marks only. Missing assessment records are not zero.
            story.append(Paragraph(
                "Assessment Performance Chart",
                styles["CI_Section"]
            ))

            category_totals = {}
            if not marks.empty:
                for _, mark_row in marks.iterrows():
                    category = clean(mark_row.get("Type", "")).strip().title()
                    total_value = safe_num(mark_row.get("Total_Marks", None))
                    obtained_value = safe_num(mark_row.get("Obtained_Marks", None))

                    if (
                        category
                        and total_value is not None
                        and obtained_value is not None
                        and total_value > 0
                        and 0 <= obtained_value <= total_value
                    ):
                        entry = category_totals.setdefault(
                            category, {"obtained": 0.0, "total": 0.0}
                        )
                        entry["obtained"] += obtained_value
                        entry["total"] += total_value

            if category_totals:
                from reportlab.graphics.shapes import Drawing
                from reportlab.graphics.charts.barcharts import VerticalBarChart

                preferred_order = [
                    "Assignment", "Test", "Quiz", "Presentation",
                    "Module Paper", "Exam"
                ]
                categories = sorted(
                    category_totals,
                    key=lambda name: (
                        preferred_order.index(name)
                        if name in preferred_order else len(preferred_order),
                        name
                    )
                )
                percentages = [
                    round(
                        category_totals[name]["obtained"]
                        / category_totals[name]["total"] * 100,
                        2
                    )
                    for name in categories
                ]

                drawing = Drawing(235 * mm, 76 * mm)
                chart = VerticalBarChart()
                chart.x = 29 * mm
                chart.y = 15 * mm
                chart.width = 190 * mm
                chart.height = 48 * mm
                chart.data = [percentages]
                chart.categoryAxis.categoryNames = categories
                chart.categoryAxis.labels.fontName = "Helvetica"
                chart.categoryAxis.labels.fontSize = 8
                chart.categoryAxis.labels.boxAnchor = "ne"
                chart.valueAxis.valueMin = 0
                chart.valueAxis.valueMax = 100
                chart.valueAxis.valueStep = 20
                chart.valueAxis.labelTextFormat = "%.0f%%"
                chart.valueAxis.labels.fontName = "Helvetica"
                chart.valueAxis.labels.fontSize = 8
                chart.bars[0].fillColor = colors.HexColor("#128c7e")
                chart.barWidth = 16
                chart.groupSpacing = 12

                drawing.add(chart)
                drawing.add(
                    __import__("reportlab.graphics.shapes", fromlist=["String"]).String(
                        29 * mm, 69 * mm,
                        "Recorded marks by assessment category (%)",
                        fontName="Helvetica-Bold",
                        fontSize=9,
                        fillColor=colors.HexColor("#075e54")
                    )
                )
                story.append(drawing)

                total_obtained = sum(
                    category_totals[name]["obtained"] for name in categories
                )
                total_possible = sum(
                    category_totals[name]["total"] for name in categories
                )
                combined_pct = total_obtained / total_possible * 100

                story.append(Paragraph(
                    f"Combined recorded assessment result: "
                    f"{total_obtained:g} / {total_possible:g} marks "
                    f"({combined_pct:.2f}%). This is calculated only from "
                    f"valid recorded marks; it is not an official overall grade.",
                    styles["CI_Sub"]
                ))
            else:
                story.append(Paragraph(
                    "No valid student-specific marks with both obtained and "
                    "total marks are available for a performance chart.",
                    styles["CI_Sub"]
                ))

            if not performance.empty:
                story.append(Paragraph(
                    "Performance Summary Source: 11_Performance",
                    styles["CI_Sub"]
                ))
            else:
                story.append(Paragraph(
                    "No student-specific summary record is available in "
                    "11_Performance. The chart above uses recorded assessment "
                    "marks only.",
                    styles["CI_Sub"]
                ))

            story.append(Paragraph("4. Assignment Status", styles["CI_Section"]))
            if not assignment_status.empty:
                a_data = [["Assignment ID", "Name", "Status", "Obtained Marks", "Percentage"]]
                for _, row in assignment_status.iterrows():
                    a_data.append([
                        display(row.get("Assignment_ID", "")),
                        display(row.get("Name", "")),
                        display(row.get("Status", "")),
                        display(row.get("Obtained_Marks", "")),
                        display(row.get("Percentage", ""))
                    ])
                t = Table(a_data, repeatRows=1, colWidths=[
                    29*mm, 50*mm, 38*mm, 32*mm, 28*mm
                ])
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#6d28d9")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,-1), 7.5),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                    ("VALIGN", (0,0), (-1,-1), "TOP"),
                ]))
                story.append(t)
            else:
                story.append(Paragraph(
                    "No student-specific assignment status records are currently available.",
                    styles["CI_Sub"]
                ))

            story.append(Paragraph("5. Leave Records", styles["CI_Section"]))
            if not leaves.empty:
                l_data = [["Start Date", "End Date", "Reason", "Status"]]
                for _, row in leaves.iterrows():
                    l_data.append([
                        display(row.get("Start_Date", "")),
                        display(row.get("End_Date", "")),
                        display(row.get("Reason", "")),
                        display(row.get("Status", ""))
                    ])
                t = Table(l_data, repeatRows=1, colWidths=[
                    28*mm, 28*mm, 90*mm, 35*mm
                ])
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#b45309")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,-1), 7.5),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                    ("VALIGN", (0,0), (-1,-1), "TOP"),
                ]))
                story.append(t)
            else:
                story.append(Paragraph(
                    "No student-specific leave records are currently available.",
                    styles["CI_Sub"]
                ))

            story.append(Paragraph("6. Monthly Report & Performance", styles["CI_Section"]))
            if not monthly.empty:
                m_data = [[
                    "Month", "Working Days", "Present", "Absent", "Late",
                    "Leave", "Attendance %"
                ]]
                for _, row in monthly.iterrows():
                    m_data.append([
                        display(row.get("Month", "")),
                        display(row.get("Working_Days", "")),
                        display(row.get("Present", "")),
                        display(row.get("Absent", "")),
                        display(row.get("Late", "")),
                        display(row.get("Leave", "")),
                        display(row.get("Attendance_Percentage", ""))
                    ])
                t = Table(m_data, repeatRows=1, colWidths=[
                    27*mm, 25*mm, 19*mm, 19*mm, 17*mm, 17*mm, 30*mm
                ])
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#334155")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,-1), 7.5),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                ]))
                story.append(t)
            else:
                story.append(Paragraph(
                    "The Monthly Report sheet has no student-specific summary rows. "
                    "The attendance totals above are calculated only from actual attendance entries.",
                    styles["CI_Sub"]
                ))

            if not performance.empty:
                story.append(Paragraph("Recorded Performance Summary", styles["CI_Section"]))
                row = performance.iloc[-1]
                p_data = [["Metric", "Recorded Value"]]
                for col in [
                    "Attendance_Percentage", "Assignment_Percentage",
                    "Test_Percentage", "Module_Percentage",
                    "Exam_Percentage", "Overall_Percentage", "Grade"
                ]:
                    if col in performance.columns:
                        p_data.append([col.replace("_", " "), display(row.get(col, ""))])
                t = Table(p_data, colWidths=[75*mm, 70*mm])
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#334155")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,-1), 8),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                ]))
                story.append(t)
            else:
                story.append(Paragraph(
                    "No student-specific performance summary rows are available.",
                    styles["CI_Sub"]
                ))


            story.append(Paragraph("7. Academic Calendar & Holidays", styles["CI_Section"]))
            calendar = _connect_filter_sheet_year(
                read_sheet("15_Academic_Calendar"), "15_Academic_Calendar"
            )
            if not calendar.empty:
                holiday_col = next(
                    (c for c in ("Holiday_Name", "Holiday") if c in calendar.columns),
                    None
                )
                if holiday_col:
                    mask = calendar[holiday_col].apply(
                        lambda x: bool(clean(x)) and clean(x).casefold()
                        not in ("no", "false", "0", "none", "nan")
                    )
                    holiday_rows = calendar[mask]
                    if not holiday_rows.empty:
                        c_data = [["Date", "Day", "Holiday / Schedule", "Working Day"]]
                        for _, row in holiday_rows.iterrows():
                            c_data.append([
                                display(row.get("Date", "")),
                                display(row.get("Day", "")),
                                display(row.get("Holiday_Name", "")) if clean(row.get("Holiday_Name", "")) else display(row.get("Holiday", "")),
                                display(row.get("Working_Day", ""))
                            ])
                        t = Table(c_data, repeatRows=1, colWidths=[
                            28*mm, 25*mm, 100*mm, 30*mm
                        ])
                        t.setStyle(TableStyle([
                            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#075e54")),
                            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                            ("FONTSIZE", (0,0), (-1,-1), 7.5),
                            ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                            ("VALIGN", (0,0), (-1,-1), "TOP"),
                        ]))
                        story.append(t)
                    else:
                        story.append(Paragraph(
                            "No holiday rows were identified in the calendar sheet.",
                            styles["CI_Sub"]
                        ))
                else:
                    story.append(Paragraph(
                        "The calendar sheet does not contain a recognized Holiday column.",
                        styles["CI_Sub"]
                    ))
            else:
                story.append(Paragraph("Academic calendar records are unavailable.", styles["CI_Sub"]))

            # Fee summary and payment history for the selected student.
            try:
                from app.security.fee_records import list_student_fees, list_fee_payments
                fee_records = list_student_fees(sid)
                fee_payments = list_fee_payments(student_id=sid)
            except Exception:
                fee_records = []
                fee_payments = []

            story.append(Paragraph("8. Fee Summary & Payment History", styles["CI_Section"]))
            if fee_records:
                from decimal import Decimal, InvalidOperation

                def money_text(value):
                    try:
                        return str(Decimal(str(value).replace(",", "").strip()).quantize(Decimal("0.01")))
                    except (InvalidOperation, ValueError, TypeError):
                        return clean(value) or "0.00"

                total_amount = Decimal("0.00")
                total_discount = Decimal("0.00")
                total_paid = Decimal("0.00")
                total_balance = Decimal("0.00")
                for fee in fee_records:
                    total_amount += Decimal(str(fee.get("amount", "0")).replace(",", "").strip() or "0")
                    total_discount += Decimal(str(fee.get("discount", "0")).replace(",", "").strip() or "0")
                    total_paid += Decimal(str(fee.get("paid", "0")).replace(",", "").strip() or "0")
                    total_balance += Decimal(str(fee.get("balance", "0")).replace(",", "").strip() or "0")

                fee_rows = [[
                    "Fee Month", "Fee Name", "Amount", "Discount",
                    "Paid", "Balance", "Payment Status", "Due Status", "Due Date"
                ]]
                for fee in fee_records:
                    fee_rows.append([
                        clean(fee.get("fee_month", "")) or "Not recorded",
                        clean(fee.get("fee_name", "")) or "Not recorded",
                        money_text(fee.get("amount", "")),
                        money_text(fee.get("discount", "")),
                        money_text(fee.get("paid", "")),
                        money_text(fee.get("balance", "")),
                        clean(fee.get("payment_status", "")) or "Not recorded",
                        clean(fee.get("due_status", "")) or "Not recorded",
                        clean(fee.get("due_date", "")) or "Not recorded",
                    ])

                fee_table = Table(fee_rows, repeatRows=1, colWidths=[
                    22*mm, 34*mm, 20*mm, 20*mm, 20*mm, 20*mm,
                    24*mm, 22*mm, 24*mm
                ])
                fee_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#075e54")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 7),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#d7e2e8")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                        colors.white, colors.HexColor("#f5faf9")
                    ]),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]))
                story.append(fee_table)

                summary_rows = [
                    ["Total Fees", "Total Discount", "Total Paid", "Total Balance", "Overall Status"],
                    [
                        money_text(total_amount),
                        money_text(total_discount),
                        money_text(total_paid),
                        money_text(total_balance),
                        "Clear" if total_balance == 0 else "Fee Due"
                    ]
                ]
                summary_table = Table(summary_rows, colWidths=[40*mm, 40*mm, 40*mm, 40*mm, 40*mm])
                summary_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e6f4f1")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#075e54")),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#d7e2e8")),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]))
                story.append(Spacer(1, 4*mm))
                story.append(summary_table)

                if fee_payments:
                    story.append(Paragraph("Fee Payment History", styles["CI_Sub"]))
                    payment_rows = [["Date", "Amount", "Method", "Reference", "Remarks"]]
                    for payment in fee_payments:
                        payment_rows.append([
                            clean(payment.get("payment_date", "")) or "Not recorded",
                            money_text(payment.get("amount", "")),
                            clean(payment.get("payment_method", "")) or "Not recorded",
                            clean(payment.get("reference", "")) or "-",
                            clean(payment.get("remarks", "")) or "-"
                        ])
                    payment_table = Table(payment_rows, repeatRows=1, colWidths=[
                        30*mm, 24*mm, 32*mm, 40*mm, 70*mm
                    ])
                    payment_table.setStyle(TableStyle([
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#334155")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
                        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#d7e2e8")),
                        ("VALIGN", (0, 0), (-1, -1), "TOP"),
                        ("TOPPADDING", (0, 0), (-1, -1), 4),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ]))
                    story.append(Spacer(1, 3*mm))
                    story.append(payment_table)
            else:
                story.append(Paragraph(
                    "No student-specific fee records are currently available.",
                    styles["CI_Sub"]
                ))

            story.append(Spacer(1, 4*mm))

            # Section 9: assessment catalogue.
            # Important: catalogue entries show what the school has listed,
            # not whether this student completed or attempted an assessment.
            from xml.sax.saxutils import escape as xml_escape

            story.append(Paragraph(
                "9. School Assessment Catalogue (Reference Only)",
                styles["CI_Section"]
            ))

            catalogue_specs = [
                {
                    "sheet": "03_Assignments",
                    "label": "Assignment",
                    "title": "Title",
                    "module": "Module",
                    "total": "Total_Marks",
                    "date": "Issue_Date",
                    "due": "Due_Date",
                },
                {
                    "sheet": "05_Tests",
                    "label": "Test",
                    "title": "Title",
                    "module": "Module",
                    "total": "Total_Marks",
                    "date": "Test_Date",
                    "due": None,
                },
                {
                    "sheet": "06_Module_Papers",
                    "label": "Module Paper",
                    "title": "Title",
                    "module": "Module_ID",
                    "total": "Total_Marks",
                    "date": "Paper_Date",
                    "due": None,
                },
                {
                    "sheet": "07_Exams",
                    "label": "Exam",
                    "title": "Title",
                    "module": None,
                    "total": "Total_Marks",
                    "date": "Exam_Date",
                    "due": None,
                },
            ]

            def catalogue_text(value):
                # Safely format blanks, spreadsheet dates and other cell values.
                if value is None:
                    return ""
                try:
                    if pd.isna(value):
                        return ""
                except (TypeError, ValueError):
                    pass

                if hasattr(value, "strftime"):
                    try:
                        return value.strftime("%d %b %Y")
                    except (ValueError, TypeError):
                        pass

                text_value = str(value).strip()
                if text_value.lower() in ("nan", "nat", "none"):
                    return ""
                return text_value

            catalogue_counts = [["Assessment Category", "Catalogue Records"]]
            detail_rows = [[
                "Type", "Assessment Title", "Module", "Total Marks",
                "Scheduled / Issue Date", "Due Date"
            ]]

            for spec in catalogue_specs:
                records = _connect_filter_academic_year(
                    read_sheet(spec["sheet"]), spec["date"]
                )

                if hasattr(records, "to_dict"):
                    try:
                        records = records.to_dict("records")
                    except TypeError:
                        records = list(records)
                elif records is None:
                    records = []
                elif isinstance(records, dict):
                    records = [records]
                else:
                    records = list(records)

                catalogue_counts.append([spec["label"], str(len(records))])

                for record in records:
                    if not isinstance(record, dict):
                        continue

                    title = catalogue_text(record.get(spec["title"]))
                    module = (
                        catalogue_text(record.get(spec["module"]))
                        if spec["module"] else ""
                    )
                    total_marks = catalogue_text(record.get(spec["total"]))
                    scheduled_date = catalogue_text(record.get(spec["date"]))
                    due_date = (
                        catalogue_text(record.get(spec["due"]))
                        if spec["due"] else ""
                    )

                    # Skip completely blank spreadsheet rows.
                    if not any((
                        title, module, total_marks, scheduled_date, due_date
                    )):
                        continue

                    detail_rows.append([
                        spec["label"],
                        title or "Title not recorded",
                        module or "-",
                        total_marks or "-",
                        scheduled_date or "-",
                        due_date or "-",
                    ])

            counts_table = Table(
                catalogue_counts,
                colWidths=[80*mm, 45*mm],
                repeatRows=1
            )
            counts_table.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#334155")),
                ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                ("FONTSIZE", (0,0), (-1,-1), 8),
                ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#d7e2e8")),
                ("VALIGN", (0,0), (-1,-1), "TOP"),
                ("ROWBACKGROUNDS", (0,1), (-1,-1), [
                    colors.white, colors.HexColor("#f1f5f9")
                ]),
                ("LEFTPADDING", (0,0), (-1,-1), 5),
                ("RIGHTPADDING", (0,0), (-1,-1), 5),
                ("TOPPADDING", (0,0), (-1,-1), 4),
                ("BOTTOMPADDING", (0,0), (-1,-1), 4),
            ]))
            story.append(counts_table)
            story.append(Spacer(1, 5*mm))

            story.append(Paragraph(
                "Assessment Catalogue Details",
                styles["CI_Sub"]
            ))

            if len(detail_rows) > 1:
                # Paragraph cells allow long assessment titles to wrap cleanly.
                wrapped_rows = [detail_rows[0]]
                for row in detail_rows[1:]:
                    wrapped_rows.append([
                        Paragraph(xml_escape(catalogue_text(cell)) or "-", styles["CI_Sub"])
                        for cell in row
                    ])

                details_table = Table(
                    wrapped_rows,
                    colWidths=[24*mm, 65*mm, 36*mm, 22*mm, 38*mm, 34*mm],
                    repeatRows=1,
                    hAlign="LEFT"
                )
                details_table.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#0f766e")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                    ("FONTSIZE", (0,0), (-1,0), 7),
                    ("FONTSIZE", (0,1), (-1,-1), 7),
                    ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#cbd5e1")),
                    ("VALIGN", (0,0), (-1,-1), "TOP"),
                    ("ROWBACKGROUNDS", (0,1), (-1,-1), [
                        colors.white, colors.HexColor("#f1f5f9")
                    ]),
                    ("LEFTPADDING", (0,0), (-1,-1), 4),
                    ("RIGHTPADDING", (0,0), (-1,-1), 4),
                    ("TOPPADDING", (0,0), (-1,-1), 4),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                ]))
                story.append(details_table)
            else:
                story.append(Paragraph(
                    "No assessment catalogue details are currently recorded.",
                    styles["CI_Sub"]
                ))

            story.append(Spacer(1, 3*mm))
            story.append(Paragraph(
                "Catalogue entries describe school assessments only. They do not prove "
                "that this student attempted, submitted, or completed an assessment. "
                "Student-specific completion and marks must come from the corresponding "
                "student records. Blank source fields are shown as unavailable rather "
                "than guessed.",
                styles["CI_Sub"]
            ))

            story.append(Spacer(1, 10))
            story.append(HRFlowable(
                width="100%", thickness=0.7,
                color=colors.HexColor("#cbd5e1"), spaceAfter=5
            ))
            story.append(Paragraph(
                "ClassIQ AI • Confidential student information • Generated from the local "
                "SMARTCLASS_AI.xlsx workbook. Verify records before sharing.",
                styles["CI_Sub"]
            ))

            def page_footer(canvas, doc):
                canvas.saveState()
                canvas.setStrokeColor(colors.HexColor("#d7e2e8"))
                canvas.line(15*mm, 13*mm, 282*mm, 13*mm)
                canvas.setFont("Helvetica", 7)
                canvas.setFillColor(colors.HexColor("#64748b"))
                canvas.drawString(15*mm, 8*mm, "ClassIQ AI | Confidential")
                canvas.drawRightString(
                    282*mm, 8*mm, f"Page {doc.page}"
                )
                canvas.restoreState()

            doc = SimpleDocTemplate(
                output_path, pagesize=landscape(A4),
                rightMargin=15*mm, leftMargin=15*mm,
                topMargin=14*mm, bottomMargin=19*mm,
                title=f"ClassIQ AI Full Student Report - {student_name}",
                author="ClassIQ AI"
            )
            doc.build(story, onFirstPage=page_footer, onLaterPages=page_footer)

            # Confirm that the PDF was actually written before reporting success.
            report_file = Path(output_path)
            if not report_file.is_file() or report_file.stat().st_size <= 0:
                raise OSError(
                    "PDF file create nahi hui ya file empty hai. "
                    "Reports folder aur disk space check karo."
                )

            if forward:
                # Normalize the contact number before opening WhatsApp.
                digits = "".join(
                    ch for ch in str(parent_phone or "") if ch.isdigit()
                )

                if digits.startswith("00"):
                    digits = digits[2:]

                # Treat a leading zero as a Pakistani local number.
                if digits.startswith("0") and len(digits) >= 10:
                    digits = "92" + digits[1:]

                # E.164 international phone numbers contain 8-15 digits.
                if not digits or not (8 <= len(digits) <= 15):
                    messagebox.showwarning(
                        "Parent Number Missing or Invalid",
                        "Report PDF create ho gayi hai, lekin parent ka phone "
                        "number missing ya invalid lag raha hai.\n\n"
                        "Parents Contacts mein country code ke sath number "
                        "verify karo. WhatsApp open nahi kiya gaya.",
                        parent=win
                    )
                    return

                # Open the generated PDF so the teacher can review it first.
                try:
                    os.startfile(str(report_file))
                except OSError as exc:
                    messagebox.showwarning(
                        "PDF Could Not Be Opened",
                        f"PDF save hai, lekin automatically open nahi hui:\n"
                        f"{report_file}\n\n{exc}",
                        parent=win
                    )

                proceed = messagebox.askyesno(
                    "Review Student Report",
                    f"Student: {student_name} ({sid})\n\n"
                    f"PDF location:\n{report_file}\n\n"
                    "PDF check kar lo. Kya ab WhatsApp chat kholni hai?\n"
                    "WhatsApp par PDF manually attach karni hogi.",
                    parent=win
                )
                if not proceed:
                    return

                message = (
                    f"Assalam-o-Alaikum. {student_name} ({sid}) ka ClassIQ AI "
                    "student progress report tayyar hai. Report PDF attach "
                    "karke share ki jayegi."
                )

                opened = webbrowser.open(
                    "https://wa.me/" + digits + "?text=" + quote(message)
                )

                if opened:
                    messagebox.showinfo(
                        "WhatsApp Chat Requested",
                        "WhatsApp chat kholne ki request bhej di gayi hai.\n\n"
                        "PDF ko chat mein manually attach karke Send dabana "
                        "hoga. ClassIQ Connect khud se WhatsApp par PDF ya "
                        "message send nahi karta.",
                        parent=win
                    )
                else:
                    messagebox.showwarning(
                        "WhatsApp Could Not Be Opened",
                        f"PDF safe tareeqe se save ho gayi:\n{report_file}\n\n"
                        "WhatsApp browser mein automatically open nahi hua. "
                        "Report folder se PDF manually attach kar sakte ho.",
                        parent=win
                    )
            else:
                messagebox.showinfo(
                    "Full Report Created",
                    f"Full student report saved:\n{report_file}\n\n"
                    "Report ko share karne se pehle khol kar verify kar lena.",
                    parent=win
                )
                return report_file

        except Exception as exc:
            messagebox.showerror(
                "Full Report Error",
                "Report generate nahi ho saka:\n\n" + str(exc),
                parent=win
            )

    # CLASSIQ_FULL_STUDENT_REPORT_V1_END

    def choose_attachment():
        path = filedialog.askopenfilename(
            parent=win,
            title="Choose a photo or document",
            filetypes=[
                ("Photos and documents", "*.png *.jpg *.jpeg *.pdf *.doc *.docx *.xlsx"),
                ("All files", "*.*")
            ]
        )
        if path:
            selected["attachment"] = path
            attachment_label.config(text=f"Selected: {Path(path).name}")

    def on_contact_select(_event=None):
        index = selected_index()
        if index is None or index >= len(visible_contacts):
            return
        selected["id"] = visible_contacts[index]["id"]
        render_history()

    def send_on_enter(event):
        if event.state & 0x4:  # Ctrl+Enter inserts a new line
            message_entry.insert("insert", "\n")
            return "break"
        send_school_message()
        return "break"

    tk.Button(
        button_row, text="Attach Photo / Document",
        command=choose_attachment, bg="#e2e8f0", fg=TEXT,
        relief="flat", padx=10, pady=8, cursor="hand2"
    ).pack(side="left", padx=(0, 7))

    tk.Button(
        button_row, text="Emoji 😊",
        command=lambda: show_emoji_menu(),
        bg="#fef3c7", fg="#92400e",
        relief="flat", padx=10, pady=8, cursor="hand2"
    ).pack(side="left", padx=(0, 7))

    search_var.trace_add("write", lambda *_: refresh_contacts(selected["id"]))
    contact_list.bind("<<ListboxSelect>>", on_contact_select)
    message_entry.bind("<Return>", send_on_enter)

    open_forward_data()

    if all_contacts():
        refresh_contacts()
    else:
        clear_message_view()

    if parent is None:
        win.mainloop()

    return win
