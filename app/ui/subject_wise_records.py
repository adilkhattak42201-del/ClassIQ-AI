import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
import pandas as pd

from app.security.teacher_profiles import list_teacher_profiles


PROJECT_ROOT = Path(__file__).resolve().parents[2]
EXCEL_FILE = Path(
    os.environ.get(
        "CLASSIQ_EXCEL_FILE",
        str(PROJECT_ROOT / "data" / "SMARTCLASS_AI.xlsx")
    )
).resolve()

SHEET_NAME = "18_Subject_Records"

HEADERS = [
    "Record_ID", "Date", "Subject", "Teacher_ID", "Teacher_Name",
    "Student_ID", "Student_Name", "Batch", "Section",
    "Record_Type", "Title", "Details", "Total_Marks",
    "Obtained_Marks", "Teacher_Remarks", "Created_At"
]


class SubjectWiseRecordsWindow:

    def __init__(self, parent):
        self.parent = parent
        self.window = tk.Toplevel(parent)
        self.window.title("ClassIQ AI - Subject-wise Student Records")
        self.window.geometry("1150x760")
        self.window.minsize(950, 650)
        self.window.configure(bg="#f4f6f8")

        self.students = pd.read_excel(
            EXCEL_FILE, sheet_name="01_Students"
        )
        self.teachers = list_teacher_profiles("LOCAL_OPEN_ACCESS")

        self.subject_teachers = {}
        for teacher in self.teachers:
            if teacher.get("account_status") != "active":
                continue
            for subject in teacher.get("subjects", []):
                subject = str(subject).strip()
                if subject:
                    self.subject_teachers.setdefault(subject, []).append(teacher)

        self.subject_var = tk.StringVar()
        self.teacher_var = tk.StringVar()
        self.student_var = tk.StringVar()
        self.type_var = tk.StringVar(value="Classwork")
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.year_var = tk.StringVar(value=str(datetime.now().year))
        self.title_var = tk.StringVar()
        self.total_var = tk.StringVar()
        self.obtained_var = tk.StringVar()

        self._build_ui()
        self._load_subjects()

    def _build_ui(self):
        header = tk.Frame(self.window, bg="#172554", height=75)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="SUBJECT-WISE STUDENT RECORDS",
            bg="#172554",
            fg="white",
            font=("Segoe UI", 17, "bold")
        ).pack(side="left", padx=24, pady=20)

        body = tk.Frame(self.window, bg="#f4f6f8")
        body.pack(fill="both", expand=True, padx=20, pady=15)

        selectors = tk.LabelFrame(
            body, text="Academic Selection",
            bg="#f4f6f8", padx=12, pady=10
        )
        selectors.pack(fill="x", pady=(0, 12))

        self._field(selectors, "Subject", self.subject_var, 0)
        self._field(selectors, "Teacher", self.teacher_var, 1)
        self._field(selectors, "Student", self.student_var, 2)

        tk.Label(
            selectors, text="Academic Year", bg="#f4f6f8"
        ).grid(row=0, column=3, sticky="w", padx=5, pady=4)

        self.year_combo = ttk.Combobox(
            selectors, textvariable=self.year_var,
            values=[str(y) for y in range(datetime.now().year - 10,
                                           datetime.now().year + 31)],
            width=12, state="normal"
        )
        self.year_combo.grid(row=1, column=3, padx=5, pady=4)
        self.year_combo.bind("<<ComboboxSelected>>", self._year_changed)
        self.year_combo.bind("<FocusOut>", self._year_changed)

        self.subject_combo.bind(
            "<<ComboboxSelected>>", self._subject_changed
        )
        self.teacher_combo.bind(
            "<<ComboboxSelected>>", self._teacher_changed
        )
        self.student_combo.bind(
            "<<ComboboxSelected>>", self._refresh_records
        )

        form = tk.LabelFrame(
            body, text="Add Classroom Record",
            bg="#f4f6f8", padx=12, pady=10
        )
        form.pack(fill="x", pady=(0, 12))

        tk.Label(form, text="Date (YYYY-MM-DD)", bg="#f4f6f8").grid(
            row=0, column=0, sticky="w", padx=5, pady=5
        )
        tk.Entry(form, textvariable=self.date_var, width=18).grid(
            row=1, column=0, padx=5, sticky="w"
        )

        tk.Label(form, text="Record Type", bg="#f4f6f8").grid(
            row=0, column=1, sticky="w", padx=5, pady=5
        )
        ttk.Combobox(
            form, textvariable=self.type_var, state="readonly",
            values=[
                "Classwork", "Homework", "Assignment",
                "Test", "Project", "Teacher Remark"
            ], width=18
        ).grid(row=1, column=1, padx=5, sticky="w")

        tk.Label(form, text="Title", bg="#f4f6f8").grid(
            row=0, column=2, sticky="w", padx=5, pady=5
        )
        tk.Entry(form, textvariable=self.title_var, width=28).grid(
            row=1, column=2, padx=5, sticky="w"
        )

        tk.Label(form, text="Total Marks", bg="#f4f6f8").grid(
            row=0, column=3, sticky="w", padx=5, pady=5
        )
        tk.Entry(form, textvariable=self.total_var, width=12).grid(
            row=1, column=3, padx=5, sticky="w"
        )

        tk.Label(form, text="Obtained Marks", bg="#f4f6f8").grid(
            row=0, column=4, sticky="w", padx=5, pady=5
        )
        tk.Entry(form, textvariable=self.obtained_var, width=12).grid(
            row=1, column=4, padx=5, sticky="w"
        )

        tk.Label(form, text="Details", bg="#f4f6f8").grid(
            row=2, column=0, sticky="w", padx=5, pady=(12, 5)
        )
        self.details_text = tk.Text(form, height=3, width=48)
        self.details_text.grid(
            row=3, column=0, columnspan=3, padx=5, sticky="ew"
        )

        tk.Label(form, text="Teacher Remarks", bg="#f4f6f8").grid(
            row=2, column=3, sticky="w", padx=5, pady=(12, 5)
        )
        self.remarks_text = tk.Text(form, height=3, width=35)
        self.remarks_text.grid(
            row=3, column=3, columnspan=2, padx=5, sticky="ew"
        )

        tk.Button(
            form, text="Save Subject Record",
            command=self._save_record,
            bg="#0f766e", fg="white",
            activebackground="#115e59", activeforeground="white",
            font=("Segoe UI Semibold", 10),
            relief="flat", padx=18, pady=8, cursor="hand2"
        ).grid(row=4, column=0, sticky="w", padx=5, pady=12)

        records = tk.LabelFrame(
            body, text="Saved Records",
            bg="#f4f6f8", padx=8, pady=8
        )
        records.pack(fill="both", expand=True)

        columns = (
            "Date", "Type", "Title", "Total",
            "Obtained", "Details", "Remarks"
        )
        self.tree = ttk.Treeview(
            records, columns=columns, show="headings", height=11
        )
        widths = (100, 110, 160, 75, 85, 250, 220)
        for col, width in zip(columns, widths):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=width, minwidth=65)

        scrollbar = ttk.Scrollbar(
            records, orient="vertical", command=self.tree.yview
        )
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def _field(self, parent, label, variable, column):
        tk.Label(
            parent, text=label, bg="#f4f6f8"
        ).grid(row=0, column=column, sticky="w", padx=5, pady=4)

        combo = ttk.Combobox(
            parent, textvariable=variable,
            state="readonly", width=27
        )
        combo.grid(row=1, column=column, padx=5, pady=4)

        if label == "Subject":
            self.subject_combo = combo
        elif label == "Teacher":
            self.teacher_combo = combo
        else:
            self.student_combo = combo

    def _load_subjects(self):
        subjects = sorted(self.subject_teachers, key=str.casefold)
        self.subject_combo["values"] = subjects
        if subjects:
            self.subject_combo.current(0)
            self._subject_changed()

    def _subject_changed(self, event=None):
        subject = self.subject_var.get().strip()
        teachers = self.subject_teachers.get(subject, [])

        self.teacher_lookup = {
            f'{t["full_name"]} ({t["teacher_id"]})': t
            for t in teachers
        }
        values = list(self.teacher_lookup)
        self.teacher_combo["values"] = values
        self.teacher_var.set("")
        self.student_combo["values"] = []
        self.student_var.set("")
        self._clear_records()

        if values:
            self.teacher_combo.current(0)
            self._teacher_changed()

    def _teacher_changed(self, event=None):
        teacher = self.teacher_lookup.get(self.teacher_var.get())
        self.student_lookup = {}

        if not teacher:
            self.student_combo["values"] = []
            return

        assigned = teacher.get("assigned_classes", [])
        allowed = set()

        for item in assigned:
            batch = str(item.get("Batch", "")).strip().casefold()
            section = str(item.get("Section", "")).strip().casefold()
            allowed.add((batch, section))

        values = []
        for row in self.students.to_dict("records"):
            batch = str(row.get("Batch", "")).strip()
            section = str(row.get("Section", "")).strip()

            if (batch.casefold(), section.casefold()) not in allowed:
                continue

            student_id = str(row.get("Student_ID", "")).strip()
            name = str(row.get("Name", "")).strip()
            display = f"{student_id} - {name}"
            self.student_lookup[display] = row
            values.append(display)

        self.student_combo["values"] = values
        self.student_var.set("")
        self._clear_records()

        if values:
            self.student_combo.current(0)
            self._refresh_records()

    def _year_changed(self, event=None):
        year_text = self.year_var.get().strip()
        if not year_text.isdigit() or len(year_text) != 4:
            return

        year = int(year_text)
        if year < 1900 or year > 9999:
            return

        try:
            current_date = datetime.strptime(
                self.date_var.get().strip(), "%Y-%m-%d"
            )
            month, day = current_date.month, current_date.day
        except ValueError:
            month, day = datetime.now().month, datetime.now().day

        while day > 28:
            try:
                updated = datetime(year, month, day)
                break
            except ValueError:
                day -= 1
        else:
            updated = datetime(year, month, day)

        self.date_var.set(updated.strftime("%Y-%m-%d"))
        self._refresh_records()

    def _clear_records(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

    def _ensure_sheet(self, wb):
        if SHEET_NAME in wb.sheetnames:
            ws = wb[SHEET_NAME]
            actual = [ws.cell(1, i + 1).value for i in range(len(HEADERS))]
            if actual != HEADERS:
                raise ValueError(
                    "Subject records sheet headers mismatch. No data was saved."
                )
            return ws

        ws = wb.create_sheet(SHEET_NAME)
        ws.append(HEADERS)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{chr(64 + len(HEADERS))}1"
        return ws

    def _save_record(self):
        subject = self.subject_var.get().strip()
        teacher = self.teacher_lookup.get(self.teacher_var.get())
        student = self.student_lookup.get(self.student_var.get())

        if not subject or not teacher or not student:
            messagebox.showwarning(
                "Selection Required",
                "Subject, assigned teacher aur student select karo.",
                parent=self.window
            )
            return

        date = self.date_var.get().strip()
        try:
            parsed_date = datetime.strptime(date, "%Y-%m-%d")
            selected_year = self.year_var.get().strip()
            if not selected_year.isdigit() or parsed_date.year != int(selected_year):
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Invalid Date", "Date YYYY-MM-DD format mein enter karo aur date ka year selected Academic Year se match hona chahiye.",
                parent=self.window
            )
            return

        title = self.title_var.get().strip()
        if not title:
            messagebox.showwarning(
                "Title Required", "Record ka title enter karo.",
                parent=self.window
            )
            return

        total = self.total_var.get().strip()
        obtained = self.obtained_var.get().strip()
        try:
            total_value = float(total) if total else None
            obtained_value = float(obtained) if obtained else None
            if total_value is not None and total_value < 0:
                raise ValueError
            if obtained_value is not None and obtained_value < 0:
                raise ValueError
            if total_value is not None and obtained_value is not None:
                if obtained_value > total_value:
                    raise ValueError
        except ValueError:
            messagebox.showerror(
                "Invalid Marks",
                "Marks valid numbers hon aur obtained marks total se zyada na hon.",
                parent=self.window
            )
            return

        backup_path = None
        wb = None
        try:
            wb = load_workbook(EXCEL_FILE)
            new_sheet = SHEET_NAME not in wb.sheetnames

            if new_sheet:
                backup_dir = PROJECT_ROOT / "backups"
                backup_dir.mkdir(parents=True, exist_ok=True)
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                backup_path = backup_dir / f"PRE_SUBJECT_RECORDS_{stamp}.xlsx"
                shutil.copy2(EXCEL_FILE, backup_path)

            ws = self._ensure_sheet(wb)
            record_id = f"SUB-{datetime.now().strftime('%Y%m%d%H%M%S%f')}"

            ws.append([
                record_id, date, subject,
                teacher["teacher_id"], teacher["full_name"],
                str(student["Student_ID"]).strip(),
                str(student["Name"]).strip(),
                str(student.get("Batch", "")).strip(),
                str(student.get("Section", "")).strip(),
                self.type_var.get().strip(),
                title,
                self.details_text.get("1.0", "end").strip(),
                total_value, obtained_value,
                self.remarks_text.get("1.0", "end").strip(),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ])

            wb.save(EXCEL_FILE)
            wb.close()
            wb = None

            messagebox.showinfo(
                "Saved",
                "Subject-wise record successfully save ho gaya.",
                parent=self.window
            )

            self.title_var.set("")
            self.total_var.set("")
            self.obtained_var.set("")
            self.details_text.delete("1.0", "end")
            self.remarks_text.delete("1.0", "end")
            self._refresh_records()

        except Exception as exc:
            if wb:
                wb.close()
            messagebox.showerror(
                "Save Error", str(exc), parent=self.window
            )

    def _refresh_records(self, event=None):
        self._clear_records()

        student = self.student_lookup.get(self.student_var.get())
        teacher = self.teacher_lookup.get(self.teacher_var.get())
        subject = self.subject_var.get().strip()
        selected_year = self.year_var.get().strip()

        if not student or not teacher or not subject:
            return

        if not EXCEL_FILE.exists():
            return

        wb = None
        try:
            wb = load_workbook(EXCEL_FILE, read_only=True, data_only=True)
            if SHEET_NAME not in wb.sheetnames:
                return

            ws = wb[SHEET_NAME]
            headers = [cell.value for cell in ws[1]]
            indexes = {name: i for i, name in enumerate(headers)}

            for row in ws.iter_rows(min_row=2, values_only=True):
                if (
                    str(row[indexes["Subject"]] or "").casefold()
                    != subject.casefold()
                    or str(row[indexes["Student_ID"]] or "").casefold()
                    != str(student["Student_ID"]).casefold()
                    or str(row[indexes["Teacher_ID"]] or "").casefold()
                    != teacher["teacher_id"].casefold()
                    or str(row[indexes["Date"]] or "")[:4] != selected_year
                ):
                    continue

                self.tree.insert("", "end", values=(
                    row[indexes["Date"]],
                    row[indexes["Record_Type"]],
                    row[indexes["Title"]],
                    row[indexes["Total_Marks"]],
                    row[indexes["Obtained_Marks"]],
                    row[indexes["Details"]],
                    row[indexes["Teacher_Remarks"]]
                ))
        except Exception as exc:
            messagebox.showerror(
                "Read Error", str(exc), parent=self.window
            )
        finally:
            if wb:
                wb.close()


def open_subject_wise_records(parent):
    return SubjectWiseRecordsWindow(parent)
