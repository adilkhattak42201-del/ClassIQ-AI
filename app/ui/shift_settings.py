import json
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path

import pandas as pd
import student_manager


PROJECT_ROOT = Path(__file__).resolve().parents[2]
SETTINGS_FILE = PROJECT_ROOT / "data" / "attendance_shifts.json"

DEFAULT_SETTINGS = {
    "shifts": [
        {
            "id": "SHIFT-1",
            "name": "Shift 1",
            "start": "09:00",
            "end": "13:00",
            "enabled": True,
        },
        {
            "id": "SHIFT-2",
            "name": "Shift 2",
            "start": "14:00",
            "end": "18:00",
            "enabled": True,
        },
    ],
    "student_shifts": {},
}


def _read_year_settings():
    if not SETTINGS_FILE.exists():
        return {"years": {}}
    try:
        with SETTINGS_FILE.open("r", encoding="utf-8") as file:
            data = json.load(file)
        if "years" in data:
            if not isinstance(data["years"], dict):
                raise ValueError("Year settings must be a dictionary.")
            return data
        # Existing unversioned settings belong to 2026.
        return {"years": {"2026": data}}
    except (OSError, json.JSONDecodeError, ValueError) as exc:
        raise RuntimeError(
            f"Could not read shift settings:\\n{exc}\\n\\n"
            "The original settings file has not been overwritten."
        ) from exc


def load_shift_settings(academic_year=None):
    academic_year = str(academic_year or student_manager.get_selected_academic_year())
    data = _read_year_settings()
    settings = data["years"].get(
        academic_year, json.loads(json.dumps(DEFAULT_SETTINGS))
    )
    if not isinstance(settings.get("shifts"), list):
        raise ValueError("The shifts setting must be a list.")
    if not isinstance(settings.get("student_shifts", {}), dict):
        raise ValueError("Student shift assignments must be a dictionary.")
    settings.setdefault("student_shifts", {})
    return settings


def save_shift_settings(settings, academic_year=None):
    academic_year = str(academic_year or student_manager.get_selected_academic_year())
    data = _read_year_settings()
    data["years"][academic_year] = settings
    SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
    temporary_file = SETTINGS_FILE.with_suffix(".json.tmp")
    try:
        with temporary_file.open("w", encoding="utf-8") as file:
            json.dump(data, file, indent=2, ensure_ascii=False)
            file.write("\n")
        temporary_file.replace(SETTINGS_FILE)
    finally:
        if temporary_file.exists():
            temporary_file.unlink()


class ShiftSettings:
    def __init__(self, parent=None):
        self.parent = parent
        self.root = tk.Toplevel(parent) if parent else tk.Tk()
        self.academic_year = student_manager.get_selected_academic_year()
        self.settings = load_shift_settings(self.academic_year)
        self.current_shift_id = None

        self.root.title("ClassIQ AI - Shift Settings")
        self.root.geometry("900x700")
        self.root.minsize(760, 580)
        self.root.configure(bg="#F4F7FB")

        self._build_ui()
        self._refresh_shifts()
        self._refresh_students()

        self.root.protocol("WM_DELETE_WINDOW", self.close_window)

    def _build_ui(self):
        header = tk.Frame(self.root, bg="#0F172A", height=85)
        header.pack(side="top", fill="x")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="Shift Settings",
            bg="#0F172A",
            fg="white",
            font=("Segoe UI", 21, "bold"),
        ).pack(anchor="w", padx=24, pady=(12, 0))

        tk.Label(
            header,
            text="Configure class timings and student shift assignments",
            bg="#0F172A",
            fg="#CBD5E1",
            font=("Segoe UI", 10),
        ).pack(anchor="w", padx=26)

        body = tk.Frame(self.root, bg="#F4F7FB")
        shift_panel = tk.LabelFrame(
            body,
            text="Class Shifts",
            bg="#F4F7FB",
            fg="#172033",
            font=("Segoe UI", 10, "bold"),
            padx=12,
            pady=10,
        )
        shift_panel.pack(fill="x")

        self.shift_list = tk.Listbox(
            shift_panel,
            height=5,
            font=("Segoe UI", 10),
            exportselection=False,
        )
        self.shift_list.pack(side="left", fill="both", expand=True, padx=(0, 14))
        self.shift_list.bind("<<ListboxSelect>>", self._select_shift)

        fields = tk.Frame(shift_panel, bg="#F4F7FB")
        fields.pack(side="left", fill="y")

        self.name_var = tk.StringVar()
        self.enabled_var = tk.BooleanVar(value=True)

        self.start_hour_var = tk.StringVar(value="9")
        self.start_minute_var = tk.StringVar(value="00")
        self.start_ampm_var = tk.StringVar(value="AM")
        self.end_hour_var = tk.StringVar(value="1")
        self.end_minute_var = tk.StringVar(value="00")
        self.end_ampm_var = tk.StringVar(value="PM")

        tk.Label(
            fields, text="Shift name", bg="#F4F7FB",
            fg="#334155", font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(3, 0))

        ttk.Entry(
            fields, textvariable=self.name_var, width=24
        ).pack(anchor="w", pady=(0, 4))

        for label, hour_var, minute_var, ampm_var in (
            ("Start time", self.start_hour_var, self.start_minute_var, self.start_ampm_var),
            ("End time", self.end_hour_var, self.end_minute_var, self.end_ampm_var),
        ):
            tk.Label(
                fields, text=label, bg="#F4F7FB",
                fg="#334155", font=("Segoe UI", 9, "bold")
            ).pack(anchor="w", pady=(3, 0))

            time_row = tk.Frame(fields, bg="#F4F7FB")
            time_row.pack(anchor="w", pady=(0, 4))

            ttk.Combobox(
                time_row, textvariable=hour_var,
                values=[str(hour) for hour in range(1, 13)],
                state="readonly", width=3
            ).pack(side="left")

            tk.Label(
                time_row, text=":", bg="#F4F7FB", fg="#334155"
            ).pack(side="left")

            ttk.Combobox(
                time_row, textvariable=minute_var,
                values=[f"{minute:02d}" for minute in range(60)],
                state="readonly", width=3
            ).pack(side="left", padx=(0, 4))

            ttk.Combobox(
                time_row, textvariable=ampm_var,
                values=["AM", "PM"], state="readonly", width=4
            ).pack(side="left")

        ttk.Checkbutton(
            fields,
            text="Shift enabled",
            variable=self.enabled_var,
        ).pack(anchor="w", pady=5)

        shift_buttons = tk.Frame(shift_panel, bg="#F4F7FB")
        shift_buttons.pack(side="right", fill="y", padx=(12, 0))

        self._make_action_button(
            shift_buttons, "Add Shift", self.add_shift,
            "#16A34A", "#15803D"
        )

        self._make_action_button(
            shift_buttons, "Save Shift", self.save_current_shift,
            "#2563EB", "#1D4ED8"
        )

        self._make_action_button(
            shift_buttons, "Delete Shift", self.delete_shift,
            "#DC2626", "#B91C1C"
        )

        assignment_panel = tk.LabelFrame(
            body,
            text="Student Shift Assignment",
            bg="#F4F7FB",
            fg="#172033",
            font=("Segoe UI", 10, "bold"),
            padx=12,
            pady=10,
        )
        assignment_panel.pack(fill="both", expand=True, pady=(14, 0))

        tk.Label(
            assignment_panel,
            text="Select a student, choose a shift, then click Assign.",
            bg="#F4F7FB",
            fg="#475569",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(0, 8))

        student_table_frame = tk.Frame(
            assignment_panel,
            bg="#F4F7FB",
        )
        student_table_frame.pack(
            side="left", fill="both", expand=True
        )
        student_table_frame.rowconfigure(0, weight=1)
        student_table_frame.columnconfigure(0, weight=1)

        self.student_tree = ttk.Treeview(
            student_table_frame,
            columns=("student_id", "name", "shift"),
            show="headings",
            height=8,
        )

        for column, title, width in (
            ("student_id", "Student ID", 150),
            ("name", "Student Name", 260),
            ("shift", "Assigned Shift", 180),
        ):
            self.student_tree.heading(column, text=title)
            self.student_tree.column(column, width=width, anchor="w")

        student_scroll = ttk.Scrollbar(
            student_table_frame,
            orient="vertical",
            command=self.student_tree.yview,
        )
        student_horizontal_scroll = ttk.Scrollbar(
            student_table_frame,
            orient="horizontal",
            command=self.student_tree.xview,
        )
        self.student_tree.configure(
            yscrollcommand=student_scroll.set,
            xscrollcommand=student_horizontal_scroll.set,
        )

        self.student_tree.grid(row=0, column=0, sticky="nsew")
        student_scroll.grid(row=0, column=1, sticky="ns")
        student_horizontal_scroll.grid(
            row=1, column=0, sticky="ew"
        )

        self.student_tree.bind(
            "<MouseWheel>", self._on_student_mousewheel
        )
        self.student_tree.bind(
            "<Button-4>", self._on_student_mousewheel
        )
        self.student_tree.bind(
            "<Button-5>", self._on_student_mousewheel
        )

        assignment_controls = tk.Frame(
            assignment_panel,
            bg="#F4F7FB",
        )
        assignment_controls.pack(side="left", fill="y", padx=(14, 0))

        self.assignment_shift_var = tk.StringVar()

        tk.Label(
            assignment_controls,
            text="Shift",
            bg="#F4F7FB",
            fg="#334155",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")

        self.assignment_shift_combo = ttk.Combobox(
            assignment_controls,
            textvariable=self.assignment_shift_var,
            state="readonly",
            width=19,
        )
        self.assignment_shift_combo.pack(anchor="w", pady=(3, 8))

        self._make_action_button(
            assignment_controls, "Assign Shift", self.assign_student,
            "#0F766E", "#115E59"
        )

        self._make_action_button(
            assignment_controls, "Refresh Students",
            self._refresh_students, "#475569", "#334155"
        )

        footer = tk.Frame(
            self.root, bg="#F4F7FB", height=58
        )
        footer.pack(
            side="bottom", fill="x", padx=22, pady=(0, 10)
        )
        footer.pack_propagate(False)

        self._make_action_button(
            footer, "Save All Settings", self.save_all,
            "#7C3AED", "#6D28D9"
        ).pack(side="right", padx=(8, 0))

        self._make_action_button(
            footer, "Close", self.close_window,
            "#475569", "#334155"
        ).pack(side="right")

        body.pack(fill="both", expand=True, padx=22, pady=16)

    def _make_action_button(
        self, parent, text, command, color, hover_color,
        foreground="white"
    ):
        button = tk.Button(
            parent,
            text=text,
            command=command,
            bg=color,
            fg=foreground,
            activebackground=hover_color,
            activeforeground=foreground,
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            bd=0,
            padx=12,
            pady=7,
            cursor="hand2",
            highlightthickness=0,
        )

        button.bind(
            "<Enter>",
            lambda _event: button.configure(bg=hover_color)
        )
        button.bind(
            "<Leave>",
            lambda _event: button.configure(bg=color)
        )
        button.pack(fill="x", pady=4)
        return button

    def _refresh_shifts(self, select_id=None):
        self.shift_list.delete(0, tk.END)
        shifts = self.settings["shifts"]

        for shift in shifts:
            state = "ON" if shift.get("enabled", True) else "OFF"
            self.shift_list.insert(
                tk.END,
                f'{shift["name"]}  [{state}]  '
                f'{self._display_time(shift["start"])} - '
                f'{self._display_time(shift["end"])}',
            )

        enabled_names = [
            shift["name"]
            for shift in shifts
            if shift.get("enabled", True)
        ]
        self.assignment_shift_combo["values"] = enabled_names

        if enabled_names and self.assignment_shift_var.get() not in enabled_names:
            self.assignment_shift_var.set(enabled_names[0])
        elif not enabled_names:
            self.assignment_shift_var.set("")

        if select_id:
            for index, shift in enumerate(shifts):
                if shift["id"] == select_id:
                    self.shift_list.selection_clear(0, tk.END)
                    self.shift_list.selection_set(index)
                    self.shift_list.activate(index)
                    self._load_shift_fields(shift)
                    break
        elif shifts and not self.current_shift_id:
            self.shift_list.selection_set(0)
            self._load_shift_fields(shifts[0])

    def _select_shift(self, _event=None):
        selected = self.shift_list.curselection()
        if not selected:
            return

        self._load_shift_fields(self.settings["shifts"][selected[0]])

    @staticmethod
    def _to_24_hour(hour_value, minute_value, ampm_value):
        hour = int(hour_value)
        minute = int(minute_value)
        ampm = ampm_value.upper()

        if not 1 <= hour <= 12 or not 0 <= minute <= 59 or ampm not in ("AM", "PM"):
            raise ValueError("Invalid 12-hour time.")

        hour %= 12
        if ampm == "PM":
            hour += 12
        return f"{hour:02d}:{minute:02d}"

    @staticmethod
    def _load_time_fields(value, hour_var, minute_var, ampm_var):
        hour24, minute = map(int, value.split(":"))
        ampm = "AM" if hour24 < 12 else "PM"
        hour12 = hour24 % 12 or 12
        hour_var.set(str(hour12))
        minute_var.set(f"{minute:02d}")
        ampm_var.set(ampm)

    @staticmethod
    def _display_time(value):
        hour24, minute = map(int, value.split(":"))
        ampm = "AM" if hour24 < 12 else "PM"
        hour12 = hour24 % 12 or 12
        return f"{hour12}:{minute:02d} {ampm}"

    def _load_shift_fields(self, shift):
        self.current_shift_id = shift["id"]
        self.name_var.set(shift["name"])
        self._load_time_fields(
            shift["start"], self.start_hour_var,
            self.start_minute_var, self.start_ampm_var
        )
        self._load_time_fields(
            shift["end"], self.end_hour_var,
            self.end_minute_var, self.end_ampm_var
        )
        self.enabled_var.set(bool(shift.get("enabled", True)))

    def _validate_shift_fields(self):
        name = self.name_var.get().strip()

        if not name:
            messagebox.showwarning(
                "Shift Settings", "Shift name is required.", parent=self.root
            )
            return None

        try:
            start = self._to_24_hour(
                self.start_hour_var.get(),
                self.start_minute_var.get(),
                self.start_ampm_var.get(),
            )
            end = self._to_24_hour(
                self.end_hour_var.get(),
                self.end_minute_var.get(),
                self.end_ampm_var.get(),
            )
        except (ValueError, TypeError):
            messagebox.showwarning(
                "Shift Settings",
                "Please select valid hour, minute and AM/PM values.",
                parent=self.root,
            )
            return None

        if start == end:
            messagebox.showwarning(
                "Shift Settings",
                "Start and end time cannot be identical.",
                parent=self.root,
            )
            return None

        return {
            "name": name,
            "start": start,
            "end": end,
            "enabled": bool(self.enabled_var.get()),
        }

    def add_shift(self):
        details = self._validate_shift_fields()
        if details is None:
            return

        names = {
            shift["name"].strip().casefold()
            for shift in self.settings["shifts"]
        }
        if details["name"].casefold() in names:
            messagebox.showwarning(
                "Shift Settings",
                "A shift with this name already exists.",
                parent=self.root,
            )
            return

        shift_id = f'SHIFT-{len(self.settings["shifts"]) + 1}'
        existing_ids = {shift["id"] for shift in self.settings["shifts"]}
        number = len(self.settings["shifts"]) + 1

        while shift_id in existing_ids:
            number += 1
            shift_id = f"SHIFT-{number}"

        self.settings["shifts"].append({"id": shift_id, **details})
        self.current_shift_id = shift_id
        self._refresh_shifts(select_id=shift_id)
        self._refresh_students()

    def save_current_shift(self):
        details = self._validate_shift_fields()
        if details is None:
            return

        shift = next(
            (
                item
                for item in self.settings["shifts"]
                if item["id"] == self.current_shift_id
            ),
            None,
        )

        if shift is None:
            messagebox.showinfo(
                "Shift Settings",
                "Select an existing shift or click Add Shift first.",
                parent=self.root,
            )
            return

        duplicate_name = any(
            item["id"] != shift["id"]
            and item["name"].strip().casefold() == details["name"].casefold()
            for item in self.settings["shifts"]
        )
        if duplicate_name:
            messagebox.showwarning(
                "Shift Settings",
                "Another shift already uses this name.",
                parent=self.root,
            )
            return

        shift.update(details)
        self._refresh_shifts(select_id=shift["id"])
        self._refresh_students()

    def delete_shift(self):
        shift = next(
            (
                item
                for item in self.settings["shifts"]
                if item["id"] == self.current_shift_id
            ),
            None,
        )
        if shift is None:
            return

        assigned = [
            student_id
            for student_id, shift_id in self.settings["student_shifts"].items()
            if shift_id == shift["id"]
        ]
        if assigned:
            messagebox.showwarning(
                "Shift Settings",
                f'{shift["name"]} has {len(assigned)} assigned student(s). '
                "Reassign those students before deleting this shift.",
                parent=self.root,
            )
            return

        if not messagebox.askyesno(
            "Delete Shift",
            f'Delete "{shift["name"]}" from the unsaved settings?',
            parent=self.root,
        ):
            return

        self.settings["shifts"].remove(shift)
        self.current_shift_id = None
        self.name_var.set("")
        self.start_hour_var.set("9")
        self.start_minute_var.set("00")
        self.start_ampm_var.set("AM")
        self.end_hour_var.set("1")
        self.end_minute_var.set("00")
        self.end_ampm_var.set("PM")
        self.enabled_var.set(True)
        self._refresh_shifts()
        self._refresh_students()

    def _on_student_mousewheel(self, event):
        if getattr(event, "num", None) == 4:
            self.student_tree.yview_scroll(-1, "units")
        elif getattr(event, "num", None) == 5:
            self.student_tree.yview_scroll(1, "units")
        else:
            delta = getattr(event, "delta", 0)
            if delta:
                direction = -1 if delta > 0 else 1
                self.student_tree.yview_scroll(direction, "units")
        return "break"

    def _refresh_students(self):
        for item in self.student_tree.get_children():
            self.student_tree.delete(item)

        try:
            students = student_manager.load_students()
            selected_year = str(self.academic_year)
            students = students[
                students["Academic_Year"].astype(str).str.strip()
                == selected_year
            ]
        except Exception as exc:
            messagebox.showerror(
                "Student Data Error",
                str(exc),
                parent=self.root,
            )
            return

        shifts_by_id = {
            shift["id"]: shift["name"]
            for shift in self.settings["shifts"]
        }

        for _, student in students.iterrows():
            student_id = str(student.get("Student_ID", "")).strip()
            if not student_id:
                continue

            shift_id = self.settings["student_shifts"].get(
                student_id.upper(),
                "",
            )
            shift_name = shifts_by_id.get(shift_id, "Unassigned")

            self.student_tree.insert(
                "",
                "end",
                iid=student_id.upper(),
                values=(
                    student_id,
                    student.get("Name", ""),
                    shift_name,
                ),
            )

    def assign_student(self):
        selected = self.student_tree.selection()
        shift_name = self.assignment_shift_var.get().strip()

        if not selected:
            messagebox.showwarning(
                "Student Shift",
                "Select a student first.",
                parent=self.root,
            )
            return

        if not shift_name:
            messagebox.showwarning(
                "Student Shift",
                "No enabled shifts are available.",
                parent=self.root,
            )
            return

        shift = next(
            (
                item
                for item in self.settings["shifts"]
                if item["name"] == shift_name
                and item.get("enabled", True)
            ),
            None,
        )
        if shift is None:
            return

        self.settings["student_shifts"][selected[0]] = shift["id"]
        self._refresh_students()
        self.student_tree.selection_set(selected[0])

    def save_all(self):
        # Preserve pending edits in the currently selected shift.
        if self.current_shift_id:
            details = self._validate_shift_fields()
            if details is None:
                return

            shift = next(
                (
                    item for item in self.settings["shifts"]
                    if item["id"] == self.current_shift_id
                ),
                None,
            )

            if shift is not None:
                duplicate_name = any(
                    item["id"] != shift["id"]
                    and item["name"].strip().casefold()
                    == details["name"].casefold()
                    for item in self.settings["shifts"]
                )
                if duplicate_name:
                    messagebox.showwarning(
                        "Shift Settings",
                        "Another shift already uses this name.",
                        parent=self.root,
                    )
                    return

                shift.update(details)
                self._refresh_shifts(select_id=shift["id"])
                self._refresh_students()

        try:
            save_shift_settings(self.settings, self.academic_year)
        except Exception as exc:
            messagebox.showerror(
                "Save Error",
                f"Could not save shift settings:\n{exc}",
                parent=self.root,
            )
            return

        messagebox.showinfo(
            "Shift Settings",
            "Shift timings and student assignments saved successfully.",
            parent=self.root,
        )

    def close_window(self):
        if self.parent is None:
            self.root.destroy()
        else:
            self.root.destroy()


def open_shift_settings(parent=None):
    window = ShiftSettings(parent)
    return window.root


if __name__ == "__main__":
    app = ShiftSettings()
    app.root.mainloop()


