import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
import subprocess
import sys

import student_manager


PROJECT_ROOT = Path(__file__).resolve().parents[2]
CAMERA_FILE = PROJECT_ROOT / "attendance_camera.py"
FEE_CAMERA_FILE = PROJECT_ROOT / "fee_verification_camera.py"


class AIAttendanceCenter:
    def __init__(self, parent=None, current_user=None):
        self.parent = parent
        self.current_user = current_user

        if parent is None:
            self.root = tk.Tk()
            self.standalone = True
        else:
            self.root = tk.Toplevel(parent)
            self.standalone = False

        self.root.title("ClassIQ AI - AI Face Attendance Center")
        self.root.geometry("1100x700")
        self.root.minsize(950, 620)
        self.root.configure(bg="#F4F7FB")

        self._build_ui()
        self._apply_role_visibility()
        self.root.after_idle(
            lambda: self.root.state("zoomed")
            if self.root.winfo_exists() else None
        )

        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.close_window
        )

    def _apply_role_visibility(self):
        if self.current_user and self.current_user.get("role") == "admin":
            return

        def walk_widgets(parent):
            for widget in parent.winfo_children():
                yield widget
                yield from walk_widgets(widget)

        for widget in walk_widgets(self.root):
            if isinstance(widget, tk.Button):
                label = widget.cget("text")

                if label == "REGISTER FACE":
                    card = widget.master
                    cards = card.master
                    card.grid_remove()

                    for sibling in cards.winfo_children():
                        title = ""
                        for item in sibling.winfo_children():
                            if isinstance(item, tk.Label):
                                title = item.cget("text")
                                if title in (
                                    "AI Attendance Scanner",
                                    "Attendance History"
                                ):
                                    break

                        if title == "AI Attendance Scanner":
                            sibling.grid_configure(column=0)
                        elif title == "Attendance History":
                            sibling.grid_configure(column=1)

                    cards.grid_columnconfigure(0, weight=1)
                    cards.grid_columnconfigure(1, weight=1)
                    cards.grid_columnconfigure(2, weight=0)

                elif label == "FEE VERIFICATION":
                    widget.master.grid_remove()

                elif label in ("Shift Settings", "Preview Auto Absences"):
                    widget.pack_forget()

    def _build_ui(self):
        # Header
        header = tk.Frame(
            self.root,
            bg="#111827",
            height=90
        )
        header.pack(
            side="top",
            fill="x"
        )
        header.pack_propagate(False)

        tk.Label(
            header,
            text="ClassIQ AI",
            bg="#111827",
            fg="white",
            font=("Segoe UI", 24, "bold")
        ).pack(
            anchor="w",
            padx=30,
            pady=(15, 0)
        )

        tk.Label(
            header,
            text="AI Face Attendance Center",
            bg="#111827",
            fg="#CBD5E1",
            font=("Segoe UI", 11)
        ).pack(
            anchor="w",
            padx=32
        )

        # Scrollable main content; header and bottom buttons stay fixed.
        page_area = tk.Frame(self.root, bg="#F4F7FB")
        page_area.pack(fill="both", expand=True)

        page_canvas = tk.Canvas(
            page_area, bg="#F4F7FB", highlightthickness=0
        )
        page_scrollbar = ttk.Scrollbar(
            page_area, orient="vertical", command=page_canvas.yview
        )
        page_canvas.configure(yscrollcommand=page_scrollbar.set)
        page_scrollbar.pack(side="right", fill="y")
        page_canvas.pack(side="left", fill="both", expand=True)

        scrollable_frame = tk.Frame(page_canvas, bg="#F4F7FB")
        content_window = page_canvas.create_window(
            (0, 0), window=scrollable_frame, anchor="nw"
        )

        scrollable_frame.bind(
            "<Configure>",
            lambda event: page_canvas.configure(
                scrollregion=page_canvas.bbox("all")
            )
        )
        page_canvas.bind(
            "<Configure>",
            lambda event: page_canvas.itemconfigure(
                content_window, width=event.width
            )
        )

        def _on_page_mousewheel(event):
            try:
                if event.widget.winfo_toplevel() != page_canvas.winfo_toplevel():
                    return
            except Exception:
                return

            if getattr(event, "num", None) == 4:
                units = -1
            elif getattr(event, "num", None) == 5:
                units = 1
            else:
                delta = getattr(event, "delta", 0)
                if not delta:
                    return
                units = int(-delta / 120)
                if units == 0:
                    units = -1 if delta > 0 else 1

            page_canvas.yview_scroll(units, "units")

        page_canvas.bind_all("<MouseWheel>", _on_page_mousewheel, add="+")
        page_canvas.bind_all("<Button-4>", _on_page_mousewheel, add="+")
        page_canvas.bind_all("<Button-5>", _on_page_mousewheel, add="+")

        main = tk.Frame(scrollable_frame, bg="#F4F7FB")
        main.pack(fill="both", expand=True, padx=35, pady=30)

        tk.Label(
            main,
            text="AI ATTENDANCE CENTER",
            bg="#F4F7FB",
            fg="#111827",
            font=("Segoe UI", 18, "bold")
        ).pack(
            anchor="w"
        )

        tk.Label(
            main,
            text="Manage face registration and automatic AI attendance.",
            bg="#F4F7FB",
            fg="#64748B",
            font=("Segoe UI", 10)
        ).pack(
            anchor="w",
            pady=(4, 25)
        )

        # Cards area
        cards = tk.Frame(
            main,
            bg="#F4F7FB"
        )
        cards.pack(
            fill="both",
            expand=True
        )

        self._create_card(
            cards,
            "1",
            "Register New Student Face",
            "Select a student and register their face using the camera.",
            "REGISTER FACE",
            self.register_face
        ).grid(
            row=0,
            column=0,
            padx=(0, 12),
            pady=10,
            sticky="nsew"
        )

        self._create_card(
            cards,
            "2",
            "AI Attendance Scanner",
            "Recognize registered students and automatically mark attendance.",
            "START AI SCANNER",
            self.start_scanner
        ).grid(
            row=0,
            column=1,
            padx=12,
            pady=10,
            sticky="nsew"
        )

        self._create_card(
            cards,
            "3",
            "Attendance History",
            "Open attendance records, search students and review history.",
            "OPEN HISTORY",
            self.open_history
        ).grid(
            row=0,
            column=2,
            padx=(12, 0),
            pady=10,
            sticky="nsew"
        )

        self._create_card(
            cards,
            "4",
            "Fee Verification",
            "Recognize a student and privately review their complete fee history.",
            "FEE VERIFICATION",
            self.start_fee_verification
        ).grid(
            row=1,
            column=0,
            padx=(0, 12),
            pady=10,
            sticky="nsew"
        )

        cards.grid_rowconfigure(1, weight=1)

        cards.grid_columnconfigure(
            0,
            weight=1
        )
        cards.grid_columnconfigure(
            1,
            weight=1
        )
        cards.grid_columnconfigure(
            2,
            weight=1
        )
        cards.grid_rowconfigure(
            0,
            weight=1
        )

        # Bottom information
        status = tk.Frame(
            main,
            bg="white",
            bd=0,
            highlightthickness=1,
            highlightbackground="#E2E8F0"
        )
        status.pack(
            fill="x",
            pady=(20, 0)
        )

        tk.Label(
            status,
            text="â— AI SYSTEM READY",
            bg="white",
            fg="#059669",
            font=("Segoe UI", 10, "bold")
        ).pack(
            side="left",
            padx=18,
            pady=14
        )

        tk.Label(
            status,
            text="Face registration â†’ Recognition â†’ Automatic attendance",
            bg="white",
            fg="#64748B",
            font=("Segoe UI", 9)
        ).pack(
            side="right",
            padx=18
        )

        # Bottom buttons
        bottom = tk.Frame(
            self.root,
            bg="#F4F7FB"
        )
        bottom.pack(
            side="bottom",
            fill="x",
            padx=35,
            pady=(0, 20)
        )

        tk.Button(
            bottom,
            text="Shift Settings",
            command=self.open_shift_settings,
            bg="#7C3AED",
            fg="white",
            activebackground="#6D28D9",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=9,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(side="right", padx=(0, 10))

        tk.Button(
            bottom,
            text="Preview Auto Absences",
            command=self.preview_auto_absences,
            bg="#0F766E",
            fg="white",
            activebackground="#115E59",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=9,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(side="right", padx=(0, 10))

        tk.Button(
            bottom,
            text="Back to Dashboard",
            command=self.close_window,
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=22,
            pady=9,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(
            side="right"
        )

    def _create_card(
        self,
        parent,
        number,
        title,
        description,
        button_text,
        command
    ):
        card = tk.Frame(
            parent,
            bg="white",
            bd=0,
            highlightthickness=1,
            highlightbackground="#E2E8F0"
        )

        tk.Label(
            card,
            text=number,
            bg="#2563EB",
            fg="white",
            font=("Segoe UI", 16, "bold"),
            width=3,
            height=1
        ).pack(
            anchor="w",
            padx=25,
            pady=(25, 18)
        )

        tk.Label(
            card,
            text=title,
            bg="white",
            fg="#111827",
            font=("Segoe UI", 14, "bold"),
            wraplength=250,
            justify="left"
        ).pack(
            anchor="w",
            padx=25
        )

        tk.Label(
            card,
            text=description,
            bg="white",
            fg="#64748B",
            font=("Segoe UI", 10),
            wraplength=250,
            justify="left"
        ).pack(
            anchor="w",
            padx=25,
            pady=(10, 25)
        )

        tk.Button(
            card,
            text=button_text,
            command=command,
            bg="#111827",
            fg="white",
            activebackground="#1F2937",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=10,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).pack(
            anchor="w",
            padx=25,
            pady=(0, 25)
        )

        return card

    def _require_admin(self, feature_name):
        if not self.current_user or self.current_user.get("role") != "admin":
            messagebox.showwarning(
                "Access Restricted",
                f"{feature_name} is available to Admin only.",
                parent=self.root
            )
            return False
        return True

    def register_face(self):
        if not self._require_admin("Face Registration"):
            return
        students = student_manager.load_students()

        if students.empty:
            messagebox.showwarning(
                "No Students",
                "No students are available for face registration."
            )
            return

        self._show_student_selector()

    def _show_student_selector(self):
        if not self._require_admin("Face Registration"):
            return
        dialog = tk.Toplevel(self.root)
        dialog.title("Select Student - Face Registration")
        dialog.geometry("500x350")
        dialog.configure(bg="#F4F7FB")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(
            dialog,
            text="REGISTER STUDENT FACE",
            bg="#F4F7FB",
            fg="#111827",
            font=("Segoe UI", 16, "bold")
        ).pack(
            pady=(30, 5)
        )

        tk.Label(
            dialog,
            text="Select a student to register their face.",
            bg="#F4F7FB",
            fg="#64748B",
            font=("Segoe UI", 10)
        ).pack(
            pady=(0, 25)
        )

        students = student_manager.load_students()

        options = []

        for _, row in students.iterrows():
            student_id = str(row["Student_ID"]).strip()
            name = str(row["Name"]).strip()
            options.append(
                f"{student_id} - {name}"
            )

        selected = tk.StringVar()

        combo = ttk.Combobox(
            dialog,
            textvariable=selected,
            values=options,
            state="readonly",
            width=40
        )
        combo.pack(
            padx=30,
            pady=10
        )

        if options:
            combo.current(0)

        def continue_registration():
            value = selected.get().strip()

            if not value:
                messagebox.showwarning(
                    "Select Student",
                    "Please select a student first.",
                    parent=dialog
                )
                return

            student_id = value.split(" - ", 1)[0].strip()

            dialog.destroy()
            self._launch_face_registration(
                student_id
            )

        tk.Button(
            dialog,
            text="Continue to Face Registration",
            command=continue_registration,
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=18,
            pady=10,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(
            pady=25
        )

    def _launch_face_registration(self, student_id):
        if not self._require_admin("Face Registration"):
            return
        registration_file = PROJECT_ROOT / "register_face.py"

        try:
            student = student_manager.get_student(student_id)

            if student is None:
                messagebox.showerror(
                    "Student Not Found",
                    f"Student {student_id} was not found."
                )
                return

            if not registration_file.exists():
                messagebox.showerror(
                    "Registration Error",
                    "register_face.py was not found."
                )
                return

            subprocess.Popen(
                [
                    sys.executable,
                    str(registration_file),
                    str(student_id)
                ],
                cwd=str(PROJECT_ROOT)
            )

        except Exception as error:
            messagebox.showerror(
                "Registration Error",
                str(error)
            )
    def start_scanner(self):
        if not CAMERA_FILE.exists():
            messagebox.showerror(
                "Camera Error",
                "attendance_camera.py was not found.",
                parent=self.root
            )
            return

        try:
            if not self.current_user:
                messagebox.showwarning(
                    "Login Required",
                    "Please sign in before starting the scanner.",
                    parent=self.root
                )
                return

            role = self.current_user.get("role")
            command = [sys.executable, str(CAMERA_FILE)]

            if role == "teacher":
                from app.security.teacher_access import filter_students_for_user

                students = student_manager.load_students()
                assigned_students = filter_students_for_user(
                    students,
                    self.current_user
                )

                allowed_ids = [
                    str(value).strip()
                    for value in assigned_students["Student_ID"].tolist()
                    if str(value).strip()
                ]

                if not allowed_ids:
                    messagebox.showwarning(
                        "No Assigned Students",
                        "No students are assigned to your teacher account.",
                        parent=self.root
                    )
                    return

                command.extend([
                    "--allowed-students",
                    ",".join(allowed_ids)
                ])

            elif role != "admin":
                messagebox.showwarning(
                    "Access Restricted",
                    "Your account is not permitted to use the AI Scanner.",
                    parent=self.root
                )
                return

            subprocess.Popen(
                command,
                cwd=str(PROJECT_ROOT)
            )

            messagebox.showinfo(
                "AI Scanner Started",
                "AI Attendance Scanner has been started.",
                parent=self.root
            )

        except Exception as error:
            messagebox.showerror(
                "Scanner Error",
                str(error),
                parent=self.root
            )

    def open_shift_settings(self):
        if not self._require_admin("Shift Settings"):
            return
        try:
            from app.ui.shift_settings import open_shift_settings
            open_shift_settings(self.root)
        except Exception as error:
            messagebox.showerror(
                "Shift Settings Error",
                str(error),
                parent=self.root
            )

    def start_fee_verification(self):
        if not self._require_admin("Fee Verification"):
            return

        if not FEE_CAMERA_FILE.exists():
            messagebox.showerror(
                "Fee Verification Error",
                "fee_verification_camera.py was not found.",
                parent=self.root
            )
            return

        try:
            subprocess.Popen(
                [sys.executable, str(FEE_CAMERA_FILE)],
                cwd=str(PROJECT_ROOT)
            )
            messagebox.showinfo(
                "Fee Verification",
                "Fee Verification camera started. Attendance will not be marked.",
                parent=self.root
            )
        except Exception as error:
            messagebox.showerror(
                "Fee Verification Error",
                str(error),
                parent=self.root
            )

    def open_history(self):
        try:
            from app.ui.attendance_management import (
                AttendanceManagement
            )

            AttendanceManagement(
                self.root, current_user=self.current_user
            )

        except Exception as error:
            messagebox.showerror(
                "Attendance History Error",
                str(error)
            )

    def preview_auto_absences(self):
        if not self._require_admin("Auto Absence Preview"):
            return
        """Show a read-only preview; never write attendance records."""
        from tkinter import Toplevel, Text, Scrollbar, messagebox
        from tkinter import RIGHT, Y, BOTH, END

        try:
            import sys
            if str(PROJECT_ROOT) not in sys.path:
                sys.path.insert(0, str(PROJECT_ROOT))

            from attendance_manager import mark_shift_absences

            result = mark_shift_absences(dry_run=True)
            if result.get("dry_run") is not True:
                raise RuntimeError("Safety check failed: preview did not remain in dry-run mode.")

            dialog = Toplevel(self.root)
            dialog.title("ClassIQ AI - Automatic Absence Preview")
            dialog.geometry("760x480")
            dialog.minsize(560, 350)
            dialog.transient(self.root)

            heading = tk.Label(
                dialog,
                text="AUTOMATIC ABSENCE PREVIEW ? READ ONLY",
                font=("Segoe UI", 12, "bold"),
                fg="#0F766E"
            )
            heading.pack(anchor="w", padx=14, pady=(14, 6))

            text_frame = tk.Frame(dialog)
            text_frame.pack(fill=BOTH, expand=True, padx=14, pady=8)

            scrollbar = Scrollbar(text_frame)
            scrollbar.pack(side=RIGHT, fill=Y)

            output = Text(
                text_frame,
                wrap="word",
                font=("Consolas", 10),
                yscrollcommand=scrollbar.set
            )
            output.pack(side="left", fill=BOTH, expand=True)
            scrollbar.config(command=output.yview)

            output.insert(END, f"Result: {result.get('message', 'Preview completed.')}\n")
            output.insert(END, f"Eligible candidates: {len(result.get('candidates', []))}\n")
            output.insert(END, f"Records written: {result.get('marked_count', 0)}\n\n")

            candidates = result.get("candidates", [])
            if candidates:
                for item in candidates:
                    output.insert(
                        END,
                        f"Student ID: {item.get('Student_ID', '')} | "
                        f"Name: {item.get('Name', '')} | "
                        f"Shift: {item.get('Shift_Name', item.get('Shift_ID', ''))} | "
                        f"Date: {item.get('Date', '')}\n"
                    )
            else:
                output.insert(
                    END,
                    "No eligible candidates found.\n"
                    "Check that students have valid shift assignments, "
                    "the academic calendar marks today as a working day, "
                    "and the assigned shifts have ended.\n"
                )

            output.configure(state="disabled")

            tk.Button(
                dialog,
                text="Close",
                command=dialog.destroy,
                bg="#2563EB",
                fg="white",
                relief="flat",
                padx=20,
                pady=7
            ).pack(anchor="e", padx=14, pady=(0, 14))

        except Exception as error:
            messagebox.showerror(
                "Absence Preview Error",
                f"Preview could not be completed safely.\n\n{error}",
                parent=self.root
            )

    def close_window(self):
        try:
            if self.standalone:
                self.root.destroy()
            else:
                self.root.destroy()
                self.parent.deiconify()
                self.parent.lift()
                self.parent.focus_force()

        except Exception:
            try:
                self.root.destroy()
            except Exception:
                pass


def open_ai_attendance_center(parent=None, current_user=None):
    window = AIAttendanceCenter(parent, current_user=current_user)
    return window.root


if __name__ == "__main__":
    app = AIAttendanceCenter()
    app.root.mainloop()


