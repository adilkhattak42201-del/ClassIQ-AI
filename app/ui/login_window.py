import tkinter as tk
from tkinter import ttk, messagebox

from app.security.teacher_auth import (
    authenticate_teacher,
    create_first_admin,
    is_first_admin_required,
    change_teacher_password,
)


class LoginWindow:
    BG = "#071426"
    PANEL = "#10233D"
    INPUT = "#172D49"
    BLUE = "#2563EB"
    CYAN = "#22D3EE"
    TEXT = "#F1F5F9"
    MUTED = "#9FB1C8"

    def __init__(self, parent, on_success, on_cancel=None):
        self.parent = parent
        self.on_success = on_success
        self.on_cancel = on_cancel
        self.window = tk.Toplevel(parent)

        self.window.title("ClassIQ AI - Teacher Login")
        self.window.geometry("480x570")
        self.window.resizable(False, False)
        self.window.configure(bg=self.BG)
        self.window.protocol("WM_DELETE_WINDOW", self._close)
        self.window.bind("<Unmap>", self._release_grab_on_minimize)
        self.window.bind("<Map>", self._restore_grab_on_restore)

        self._center_window()

        if is_first_admin_required():
            self._build_first_admin_setup()
        else:
            self._build_login()

        self.window.grab_set()
        self.window.focus_force()

    def _build_first_admin_setup(self):
        self.window.title("ClassIQ AI - First Admin Setup")
        self.window.geometry("480x650")
        self.window.resizable(False, False)

        frame = tk.Frame(self.window, bg=self.BG)
        frame.pack(fill="both", expand=True, padx=42, pady=22)

        self._label(
            frame, "ClassIQ AI", 25, self.CYAN, True
        ).pack(pady=(5, 2))

        self._label(
            frame, "FIRST ADMIN SETUP", 17, self.TEXT, True
        ).pack(pady=(12, 5))

        self._label(
            frame,
            "Create the administrator account for this installation.",
            9, self.MUTED
        ).pack(pady=(0, 15))

        fields = {}

        for key, label in (
            ("teacher_id", "Admin ID"),
            ("full_name", "Full Name"),
            ("email", "Email Address"),
            ("password", "Create Password"),
            ("confirm", "Confirm Password"),
        ):
            self._label(frame, label, 9, self.MUTED, True).pack(
                anchor="w", pady=(7, 3)
            )
            entry = self._entry(
                frame, "*" if key in ("password", "confirm") else None
            )
            entry.pack(fill="x", ipady=9)
            fields[key] = entry

        admin_password_visible = tk.BooleanVar(value=False)

        def toggle_admin_passwords():
            mask = "" if admin_password_visible.get() else "*"
            fields["password"].configure(show=mask)
            fields["confirm"].configure(show=mask)

        tk.Checkbutton(
            frame,
            text="Show Password",
            variable=admin_password_visible,
            command=toggle_admin_passwords,
            bg=self.BG,
            fg=self.CYAN,
            activebackground=self.BG,
            activeforeground=self.CYAN,
            selectcolor=self.PANEL,
            font=("Segoe UI", 9),
            cursor="hand2"
        ).pack(anchor="w", pady=(7, 0))

        def submit():
            values = {key: entry.get().strip()
                      for key, entry in fields.items()}

            if not all(values.values()):
                messagebox.showwarning(
                    "Missing Information",
                    "Please complete all fields.",
                    parent=self.window
                )
                return

            if values["password"] != values["confirm"]:
                messagebox.showerror(
                    "Password Mismatch",
                    "Both passwords must match.",
                    parent=self.window
                )
                return

            try:
                create_first_admin(
                    values["teacher_id"],
                    values["full_name"],
                    values["email"],
                    values["password"]
                )
            except (ValueError, PermissionError) as error:
                messagebox.showerror(
                    "Admin Setup", str(error), parent=self.window
                )
                return
            except Exception:
                messagebox.showerror(
                    "Admin Setup",
                    "Admin account could not be created. Check the ID and email, then try again.",
                    parent=self.window
                )
                return

            messagebox.showinfo(
                "Setup Complete",
                "First Admin account created successfully. Please sign in.",
                parent=self.window
            )

            for widget in self.window.winfo_children():
                widget.destroy()

            self.window.title("ClassIQ AI - Teacher Login")
            self.window.geometry("480x570")
            self._center_window()
            self._build_login()

        self._button(
            frame, "CREATE ADMIN ACCOUNT", submit, True
        ).pack(fill="x", pady=22)

        self._label(
            frame, "SECURE INITIAL ADMINISTRATION", 8, self.MUTED, True
        ).pack(side="bottom", pady=(10, 0))

    def _release_grab_on_minimize(self, event=None):
        def release_if_iconified():
            try:
                if self.window.state() == "iconic":
                    self.window.grab_release()
            except tk.TclError:
                pass
        self.window.after_idle(release_if_iconified)

    def _restore_grab_on_restore(self, event=None):
        def restore_if_visible():
            try:
                if self.window.state() == "normal":
                    self.window.grab_set()
            except tk.TclError:
                pass
        self.window.after_idle(restore_if_visible)

    def _center_window(self):
        self.window.update_idletasks()
        width, height = 480, 570
        x = (self.window.winfo_screenwidth() - width) // 2
        y = (self.window.winfo_screenheight() - height) // 2
        self.window.geometry(f"{width}x{height}+{x}+{y}")

    def _label(self, parent, text, size=10, color=None, bold=False):
        return tk.Label(
            parent,
            text=text,
            bg=self.BG,
            fg=color or self.TEXT,
            font=("Segoe UI", size, "bold" if bold else "normal")
        )

    def _entry(self, parent, show=None):
        return tk.Entry(
            parent,
            font=("Segoe UI", 11),
            bg=self.INPUT,
            fg=self.TEXT,
            insertbackground=self.TEXT,
            relief="flat",
            bd=0,
            show=show
        )

    def _button(self, parent, text, command, primary=False):
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=self.BLUE if primary else self.PANEL,
            fg="white" if primary else self.CYAN,
            activebackground="#1D4ED8" if primary else "#1B3554",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=16,
            pady=10,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        )

    def _build_login(self):
        self.content = tk.Frame(self.window, bg=self.BG)
        self.content.pack(fill="both", expand=True, padx=42, pady=28)

        tk.Label(
            self.content,
            text="ClassIQ AI",
            bg=self.BG,
            fg=self.CYAN,
            font=("Segoe UI", 25, "bold")
        ).pack(pady=(12, 2))

        self._label(
            self.content,
            "INTELLIGENT CLASSROOM MANAGEMENT",
            8, self.MUTED, True
        ).pack(pady=(0, 25))

        self._label(
            self.content, "Teacher Login", 19, self.TEXT, True
        ).pack(pady=(0, 5))

        self._label(
            self.content, "Sign in to access your workspace", 9, self.MUTED
        ).pack(pady=(0, 23))

        self._label(
            self.content, "Teacher ID", 9, self.MUTED, True
        ).pack(anchor="w")

        self.teacher_id = self._entry(self.content)
        self.teacher_id.pack(fill="x", ipady=11, pady=(6, 17))

        self._label(
            self.content, "Password", 9, self.MUTED, True
        ).pack(anchor="w")

        password_frame = tk.Frame(self.content, bg=self.INPUT)
        password_frame.pack(fill="x", pady=(6, 8))

        self.password = self._entry(password_frame, show="*")
        self.password.pack(
            side="left", fill="x", expand=True, ipady=11, padx=(10, 0)
        )

        self.show_password = tk.BooleanVar(value=False)
        tk.Checkbutton(
            password_frame,
            text="Show",
            variable=self.show_password,
            command=self._toggle_password,
            bg=self.INPUT,
            fg=self.CYAN,
            selectcolor=self.INPUT,
            activebackground=self.INPUT,
            activeforeground=self.TEXT,
            font=("Segoe UI", 8)
        ).pack(side="right", padx=8)

        self._button(
            self.content, "SIGN IN", self._login, True
        ).pack(fill="x", pady=(20, 12))

        links = tk.Frame(self.content, bg=self.BG)
        links.pack(fill="x", pady=5)

        tk.Button(
            links, text="Forgot Password?",
            command=self._forgot_password,
            bg=self.BG, fg=self.CYAN,
            activebackground=self.BG, activeforeground="white",
            relief="flat", cursor="hand2",
            font=("Segoe UI", 9)
        ).pack(side="left")

        self._label(
            links, "Teacher accounts managed by Admin",
            8, self.MUTED
        ).pack(side="right")

        self._label(
            self.content,
            "SECURE TEACHER ACCESS",
            8, self.MUTED, True
        ).pack(side="bottom", pady=(25, 0))

        self.teacher_id.focus_set()
        self.window.bind("<Return>", lambda event: self._login())

    def _toggle_password(self):
        self.password.configure(
            show="" if self.show_password.get() else "*"
        )

    def _login(self):
        teacher_id = self.teacher_id.get().strip()
        password = self.password.get()

        if not teacher_id or not password:
            messagebox.showwarning(
                "Login Required",
                "Enter your Teacher ID and password.",
                parent=self.window
            )
            return

        try:
            user = authenticate_teacher(teacher_id, password)
        except Exception:
            messagebox.showerror(
                "Login Error",
                "Login could not be completed. Please try again.",
                parent=self.window
            )
            return

        if not user:
            messagebox.showerror(
                "Login Failed",
                "Invalid Teacher ID or password.",
                parent=self.window
            )
            self.password.delete(0, tk.END)
            return

        if user.get("must_change_password"):
            if not self._force_password_change(user, password):
                return
            user["must_change_password"] = False

        self.window.grab_release()
        self.window.destroy()
        self.on_success(user)

    def _force_password_change(self, user, current_password):
        dialog = tk.Toplevel(self.window)
        dialog.title("ClassIQ AI - Change Temporary Password")
        dialog.geometry("430x390")
        dialog.resizable(False, False)
        dialog.configure(bg=self.BG)
        dialog.transient(self.window)
        dialog.grab_set()

        frame = tk.Frame(dialog, bg=self.BG)
        frame.pack(fill="both", expand=True, padx=30, pady=22)

        tk.Label(
            frame,
            text="Change Your Password",
            bg=self.BG, fg=self.CYAN,
            font=("Segoe UI", 18, "bold")
        ).pack(pady=(4, 8))

        tk.Label(
            frame,
            text="Your account has a temporary password. Set a new password to continue.",
            bg=self.BG, fg=self.MUTED,
            font=("Segoe UI", 9),
            wraplength=350,
            justify="center"
        ).pack(pady=(0, 12))

        tk.Label(
            frame, text="New Password (minimum 8 characters)",
            bg=self.BG, fg=self.MUTED,
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(8, 3))
        new_password = self._entry(frame, "*")
        new_password.pack(fill="x", ipady=9)

        tk.Label(
            frame, text="Confirm New Password",
            bg=self.BG, fg=self.MUTED,
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(10, 3))
        confirm_password = self._entry(frame, "*")
        confirm_password.pack(fill="x", ipady=9)

        result = {"success": False}

        def submit():
            new_value = new_password.get()
            confirm_value = confirm_password.get()

            if not new_value or not confirm_value:
                messagebox.showwarning(
                    "Password Required",
                    "Enter and confirm your new password.",
                    parent=dialog
                )
                return

            if new_value != confirm_value:
                messagebox.showerror(
                    "Password Mismatch",
                    "Both new passwords must match.",
                    parent=dialog
                )
                return

            if new_value == current_password:
                messagebox.showwarning(
                    "Choose a New Password",
                    "Your new password must be different from the temporary password.",
                    parent=dialog
                )
                return

            try:
                change_teacher_password(
                    user["teacher_id"],
                    current_password,
                    new_value
                )
            except (ValueError, PermissionError) as error:
                messagebox.showerror(
                    "Password Change Failed", str(error), parent=dialog
                )
                return
            except Exception:
                messagebox.showerror(
                    "Password Change Failed",
                    "The password could not be updated. Please try again.",
                    parent=dialog
                )
                return

            result["success"] = True
            messagebox.showinfo(
                "Password Updated",
                "Your password has been changed successfully.",
                parent=dialog
            )
            dialog.destroy()

        self._button(
            frame, "UPDATE PASSWORD", submit, True
        ).pack(fill="x", pady=(18, 8))

        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        self.window.wait_window(dialog)
        return result["success"]

    def _forgot_password(self):
        dialog = tk.Toplevel(self.window)
        dialog.title("ClassIQ AI - Password Recovery")
        dialog.geometry("430x300")
        dialog.resizable(False, False)
        dialog.configure(bg=self.BG)
        dialog.transient(self.window)
        dialog.grab_set()

        frame = tk.Frame(dialog, bg=self.BG)
        frame.pack(fill="both", expand=True, padx=30, pady=25)

        tk.Label(
            frame,
            text="Password Recovery",
            bg=self.BG, fg=self.CYAN,
            font=("Segoe UI", 19, "bold")
        ).pack(pady=(5, 14))

        instructions = (
            "Forgot your password? Contact your ClassIQ AI Administrator "
            "and provide your Teacher ID.\n\n"
            "The Admin can open Teacher Management, select your account, "
            "and use RESET PASSWORD to generate a temporary password.\n\n"
            "After signing in with that temporary password, you will be "
            "required to create a new password.\n\n"
            "Admin account recovery must be handled by the system owner."
        )

        tk.Label(
            frame,
            text=instructions,
            bg=self.BG, fg=self.TEXT,
            font=("Segoe UI", 9),
            wraplength=350,
            justify="left"
        ).pack(fill="x", pady=(0, 18))

        self._button(
            frame, "CLOSE", dialog.destroy, True
        ).pack(fill="x")

    def _close(self):
        try:
            self.window.grab_release()
            self.window.destroy()
        except tk.TclError:
            pass

        if self.on_cancel:
            self.on_cancel()


def open_login_window(parent, on_success, on_cancel=None):
    return LoginWindow(parent, on_success, on_cancel)
