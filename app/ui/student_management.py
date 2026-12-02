import sys
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox


PROJECT_ROOT = Path(__file__).resolve().parents[2]

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import student_manager
import student_records
from app.security.teacher_access import is_admin, filter_students_for_user
from app.ui.login_window import open_login_window


APP_TITLE = "ClassIQ AI - Student Management"


def open_student_management(parent=None, current_user=None):

    standalone = parent is None

    if standalone:
        root = tk.Tk()
        root.withdraw()

        if current_user is None:
            authenticated = {}

            login = open_login_window(
                root,
                on_success=lambda user: authenticated.update(user=user),
                on_cancel=lambda: authenticated.update(cancelled=True)
            )

            root.wait_window(login.window)

            if not authenticated.get("user"):
                root.destroy()
                return None

            current_user = authenticated["user"]
    else:
        root = parent

    window = tk.Toplevel(root)

    window.title(APP_TITLE)
    window.geometry("1200x760")
    window.minsize(800, 550)
    window.configure(bg="#F4F7FB")

    # Start with the window maximized so bottom navigation is visible.
    try:
        window.state("zoomed")
    except tk.TclError:
        pass


    # =========================
    # HEADER
    # =========================

    header = tk.Frame(
        window,
        bg="#172033",
        height=80
    )
    header.pack(fill="x")
    header.pack_propagate(False)

    tk.Label(
        header,
        text="Student Management",
        bg="#172033",
        fg="white",
        font=("Segoe UI", 22, "bold")
    ).pack(
        side="left",
        padx=30
    )

    tk.Label(
        header,
        text="ClassIQ AI",
        bg="#172033",
        fg="#4DA3FF",
        font=("Segoe UI", 11, "bold")
    ).pack(
        side="right",
        padx=30
    )

    # =========================
    # SCROLLABLE MAIN AREA
    # =========================

    page_area = tk.Frame(window, bg="#F4F7FB")
    page_area.pack(fill="both", expand=True)

    page_canvas = tk.Canvas(
        page_area,
        bg="#F4F7FB",
        highlightthickness=0
    )
    page_scrollbar = ttk.Scrollbar(
        page_area,
        orient="vertical",
        command=page_canvas.yview
    )
    page_canvas.configure(yscrollcommand=page_scrollbar.set)

    page_scrollbar.pack(side="right", fill="y")
    page_canvas.pack(side="left", fill="both", expand=True)

    scrollable_frame = tk.Frame(page_canvas, bg="#F4F7FB")
    page_window = page_canvas.create_window(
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
            page_window, width=event.width
        )
    )

    wheel_remainder = 0.0

    def _on_page_mousewheel(event):
        nonlocal wheel_remainder

        try:
            if event.widget.winfo_toplevel() != page_canvas.winfo_toplevel():
                return

            # Use the actual pointer position, not the widget that received
            # the event, to decide whether a table or the page should scroll.
            px, py = event.widget.winfo_pointerxy()
            hovered = event.widget.winfo_containing(px, py)
            target = None
            widget = hovered

            while widget is not None:
                if isinstance(widget, ttk.Treeview):
                    target = widget
                    break
                if widget == page_canvas:
                    break
                widget = getattr(widget, "master", None)

            if getattr(event, "num", None) == 4:
                units = -8
            elif getattr(event, "num", None) == 5:
                units = 8
            else:
                delta = getattr(event, "delta", 0)
                if not delta:
                    return "break"
                wheel_remainder += (-delta / 120.0) * 8
                units = int(wheel_remainder)
                wheel_remainder -= units
                if units == 0:
                    return "break"

            (target if target is not None else page_canvas).yview_scroll(
                units, "units"
            )
            return "break"
        except (tk.TclError, AttributeError):
            return

    page_canvas.bind_all("<MouseWheel>", _on_page_mousewheel, add="+")
    page_canvas.bind_all("<Button-4>", _on_page_mousewheel, add="+")
    page_canvas.bind_all("<Button-5>", _on_page_mousewheel, add="+")

    # =========================
    # MAIN
    # =========================

    main = tk.Frame(
        scrollable_frame,
        bg="#F4F7FB"
    )
    main.pack(
        fill="both",
        expand=True,
        padx=25,
        pady=(20, 15)
    )

    # =========================
    # ADD STUDENT CARD
    # =========================

    add_card = tk.Frame(
        main,
        bg="white",
        highlightthickness=1,
        highlightbackground="#D9DEE7"
    )
    add_card.pack(
        fill="x",
        pady=(0, 18)
    )

    if not is_admin(current_user):
        add_card.pack_forget()

    tk.Label(
        add_card,
        text="Add New Student",
        bg="white",
        fg="#172033",
        font=("Segoe UI", 15, "bold")
    ).grid(
        row=0,
        column=0,
        columnspan=4,
        sticky="w",
        padx=20,
        pady=(15, 12)
    )

    # =========================
    # VARIABLES
    # =========================

    student_id_var = tk.StringVar()
    name_var = tk.StringVar()
    father_var = tk.StringVar()
    course_var = tk.StringVar()
    batch_var = tk.StringVar()
    section_var = tk.StringVar()
    subjects_var = tk.StringVar()

    # =========================
    # FIELD CREATOR
    # =========================

    def create_field(row, column, label_text, variable):

        tk.Label(
            add_card,
            text=label_text,
            bg="white",
            fg="#344054",
            font=("Segoe UI", 9, "bold")
        ).grid(
            row=row,
            column=column,
            sticky="w",
            padx=(20, 8),
            pady=7
        )

        entry = ttk.Entry(
            add_card,
            textvariable=variable,
            width=28,
            font=("Segoe UI", 10)
        )

        entry.grid(
            row=row,
            column=column + 1,
            sticky="ew",
            padx=(0, 20),
            pady=7,
            ipady=5
        )

        return entry

    student_id_entry = create_field(
        1,
        0,
        "Student ID",
        student_id_var
    )

    name_entry = create_field(
        1,
        2,
        "Name",
        name_var
    )

    father_entry = create_field(
        2,
        0,
        "Father / Guardian",
        father_var
    )

    course_entry = create_field(
        2,
        2,
        "Course",
        course_var
    )

    batch_entry = create_field(
        3,
        0,
        "Batch",
        batch_var
    )

    section_entry = create_field(
        3,
        2,
        "Section",
        section_var
    )

    tk.Label(
        add_card,
        text="Subjects (comma-separated)",
        bg="white",
        fg="#344054",
        font=("Segoe UI", 9, "bold")
    ).grid(row=4, column=0, sticky="w", padx=(20, 8), pady=7)

    subjects_entry = ttk.Entry(
        add_card, textvariable=subjects_var, font=("Segoe UI", 10)
    )
    subjects_entry.grid(
        row=4, column=1, columnspan=3,
        sticky="ew", padx=(0, 20), pady=7, ipady=5
    )

    for column in range(4):
        add_card.grid_columnconfigure(
            column,
            weight=1
        )

    # =========================
    # CLEAR FORM
    # =========================

    def clear_form():

        student_id_var.set("")
        name_var.set("")
        father_var.set("")
        course_var.set("")
        batch_var.set("")
        section_var.set("")
        subjects_var.set("")

        student_id_entry.focus_set()

    # =========================
    # ADD STUDENT
    # =========================

    def add_new_student():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return


        student_id = student_id_var.get().strip()
        name = name_var.get().strip()
        father = father_var.get().strip()
        course = course_var.get().strip()
        batch = batch_var.get().strip()
        section = section_var.get().strip()
        subjects = subjects_var.get().strip()

        if not student_id:
            messagebox.showwarning(
                "Missing Information",
                "Please enter Student ID.",
                parent=window
            )
            student_id_entry.focus_set()
            return

        if not name:
            messagebox.showwarning(
                "Missing Information",
                "Please enter student name.",
                parent=window
            )
            name_entry.focus_set()
            return

        if not father:
            messagebox.showwarning(
                "Missing Information",
                "Please enter Father / Guardian name.",
                parent=window
            )
            father_entry.focus_set()
            return

        if not course:
            messagebox.showwarning(
                "Missing Information",
                "Please enter course.",
                parent=window
            )
            course_entry.focus_set()
            return

        if not batch:
            messagebox.showwarning(
                "Missing Information",
                "Please enter batch.",
                parent=window
            )
            batch_entry.focus_set()
            return

        if not section:
            messagebox.showwarning(
                "Missing Information",
                "Please enter section.",
                parent=window
            )
            section_entry.focus_set()
            return

        try:

            result = student_manager.add_student(
                student_id,
                name,
                father,
                course,
                batch,
                section,
                subjects=subjects
            )

            if isinstance(result, tuple):

                success = result[0]

                if success:

                    messagebox.showinfo(
                        "Student Added",
                        f"Student {student_id} added successfully.",
                        parent=window
                    )

                    clear_form()
                    load_data()

                else:

                    messagebox.showerror(
                        "Could Not Add Student",
                        str(result[1]),
                        parent=window
                    )

            elif result is True:

                messagebox.showinfo(
                    "Student Added",
                    f"Student {student_id} added successfully.",
                    parent=window
                )

                clear_form()
                load_data()

            else:

                messagebox.showerror(
                    "Could Not Add Student",
                    "Student could not be added.",
                    parent=window
                )

        except Exception as error:

            messagebox.showerror(
                "Student Management Error",
                f"Could not add student.\n\n{error}",
                parent=window
            )

    # =========================
    # UPDATE / DELETE STUDENT
    # =========================

    def update_selected_student():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return


        student_id = student_id_var.get().strip()
        name = name_var.get().strip()
        father = father_var.get().strip()
        course = course_var.get().strip()
        batch = batch_var.get().strip()
        section = section_var.get().strip()
        subjects = subjects_var.get().strip()

        if not student_id:
            messagebox.showwarning(
                "No Student Selected",
                "Please select a student from the table first.",
                parent=window
            )
            return

        if not name or not father or not course or not batch or not section:
            messagebox.showwarning(
                "Missing Information",
                "Please complete all student fields before saving.",
                parent=window
            )
            return

        try:
            success, message = student_records.update_student(
                student_id,
                name,
                father,
                course,
                batch,
                section,
                subjects=subjects
            )

            if success:
                messagebox.showinfo(
                    "Student Updated",
                    message,
                    parent=window
                )
                load_data()
            else:
                messagebox.showerror(
                    "Update Failed",
                    message,
                    parent=window
                )

        except Exception as error:
            messagebox.showerror(
                "Update Error",
                f"Could not update student.\n\n{error}",
                parent=window
            )

    def delete_selected_student():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return


        student_id = student_id_var.get().strip()

        if not student_id:
            messagebox.showwarning(
                "No Student Selected",
                "Please select a student from the table first.",
                parent=window
            )
            return

        student_name = name_var.get().strip()

        confirm = messagebox.askyesno(
            "Move Student to Recycle Bin",
            f"Move student {student_id} - {student_name} to the Recycle Bin?\n\n"
            "The student and related attendance, marks, leave, monthly report "
            "and performance records will be archived so they can be restored.",
            parent=window
        )

        if not confirm:
            return

        try:
            success, message = student_records.delete_student(student_id)

            if success:
                messagebox.showinfo(
                    "Student Moved to Recycle Bin",
                    message,
                    parent=window
                )
                clear_form()
                load_data()
            else:
                messagebox.showerror(
                    "Delete Failed",
                    message,
                    parent=window
                )

        except Exception as error:
            messagebox.showerror(
                "Delete Error",
                f"Could not delete student.\n\n{error}",
                parent=window
            )

    # =========================
    # FORM BUTTONS
    # =========================

    tk.Button(
        add_card,
        text="Add Student",
        command=add_new_student,
        bg="#2878D4",
        fg="white",
        activebackground="#1E63B5",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=25,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).grid(
        row=5,
        column=0,
        padx=20,
        pady=(12, 18),
        sticky="w"
    )

    tk.Button(
        add_card,
        text="Clear",
        command=clear_form,
        bg="#667085",
        fg="white",
        activebackground="#475467",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=25,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).grid(
        row=5,
        column=1,
        padx=5,
        pady=(12, 18),
        sticky="w"
    )

    tk.Button(
        add_card,
        text="Update Student",
        command=update_selected_student,
        bg="#16A34A",
        fg="white",
        activebackground="#15803D",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=22,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).grid(
        row=5,
        column=2,
        padx=5,
        pady=(12, 18),
        sticky="w"
    )

    tk.Button(
        add_card,
        text="Delete Student",
        command=delete_selected_student,
        bg="#DC2626",
        fg="white",
        activebackground="#B91C1C",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=22,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).grid(
        row=5,
        column=3,
        padx=5,
        pady=(12, 18),
        sticky="w"
    )

    # =========================
    # SEARCH
    # =========================

    controls = tk.Frame(
        main,
        bg="#F4F7FB"
    )
    controls.pack(
        fill="x",
        pady=(0, 12)
    )

    tk.Label(
        controls,
        text="Search Student:",
        bg="#F4F7FB",
        fg="#172033",
        font=("Segoe UI", 10, "bold")
    ).pack(
        side="left"
    )

    search_var = tk.StringVar()

    search_style = ttk.Style(controls)
    search_style.configure(
        "StudentSearch.TEntry",
        fieldbackground="#FFFFFF",
        foreground="#172033"
    )

    search_entry = ttk.Entry(
        controls,
        textvariable=search_var,
        width=32,
        font=("Segoe UI", 10),
        style="StudentSearch.TEntry"
    )

    search_entry.pack(
        side="left",
        padx=10,
        ipady=6
    )

    # =========================
    # TABLE
    # =========================

    table_frame = tk.Frame(
        main,
        bg="white",
        highlightthickness=1,
        highlightbackground="#D9DEE7"
    )
    table_frame.pack(
        fill="both",
        expand=True,
        pady=(0, 8)
    )
    columns = (
        "Student_ID",
        "Name",
        "Father_Guardian",
        "Course",
        "Subjects",
        "Batch",
        "Section",
        "Joining_Date",
        "Face_Registered",
        "Active"
    )

    tree = ttk.Treeview(
        table_frame,
        columns=columns,
        show="headings"
    )

    headings = {
        "Student_ID": "Student ID",
        "Name": "Name",
        "Father_Guardian": "Father / Guardian",
        "Course": "Course",
        "Subjects": "Subjects",
        "Batch": "Batch",
        "Section": "Section",
        "Joining_Date": "Joining Date",
        "Face_Registered": "Face Registered",
        "Active": "Active"
    }

    widths = {
        "Student_ID": 90,
        "Name": 140,
        "Father_Guardian": 150,
        "Course": 150,
        "Subjects": 200,
        "Batch": 90,
        "Section": 70,
        "Joining_Date": 105,
        "Face_Registered": 110,
        "Active": 70
    }

    for column in columns:

        tree.heading(
            column,
            text=headings[column]
        )

        tree.column(
            column,
            width=widths[column],
            anchor="center"
        )

    scrollbar_y = ttk.Scrollbar(
        table_frame,
        orient="vertical",
        command=tree.yview
    )

    scrollbar_x = ttk.Scrollbar(
        table_frame,
        orient="horizontal",
        command=tree.xview
    )

    tree.configure(
        yscrollcommand=scrollbar_y.set,
        xscrollcommand=scrollbar_x.set
    )

    tree.pack(
        side="left",
        fill="both",
        expand=True
    )
    scrollbar_y.pack(
        side="right",
        fill="y"
    )

    scrollbar_x.pack(
        side="bottom",
        fill="x"
    )

    # =========================
    # TABLE ROW SELECTION
    # =========================

    def select_student(event=None):

        selected = tree.selection()

        if not selected:
            return

        values = tree.item(selected[0], "values")

        if not values:
            return

        student_id_var.set(values[0])
        name_var.set(values[1])
        father_var.set(values[2])
        course_var.set(values[3])
        subjects_var.set(values[4])
        batch_var.set(values[5])
        section_var.set(values[6])

    tree.bind("<<TreeviewSelect>>", select_student)

    def clear_selection_on_empty_click(event=None):
        if event is None:
            return

        if not tree.identify_row(event.y):
            selected_items = tree.selection()

            if selected_items:
                tree.selection_remove(selected_items)

            clear_form()

    tree.bind("<Button-1>", clear_selection_on_empty_click, add="+")

    # =========================
    # STATUS
    # =========================

    status_label = tk.Label(
        main,
        text="Loading students...",
        bg="#F4F7FB",
        fg="#667085",
        font=("Segoe UI", 10)
    )

    status_label.pack(
        anchor="w",
        pady=(8, 0)
    )

    # =========================
    # LOAD DATA
    # =========================

    def load_data():

        for item in tree.get_children():
            tree.delete(item)

        try:

            students = student_manager.load_students()

            if students is None:

                status_label.config(
                    text="No student data found."
                )

                return

            selected_year = student_manager.get_selected_academic_year()
            students = students[
                students["Academic_Year"].astype(str).str.strip()
                == str(selected_year)
            ]

            students = filter_students_for_user(students, current_user)

            search_text = (
                search_var.get()
                .strip()
                .lower()
            )

            displayed = 0

            for _, student in students.iterrows():

                values = (
                    student.get("Student_ID", ""),
                    student.get("Name", ""),
                    student.get("Father_Guardian", ""),
                    student.get("Course", ""),
                    student.get("Subjects", ""),
                    student.get("Batch", ""),
                    student.get("Section", ""),
                    student.get("Joining_Date", ""),
                    student.get("Face_Registered", ""),
                    student.get("Active", "")
                )

                if search_text:

                    searchable = " ".join(
                        str(value).lower()
                        for value in values
                    )

                    if search_text not in searchable:
                        continue

                tree.insert(
                    "",
                    "end",
                    values=values
                )

                displayed += 1

            status_label.config(
                text=f"Showing {displayed} student(s)"
            )

        except Exception as error:

            status_label.config(
                text="Unable to load student data."
            )

            messagebox.showerror(
                "Student Management Error",
                f"Could not load student data.\n\n{error}",
                parent=window
            )

    def refresh_students():
        load_data()

    def search_students(*args):
        load_data()

    # =========================
    # BOTTOM BUTTONS
    # =========================

    button_frame = tk.Frame(
        window,
        bg="#F4F7FB"
    )

    button_frame.pack(
        side="bottom",
        fill="x",
        pady=(12, 0)
    )

    tk.Button(
        button_frame,
        text="Refresh Students",
        command=refresh_students,
        bg="#2878D4",
        fg="white",
        activebackground="#1E63B5",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=20,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(
        side="left"
    )

    def open_promotion_dialog():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return

        selected_student_id = student_id_var.get().strip()
        if not selected_student_id:
            messagebox.showwarning(
                "No Student Selected",
                "Student Promotion se pehle table se student select karo.",
                parent=window
            )
            return
        try:
            from app.ui.student_promotion import open_student_promotion
            open_student_promotion(
                window, selected_student_id, on_success=load_data
            )
        except Exception as error:
            messagebox.showerror(
                "Promotion Error",
                f"Could not open Student Promotion.\\n\\n{error}",
                parent=window
            )

    def open_student_360():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return

        try:
            from app.ui.student_profile import open_student_profile
            profile_window = open_student_profile(window)
            if profile_window is not None:
                profile_window.deiconify()
                profile_window.lift()
                profile_window.focus_force()
        except Exception as error:
            messagebox.showerror(
                "Student 360 Error",
                f"Could not open Student 360.\\n\\n{error}",
                parent=window
            )

    tk.Button(
        button_frame,
        text="Open Student 360",
        command=open_student_360,
        bg="#0F766E",
        fg="white",
        activebackground="#115E59",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=20,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    def open_promotion_history_viewer():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return

        try:
            from app.ui.student_promotion import open_promotion_history
            open_promotion_history(window)
        except Exception as error:
            messagebox.showerror(
                "Promotion History Error",
                f"Could not open Promotion History.\\n\\n{error}",
                parent=window
            )

    tk.Button(
        button_frame,
        text="Promotion History",
        command=open_promotion_history_viewer,
        bg="#6D4BC3",
        fg="white",
        activebackground="#5637A5",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=18,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    def open_academic_sessions_viewer():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return

        try:
            from app.ui.academic_sessions import open_academic_sessions
            open_academic_sessions(window)
        except Exception as error:
            messagebox.showerror(
                "Academic Sessions Error",
                f"Could not open Academic Session Management.\\n\\n{error}",
                parent=window
            )

    tk.Button(
        button_frame,
        text="Academic Sessions",
        command=open_academic_sessions_viewer,
        bg="#0F766E",
        fg="white",
        activebackground="#115E59",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=18,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    def open_recycle_bin_viewer():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return

        """Open the Recycle Bin without replacing the Student Management window."""
        try:
            from app.ui.recycle_bin import open_recycle_bin

            recycle_window = open_recycle_bin(window)
            if recycle_window is not None:
                recycle_window.deiconify()
                recycle_window.lift()
                recycle_window.focus_force()
        except Exception as error:
            messagebox.showerror(
                "Recycle Bin Error",
                f"Could not open the Recycle Bin.\\n\\n{error}",
                parent=window
            )

    def open_academic_calendar_viewer():
        if not is_admin(current_user):
            messagebox.showwarning(
                "Admin Access Required",
                "This action is available to Admin only.",
                parent=window
            )
            return

        try:
            from app.ui.academic_calendar import open_academic_calendar
            calendar_window = open_academic_calendar(window)
            if calendar_window is not None:
                calendar_window.deiconify()
                calendar_window.lift()
                calendar_window.focus_force()
        except Exception as error:
            messagebox.showerror(
                "Academic Calendar Error",
                f"Could not open Academic Calendar & Holidays.\\n\\n{error}",
                parent=window
            )

    tk.Button(
        button_frame,
        text="Recycle Bin",
        command=open_recycle_bin_viewer,
        bg="#7C3AED",
        fg="white",
        activebackground="#6D28D9",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=12,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    tk.Button(
        button_frame,
        text="Calendar & Holidays",
        command=open_academic_calendar_viewer,
        bg="#2878D4",
        fg="white",
        activebackground="#1E63B5",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=12,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    def _return_to_dashboard():
        try:
            window.destroy()
        except Exception:
            pass

        if parent is not None:
            try:
                parent.deiconify()
                parent.lift()
                parent.focus_force()
            except Exception:
                pass
        elif standalone:
            try:
                root.destroy()
            except Exception:
                pass

    def _save_and_return():
        # Student add/update/delete operations already save directly to Excel.
        _return_to_dashboard()

    def _cancel_and_return():
        # No pending changes are kept in this window.
        _return_to_dashboard()

    def _show_close_options():
        dialog = tk.Toplevel(window)
        dialog.title("Close Student Management")
        dialog.geometry("390x190")
        dialog.resizable(False, False)
        dialog.transient(window)
        dialog.grab_set()

        tk.Label(
            dialog,
            text="What would you like to do?",
            bg="white",
            fg="#172554",
            font=("Segoe UI", 13, "bold")
        ).pack(
            pady=(22, 8)
        )

        tk.Label(
            dialog,
            text="Choose an option before returning to Dashboard.",
            bg="white",
            fg="#667085",
            font=("Segoe UI", 9)
        ).pack(
            pady=(0, 18)
        )

        action_frame = tk.Frame(dialog, bg="white")
        action_frame.pack()

        tk.Button(
            action_frame,
            text="Save",
            command=lambda: (
                dialog.destroy(),
                _save_and_return()
            ),
            bg="#16A34A",
            fg="white",
            activebackground="#15803D",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=22,
            pady=8,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(
            side="left",
            padx=5
        )

        tk.Button(
            action_frame,
            text="Cancel",
            command=lambda: (
                dialog.destroy(),
                _cancel_and_return()
            ),
            bg="#DC2626",
            fg="white",
            activebackground="#B91C1C",
            activeforeground="white",
            relief="flat",
            bd=0,
            padx=22,
            pady=8,
            cursor="hand2",
            font=("Segoe UI", 10, "bold")
        ).pack(
            side="left",
            padx=5
        )

        dialog.protocol(
            "WM_DELETE_WINDOW",
            dialog.destroy
        )

    def back_to_dashboard():
        _show_close_options()

    tk.Button(
        button_frame,
        text="Back to Dashboard",
        command=back_to_dashboard,
        bg="#2563EB",
        fg="white",
        activebackground="#1D4ED8",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=20,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(
        side="left",
        padx=(0, 10)
    )

    tk.Button(
        button_frame,
        text="Close",
        command=_show_close_options,
        bg="#667085",
        fg="white",
        activebackground="#475467",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=20,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(
        side="right"
    )

    search_var.trace_add(
        "write",
        search_students
    )

    load_data()

    # Start cursor in Student ID field
    student_id_entry.focus_set()

    window.protocol(
        "WM_DELETE_WINDOW",
        _show_close_options
    )

    if standalone:
        root.mainloop()

    return window


if __name__ == "__main__":
    open_student_management()










