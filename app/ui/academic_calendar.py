import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import date, datetime

from tkcalendar import DateEntry
from holiday_manager import add_holiday, remove_holiday, get_holidays


def _display_date(value):
    """Convert a stored Excel date into YYYY-MM-DD for display."""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")

    text = str(value or "").strip()

    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue

    return text


def open_academic_calendar(parent=None):
    """Open the Academic Calendar and Holiday Manager window."""
    window = tk.Toplevel(parent) if parent is not None else tk.Tk()
    window.title("ClassIQ AI - Academic Calendar & Holidays")
    window.geometry("900x600")
    window.minsize(760, 480)
    window.configure(bg="#F4F7FB")

    style = ttk.Style(window)
    style.configure(
        "Calendar.Treeview",
        rowheight=30,
        font=("Segoe UI", 10)
    )
    style.configure(
        "Calendar.Treeview.Heading",
        font=("Segoe UI", 10, "bold")
    )

    header = tk.Frame(window, bg="#17365D", padx=22, pady=18)
    header.pack(fill="x")

    header_top = tk.Frame(header, bg="#17365D")
    header_top.pack(fill="x")

    tk.Label(
        header_top,
        text="Academic Calendar & Holiday Manager",
        font=("Segoe UI", 17, "bold"),
        bg="#17365D",
        fg="white"
    ).pack(side="left", anchor="w")

    minimize_button = tk.Button(
        header_top,
        text="MINIMIZE",
        command=window.iconify,
        font=("Segoe UI", 9, "bold"),
        bg="#244A73",
        fg="white",
        activebackground="#315B87",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=10,
        pady=5,
        cursor="hand2"
    )
    minimize_button.pack(side="right", padx=(12, 0))

    tk.Label(
        header,
        text="Manage holidays while preserving the existing academic calendar.",
        font=("Segoe UI", 10),
        bg="#17365D",
        fg="#E2EAF5"
    ).pack(anchor="w", pady=(5, 0))
    content = tk.Frame(window, bg="#F4F7FB", padx=20, pady=18)
    content.pack(fill="both", expand=True)

    form = tk.LabelFrame(
        content,
        text=" Add a Holiday ",
        font=("Segoe UI", 10, "bold"),
        bg="#F4F7FB",
        fg="#263445",
        padx=12,
        pady=12
    )
    form.pack(fill="x", pady=(0, 16))

    tk.Label(
        form,
        text="Holiday Date",
        font=("Segoe UI", 10),
        bg="#F4F7FB"
    ).grid(row=0, column=0, sticky="w", padx=(0, 10), pady=(0, 5))

    date_picker = DateEntry(
        form,
        width=16,
        date_pattern="yyyy-mm-dd"
    )
    date_picker.grid(row=1, column=0, sticky="w", padx=(0, 18))

    tk.Label(
        form,
        text="Holiday Name",
        font=("Segoe UI", 10),
        bg="#F4F7FB"
    ).grid(row=0, column=1, sticky="w", padx=(0, 10), pady=(0, 5))

    name_entry = ttk.Entry(form, width=38)
    name_entry.grid(row=1, column=1, sticky="ew", padx=(0, 18))

    form.columnconfigure(1, weight=1)

    table_frame = tk.LabelFrame(
        content,
        text=" Existing Holidays ",
        font=("Segoe UI", 10, "bold"),
        bg="#F4F7FB",
        fg="#263445",
        padx=10,
        pady=10
    )
    table_frame.pack(fill="both", expand=True)

    # Search and date filters affect display only; stored holidays remain unchanged.
    filter_frame = tk.Frame(table_frame, bg="#F4F7FB")
    filter_frame.pack(fill="x", pady=(0, 10))

    tk.Label(filter_frame, text="Search:", bg="#F4F7FB").pack(
        side="left", padx=(0, 5)
    )
    search_var = tk.StringVar()
    search_entry = ttk.Entry(filter_frame, textvariable=search_var, width=24)
    search_entry.pack(side="left", padx=(0, 10))

    tk.Label(filter_frame, text="Month:", bg="#F4F7FB").pack(
        side="left", padx=(0, 5)
    )
    month_var = tk.StringVar(value="All")
    month_filter = ttk.Combobox(
        filter_frame,
        textvariable=month_var,
        state="readonly",
        width=12,
        values=[
            "All", "January", "February", "March", "April", "May", "June",
            "July", "August", "September", "October", "November", "December"
        ]
    )
    month_filter.pack(side="left", padx=(0, 10))

    tk.Label(filter_frame, text="Year:", bg="#F4F7FB").pack(
        side="left", padx=(0, 5)
    )
    year_var = tk.StringVar(value="All")
    year_filter = ttk.Combobox(
        filter_frame, textvariable=year_var, state="readonly",
        width=8, values=["All"]
    )
    year_filter.pack(side="left", padx=(0, 10))

    columns = ("date", "name")
    tree = ttk.Treeview(
        table_frame,
        columns=columns,
        show="headings",
        style="Calendar.Treeview",
        selectmode="browse"
    )
    tree.heading("date", text="Holiday Date")
    tree.heading("name", text="Holiday Name")
    tree.column("date", width=170, anchor="center", stretch=False)
    tree.column("name", width=500, anchor="w", stretch=False)

    vertical_scrollbar = ttk.Scrollbar(
        table_frame, orient="vertical", command=tree.yview
    )
    horizontal_scrollbar = ttk.Scrollbar(
        table_frame, orient="horizontal", command=tree.xview
    )
    tree.configure(
        yscrollcommand=vertical_scrollbar.set,
        xscrollcommand=horizontal_scrollbar.set
    )

    tree.pack(side="left", fill="both", expand=True)
    vertical_scrollbar.pack(side="right", fill="y")
    horizontal_scrollbar.pack(side="bottom", fill="x")

    status_label = tk.Label(
        content,
        text="Ready",
        font=("Segoe UI", 9),
        bg="#F4F7FB",
        fg="#526176",
        anchor="w"
    )
    status_label.pack(fill="x", pady=(8, 0))

    all_holidays = []

    def apply_holiday_filters(*_):
        """Render matching holidays without modifying stored records."""
        tree.delete(*tree.get_children())
        query = search_var.get().strip().casefold()
        selected_month = month_var.get()
        selected_year = year_var.get()
        month_number = (
            month_filter.current() if selected_month != "All" else 0
        )

        shown = 0
        for holiday in all_holidays:
            holiday_date = _display_date(holiday.get("date"))
            holiday_name = str(holiday.get("name") or "")
            searchable = f"{holiday_date} {holiday_name}".casefold()

            if query and query not in searchable:
                continue

            try:
                parsed_date = datetime.strptime(holiday_date, "%Y-%m-%d")
            except ValueError:
                # Unparseable dates remain searchable, but cannot match date filters.
                if selected_month != "All" or selected_year != "All":
                    continue
            else:
                if selected_month != "All" and parsed_date.month != month_number:
                    continue
                if selected_year != "All" and parsed_date.strftime("%Y") != selected_year:
                    continue

            tree.insert("", "end", values=(holiday_date, holiday_name))
            shown += 1

        status_label.config(
            text=f"Showing {shown} of {len(all_holidays)} holiday(s)"
        )

    def reset_holiday_filters():
        search_var.set("")
        month_var.set("All")
        year_var.set("All")
        apply_holiday_filters()

    def refresh_holidays():
        """Reload all holidays, then apply display-only filters."""
        nonlocal all_holidays
        try:
            all_holidays = list(get_holidays() or [])
            years = sorted({
                _display_date(item.get("date"))[:4]
                for item in all_holidays
                if len(_display_date(item.get("date"))) >= 4
                and _display_date(item.get("date"))[:4].isdigit()
            })
            year_filter.configure(values=["All"] + years)
            if year_var.get() not in (["All"] + years):
                year_var.set("All")
            apply_holiday_filters()

        except Exception as error:
            tree.delete(*tree.get_children())
            status_label.config(text="Unable to load the holiday list.")
            messagebox.showerror(
                "Calendar Error",
                f"Could not load the holiday list.\n\n{error}",
                parent=window
            )

    def save_holiday():
        """Validate the form and save one holiday."""
        holiday_date = date_picker.get_date().strftime("%Y-%m-%d")
        holiday_name = name_entry.get().strip()

        if not holiday_name:
            messagebox.showwarning(
                "Holiday Name Required",
                "Please enter a holiday name.",
                parent=window
            )
            name_entry.focus_set()
            return

        if len(holiday_name) > 100:
            messagebox.showwarning(
                "Holiday Name Too Long",
                "Holiday name must be 100 characters or fewer.",
                parent=window
            )
            return

        if not messagebox.askyesno(
            "Confirm Holiday",
            f"Add this holiday?\n\nDate: {holiday_date}\nName: {holiday_name}",
            parent=window
        ):
            return

        success, message = add_holiday(holiday_date, holiday_name)

        if success:
            refresh_holidays()
            name_entry.delete(0, tk.END)
            status_label.config(text="Holiday added successfully.")
            messagebox.showinfo(
                "Holiday Added",
                message,
                parent=window
            )
        else:
            messagebox.showerror(
                "Could Not Add Holiday",
                message,
                parent=window
            )

    def delete_selected_holiday():
        """Remove the selected holiday after confirmation."""
        selected = tree.selection()

        if not selected:
            messagebox.showwarning(
                "No Holiday Selected",
                "Please select a holiday from the table first.",
                parent=window
            )
            return

        values = tree.item(selected[0], "values")
        holiday_date = str(values[0])
        holiday_name = str(values[1])

        if not messagebox.askyesno(
            "Confirm Removal",
            f"Remove this holiday?\n\nDate: {holiday_date}\nName: {holiday_name}",
            parent=window
        ):
            return

        success, message = remove_holiday(holiday_date)

        if success:
            refresh_holidays()
            status_label.config(text="Holiday removed successfully.")
            messagebox.showinfo(
                "Holiday Removed",
                message,
                parent=window
            )
        else:
            messagebox.showerror(
                "Could Not Remove Holiday",
                message,
                parent=window
            )

    buttons = tk.Frame(content, bg="#F4F7FB")
    buttons.pack(fill="x", pady=(12, 0))

    tk.Button(
        buttons,
        text="Add Holiday",
        command=save_holiday,
        bg="#2878D4",
        fg="white",
        activebackground="#1E63B5",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=18,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left")

    tk.Button(
        buttons,
        text="Remove Selected",
        command=delete_selected_holiday,
        bg="#B42318",
        fg="white",
        activebackground="#912018",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=18,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    tk.Button(
        buttons,
        text="Refresh List",
        command=refresh_holidays,
        bg="#526176",
        fg="white",
        activebackground="#39475A",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=18,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    tk.Button(
        buttons,
        text="Reset Filters",
        command=reset_holiday_filters,
        bg="#64748B",
        fg="white",
        activebackground="#475569",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=14,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="left", padx=(10, 0))

    tk.Button(
        buttons,
        text="Close",
        command=window.destroy,
        bg="#E1E7EF",
        fg="#263445",
        activebackground="#CBD5E1",
        relief="flat",
        bd=0,
        padx=18,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold")
    ).pack(side="right")

    refresh_holidays()

    if parent is not None:
        window.transient(parent)

    return window


if __name__ == "__main__":
    calendar_window = open_academic_calendar()
    calendar_window.mainloop()
