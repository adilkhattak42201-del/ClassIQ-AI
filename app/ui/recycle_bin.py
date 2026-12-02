"""Recycle Bin window for restoring archived student records."""
import sys
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox

PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from recycle_bin import (
    get_recycle_bin_items,
    restore_recycle_bin_item,
    permanently_delete_recycle_bin_entry,
)


def open_recycle_bin(parent=None):
    """Open a window to review, restore, or permanently remove archived entries."""
    standalone = parent is None
    root = tk.Tk() if standalone else parent

    if standalone:
        root.withdraw()

    window = tk.Toplevel(root)
    window.title("ClassIQ AI - Recycle Bin")
    window.geometry("900x520")
    window.minsize(720, 420)
    window.configure(bg="#F4F7FB")

    if parent is not None:
        window.transient(parent)

    header = tk.Frame(window, bg="#17365D", padx=22, pady=16)
    header.pack(fill="x")

    tk.Label(
        header,
        text="Recycle Bin",
        font=("Segoe UI", 18, "bold"),
        bg="#17365D",
        fg="white",
    ).pack(anchor="w")

    tk.Label(
        header,
        text="Archived student and academic records can be restored or permanently removed.",
        font=("Segoe UI", 10),
        bg="#17365D",
        fg="#E2EAF5",
    ).pack(anchor="w", pady=(4, 0))

    content = tk.Frame(window, bg="#F4F7FB", padx=18, pady=16)
    content.pack(fill="both", expand=True)

    columns = ("record_type", "student_id", "student_name", "deleted_at", "record_count")
    tree = ttk.Treeview(
        content,
        columns=columns,
        show="headings",
        selectmode="browse",
    )

    headings = {
        "record_type": "Record Type",
        "student_id": "Student ID",
        "student_name": "Student / Record",
        "deleted_at": "Deleted At",
        "record_count": "Archived Rows",
    }
    widths = {
        "record_type": 130,
        "student_id": 120,
        "student_name": 210,
        "deleted_at": 200,
        "record_count": 110,
    }

    for column in columns:
        tree.heading(column, text=headings[column])
        tree.column(
            column,
            width=widths[column],
            anchor="center" if column != "student_name" else "w",
            stretch=column == "student_name",
        )

    scroll = ttk.Scrollbar(content, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    tree.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")

    status = tk.Label(
        window,
        text="Ready",
        font=("Segoe UI", 9),
        bg="#F4F7FB",
        fg="#526176",
        anchor="w",
        padx=20,
    )
    status.pack(fill="x", pady=(0, 6))

    archive_by_item = {}
    record_info_by_item = {}

    def refresh_items():
        tree.delete(*tree.get_children())
        archive_by_item.clear()
        record_info_by_item.clear()

        try:
            items = get_recycle_bin_items()

            for index, item in enumerate(items):
                iid = f"recycle_{index}"
                archive_by_item[iid] = item["archive_id"]
                record_info_by_item[iid] = {
                    "record_type": str(item.get("record_type") or "student"),
                    "record_label": str(item.get("record_label") or "Student"),
                }
                tree.insert(
                    "",
                    "end",
                    iid=iid,
                    values=(
                        item.get("record_label", item.get("record_type", "Student")),
                        item.get("student_id", ""),
                        item.get("student_name", ""),
                        str(item.get("deleted_at", "")),
                        item.get("record_count", 0),
                    ),
                )

            status.config(text=f"Recycle Bin entries: {len(items)}")

        except Exception as error:
            status.config(text="Could not load the Recycle Bin.")
            messagebox.showerror(
                "Recycle Bin Error",
                str(error),
                parent=window,
            )

    def get_selected_archive():
        selection = tree.selection()
        if not selection:
            messagebox.showwarning(
                "No Record Selected",
                "Please select an archived record first.",
                parent=window,
            )
            return None
        return archive_by_item.get(selection[0])

    def restore_selected():
        archive_id = get_selected_archive()
        if not archive_id:
            return

        selected = tree.selection()
        selected_info = record_info_by_item.get(selected[0], {}) if selected else {}
        record_type = str(selected_info.get("record_type") or "student").lower()
        record_label = str(selected_info.get("record_label") or "Student").strip()

        if record_type == "student":
            confirmation = (
                "Restore this student and all archived related records?"
            )
        else:
            confirmation = (
                f"Restore this {record_label.lower()} record to its original worksheet?"
            )

        if not messagebox.askyesno(
            "Confirm Restore",
            confirmation,
            parent=window,
        ):
            return

        success, message = restore_recycle_bin_item(archive_id)

        if success:
            messagebox.showinfo("Restore Completed", message, parent=window)
            refresh_items()
        else:
            messagebox.showerror("Restore Failed", message, parent=window)

    def permanently_delete_selected():
        archive_id = get_selected_archive()
        if not archive_id:
            return

        selected = tree.selection()
        selected_info = record_info_by_item.get(selected[0], {}) if selected else {}
        record_type = str(selected_info.get("record_type") or "student").lower()
        record_label = str(selected_info.get("record_label") or "record").strip()

        if record_type == "student":
            confirmation = (
                "Permanently delete this student's archive and archived face files?\n\n"
                "This action cannot be undone."
            )
        else:
            confirmation = (
                f"Permanently delete this archived {record_label.lower()} record?\n\n"
                "This action cannot be undone."
            )

        if not messagebox.askyesno(
            "Permanent Deletion",
            confirmation,
            icon="warning",
            parent=window,
        ):
            return

        success, message = permanently_delete_recycle_bin_entry(archive_id)

        if success:
            messagebox.showinfo(
                "Permanent Deletion",
                message,
                parent=window,
            )
            refresh_items()
        else:
            messagebox.showerror(
                "Deletion Failed",
                message,
                parent=window,
            )

    buttons = tk.Frame(window, bg="#F4F7FB", padx=18, pady=12)
    buttons.pack(fill="x")

    tk.Button(
        buttons,
        text="Restore Selected",
        command=restore_selected,
        bg="#15803D",
        fg="white",
        activebackground="#166534",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=16,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold"),
    ).pack(side="left")

    tk.Button(
        buttons,
        text="Permanently Delete",
        command=permanently_delete_selected,
        bg="#B42318",
        fg="white",
        activebackground="#912018",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=16,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold"),
    ).pack(side="left", padx=(8, 0))

    tk.Button(
        buttons,
        text="Refresh",
        command=refresh_items,
        bg="#526176",
        fg="white",
        activebackground="#39475A",
        activeforeground="white",
        relief="flat",
        bd=0,
        padx=16,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10, "bold"),
    ).pack(side="left", padx=(8, 0))

    def close_window():
        window.destroy()
        if standalone:
            root.destroy()

    tk.Button(
        buttons,
        text="Close",
        command=close_window,
        bg="#E1E7EF",
        fg="#263445",
        activebackground="#CBD5E1",
        relief="flat",
        bd=0,
        padx=16,
        pady=8,
        cursor="hand2",
        font=("Segoe UI", 10),
    ).pack(side="right")

    window.protocol("WM_DELETE_WINDOW", close_window)
    refresh_items()
    return window


if __name__ == "__main__":
    open_recycle_bin()
