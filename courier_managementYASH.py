import os
import tkinter as tk
from tkinter import ttk, messagebox

from openpyxl import Workbook, load_workbook

FILE_NAME = "courier_records.xlsx"
HEADERS = ["Tracking ID", "Sender", "Receiver", "Status"]
STATUS_OPTIONS = ["Booked", "In Transit", "Out for Delivery", "Delivered", "Returned"]


# ----------------------------------------------------------------------
# Excel helper functions
# ----------------------------------------------------------------------
def init_excel():
    """Create the Excel file with headers if it does not exist."""
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Couriers"
        ws.append(HEADERS)
        wb.save(FILE_NAME)


def read_records():
    """Return all records as a list of tuples (header row skipped)."""
    wb = load_workbook(FILE_NAME)
    ws = wb.active
    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            records.append(tuple("" if c is None else str(c) for c in row[:4]))
    wb.close()
    return records


def append_record(record):
    wb = load_workbook(FILE_NAME)
    ws = wb.active
    ws.append(list(record))
    wb.save(FILE_NAME)
    wb.close()


def update_record(tracking_id, new_values):
    """Update the row that matches tracking_id. Returns True if found."""
    wb = load_workbook(FILE_NAME)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if str(row[0].value) == tracking_id:
            for cell, value in zip(row, new_values):
                cell.value = value
            wb.save(FILE_NAME)
            wb.close()
            return True
    wb.close()
    return False


def delete_record(tracking_id):
    """Delete the row that matches tracking_id. Returns True if found."""
    wb = load_workbook(FILE_NAME)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if str(row[0].value) == tracking_id:
            ws.delete_rows(row[0].row)
            wb.save(FILE_NAME)
            wb.close()
            return True
    wb.close()
    return False


# ----------------------------------------------------------------------
# GUI application
# ----------------------------------------------------------------------
class CourierApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Courier Management System")
        self.root.geometry("820x560")
        self.root.resizable(False, False)

        self.tracking_var = tk.StringVar()
        self.sender_var = tk.StringVar()
        self.receiver_var = tk.StringVar()
        self.status_var = tk.StringVar()
        self.search_var = tk.StringVar()

        self.build_form()
        self.build_buttons()
        self.build_search()
        self.build_table()
        self.load_table()

    # ---------------- UI construction ----------------
    def build_form(self):
        frame = tk.LabelFrame(self.root, text="Courier Details", padx=10, pady=10)
        frame.pack(fill="x", padx=15, pady=(15, 5))

        tk.Label(frame, text="Tracking ID:").grid(row=0, column=0, padx=5, pady=6, sticky="w")
        self.tracking_entry = tk.Entry(frame, textvariable=self.tracking_var, width=28)
        self.tracking_entry.grid(row=0, column=1, padx=5, pady=6)

        tk.Label(frame, text="Sender:").grid(row=0, column=2, padx=5, pady=6, sticky="w")
        tk.Entry(frame, textvariable=self.sender_var, width=28).grid(row=0, column=3, padx=5, pady=6)

        tk.Label(frame, text="Receiver:").grid(row=1, column=0, padx=5, pady=6, sticky="w")
        tk.Entry(frame, textvariable=self.receiver_var, width=28).grid(row=1, column=1, padx=5, pady=6)

        tk.Label(frame, text="Status:").grid(row=1, column=2, padx=5, pady=6, sticky="w")
        ttk.Combobox(frame, textvariable=self.status_var, values=STATUS_OPTIONS,
                     width=25, state="readonly").grid(row=1, column=3, padx=5, pady=6)

    def build_buttons(self):
        frame = tk.Frame(self.root)
        frame.pack(fill="x", padx=15, pady=5)

        buttons = [
            ("Add Record", self.add_record),
            ("Update Record", self.update_selected),
            ("Delete Record", self.delete_selected),
            ("Clear Fields", self.clear_fields),
        ]
        for text, command in buttons:
            tk.Button(frame, text=text, width=16, command=command).pack(side="left", padx=6)

    def build_search(self):
        frame = tk.LabelFrame(self.root, text="Search", padx=10, pady=8)
        frame.pack(fill="x", padx=15, pady=5)

        tk.Label(frame, text="Search (ID / Sender / Receiver / Status):").pack(side="left", padx=5)
        tk.Entry(frame, textvariable=self.search_var, width=28).pack(side="left", padx=5)
        tk.Button(frame, text="Search", width=10, command=self.search_record).pack(side="left", padx=5)
        tk.Button(frame, text="Show All", width=10, command=self.load_table).pack(side="left", padx=5)

    def build_table(self):
        frame = tk.Frame(self.root)
        frame.pack(fill="both", expand=True, padx=15, pady=(5, 15))

        self.tree = ttk.Treeview(frame, columns=HEADERS, show="headings", height=10)
        for col in HEADERS:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=180, anchor="center")

        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.tree.bind("<<TreeviewSelect>>", self.on_select)

    # ---------------- Helpers ----------------
    def get_form_values(self):
        return (
            self.tracking_var.get().strip(),
            self.sender_var.get().strip(),
            self.receiver_var.get().strip(),
            self.status_var.get().strip(),
        )

    def validate(self, values):
        if not all(values):
            messagebox.showwarning("Missing Data", "Please fill in all fields.")
            return False
        return True

    def fill_table(self, records):
        self.tree.delete(*self.tree.get_children())
        for record in records:
            self.tree.insert("", "end", values=record)

    def safe_excel(self, action):
        """Run an Excel action and catch the 'file is open in Excel' error."""
        try:
            return action()
        except PermissionError:
            messagebox.showerror(
                "File Error",
                f"Cannot access '{FILE_NAME}'.\nClose it in Excel and try again.",
            )
            return None

    # ---------------- Operations ----------------
    def load_table(self):
        records = self.safe_excel(read_records)
        if records is not None:
            self.fill_table(records)
            self.search_var.set("")

    def add_record(self):
        values = self.get_form_values()
        if not self.validate(values):
            return

        records = self.safe_excel(read_records)
        if records is None:
            return
        if any(r[0] == values[0] for r in records):
            messagebox.showerror("Duplicate", "This Tracking ID already exists.")
            return

        if self.safe_excel(lambda: append_record(values)) is None and not os.path.exists(FILE_NAME):
            return
        self.load_table()
        self.clear_fields()
        messagebox.showinfo("Success", "Record added successfully.")

    def search_record(self):
        keyword = self.search_var.get().strip().lower()
        if not keyword:
            messagebox.showwarning("Search", "Enter something to search.")
            return

        records = self.safe_excel(read_records)
        if records is None:
            return
        results = [r for r in records if any(keyword in field.lower() for field in r)]
        self.fill_table(results)
        if not results:
            messagebox.showinfo("Search", "No matching records found.")

    def update_selected(self):
        if not self.tree.selection():
            messagebox.showwarning("Update", "Select a record from the table first.")
            return

        original_id = self.tree.item(self.tree.selection()[0])["values"][0]
        original_id = str(original_id)
        values = self.get_form_values()
        if not self.validate(values):
            return

        records = self.safe_excel(read_records)
        if records is None:
            return
        # Prevent changing the ID to one that belongs to another record
        if values[0] != original_id and any(r[0] == values[0] for r in records):
            messagebox.showerror("Duplicate", "That Tracking ID already exists.")
            return

        updated = self.safe_excel(lambda: update_record(original_id, values))
        if updated:
            self.load_table()
            self.clear_fields()
            messagebox.showinfo("Success", "Record updated successfully.")
        elif updated is False:
            messagebox.showerror("Error", "Record not found in Excel file.")

    def delete_selected(self):
        if not self.tree.selection():
            messagebox.showwarning("Delete", "Select a record from the table first.")
            return

        tracking_id = str(self.tree.item(self.tree.selection()[0])["values"][0])
        if not messagebox.askyesno("Confirm Delete", f"Delete record '{tracking_id}'?"):
            return

        deleted = self.safe_excel(lambda: delete_record(tracking_id))
        if deleted:
            self.load_table()
            self.clear_fields()
            messagebox.showinfo("Success", "Record deleted successfully.")
        elif deleted is False:
            messagebox.showerror("Error", "Record not found in Excel file.")

    def clear_fields(self):
        self.tracking_var.set("")
        self.sender_var.set("")
        self.receiver_var.set("")
        self.status_var.set("")
        self.tree.selection_remove(self.tree.selection())
        self.tracking_entry.focus()

    def on_select(self, _event):
        selected = self.tree.selection()
        if not selected:
            return
        tracking, sender, receiver, status = self.tree.item(selected[0])["values"]
        self.tracking_var.set(tracking)
        self.sender_var.set(sender)
        self.receiver_var.set(receiver)
        self.status_var.set(status)


if __name__ == "__main__":
    init_excel()
    root = tk.Tk()
    CourierApp(root)
    root.mainloop()
