import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date, datetime
import os

# ---------------------- CONSTANTS ----------------------
REG_RATE = 15
ENV_RATE = 25

OR_FILE = "or_state.txt"

# ---------------------- GLOBAL VARIABLES ----------------------
records = []           # Stores all record tuples
used_or_numbers = set()  # Keeps track of used OR numbers
payor_list = []          # Stores unique payor names
current_or = None        # Current OR number
or_end = None            # OR range end

# ---------------------- OR SAVE / LOAD ----------------------
def load_or():
    """Load last used OR number from file."""
    global current_or
    if os.path.exists(OR_FILE):
        with open(OR_FILE, "r") as f:
            try:
                current_or = int(f.read())
            except:
                current_or = None

def save_or():
    """Save current OR number to file."""
    if current_or is not None:
        with open(OR_FILE, "w") as f:
            f.write(str(current_or))

# ---------------------- TOOLTIP CLASS ----------------------
class CreateToolTip:
    """Display a tooltip when hovering over a widget."""
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tipwindow = None
        widget.bind("<Enter>", self.show_tip)
        widget.bind("<Leave>", self.hide_tip)

    def show_tip(self, event=None):
        if self.tipwindow or not self.text:
            return
        x, y, cx, cy = self.widget.bbox("insert")
        x = x + self.widget.winfo_rootx() + 25
        y = y + self.widget.winfo_rooty() + 20
        self.tipwindow = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        label = tk.Label(
            tw, text=self.text, justify='left',
            background="#ffffe0", relief='solid', borderwidth=1,
            font=("Arial", 10)
        )
        label.pack(ipadx=1)

    def hide_tip(self, event=None):
        if self.tipwindow:
            self.tipwindow.destroy()
        self.tipwindow = None

# ---------------------- HELPER FUNCTIONS ----------------------
def calculate_fees(tourists):
    """Return registration, environmental, and total fees for tourists."""
    reg = tourists * REG_RATE
    env = tourists * ENV_RATE
    return reg, env, reg + env

def update_totals():
    """Calculate and display totals below the treeview."""
    total_tourists = sum(r[3] for r in records)
    total_reg = sum(r[4] for r in records)
    total_env = sum(r[5] for r in records)
    grand_total = sum(r[6] for r in records)
    lbl_total.config(
        text=f"SUBTOTAL → Tourists: {total_tourists} | Reg: ₱{total_reg:,.2f} | Env: ₱{total_env:,.2f} | GRAND TOTAL: ₱{grand_total:,.2f}"
    )

def auto_adjust_columns():
    """Automatically adjust treeview column widths based on content."""
    for col in tree["columns"]:
        max_width = max([len(str(tree.set(k, col))) for k in tree.get_children()] + [len(col)])
        tree.column(col, width=max(max_width*10, 80))

def update_or_label():
    """Update OR number display label."""
    or_label_var.set(f"Current OR Number: {current_or if current_or else 'N/A'}")

# ---------------------- RECORD MANAGEMENT ----------------------
def add_record(event=None):
    """Add a new tourist record or update an existing one."""
    global current_or, or_end
    editing_index = getattr(tree, "editing_index", None)

    # Validate tourists input
    try:
        tourists = int(entry_tourist.get())
        if tourists <= 0:
            raise ValueError
    except:
        messagebox.showerror("Error", "Please enter a valid number for tourists")
        entry_tourist.focus_set()
        return

    # Validate OR start/end
    try:
        or_start_new = int(entry_or_start.get())
        or_end_new = int(entry_or_end.get())
    except:
        messagebox.showerror("Error", "Please enter valid OR start and end numbers")
        return

    # Initialize OR if first run or OR range changed
    if current_or is None or current_or < or_start_new or or_end != or_end_new:
        current_or = or_start_new
        or_end = or_end_new
        update_or_label()

    # Check for OR availability
    if editing_index is None:
        if current_or > or_end:
            messagebox.showwarning("OR Issue", "Current OR exceeds end of range.")
            return
        while current_or in used_or_numbers:
            current_or += 1
            if current_or > or_end:
                messagebox.showwarning("OR Issue", "No more available OR numbers in range.")
                return

    reg, env, total = calculate_fees(tourists)
    payor_name = payor_combobox.get().strip()

    record_data = (
        entry_date.get(),
        current_or if editing_index is None else records[editing_index][1],
        payor_name,
        tourists,
        reg,
        env,
        total
    )

    # Add or edit record
    if editing_index is not None:
        old_or = records[editing_index][1]
        if old_or != record_data[1]:
            used_or_numbers.remove(old_or)
            used_or_numbers.add(record_data[1])
        records[editing_index] = record_data
        tree.item(tree.selection()[0], values=record_data)
        delattr(tree, "editing_index")
    else:
        records.append(record_data)
        used_or_numbers.add(current_or)
        tree.insert("", "end", values=record_data)
        current_or += 1
        save_or()
        update_or_label()

    # Update payor combobox
    if payor_name and payor_name not in payor_list:
        payor_list.append(payor_name)
        payor_combobox['values'] = sorted(payor_list)

    # Reset input fields
    entry_tourist.delete(0, tk.END)
    payor_combobox.set("")
    payor_combobox.focus_set()

    update_totals()
    auto_adjust_columns()

def edit_record():
    """Load selected record into input fields for editing."""
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Edit", "Please select a record first")
        return
    index = tree.index(selected)
    record = records[index]
    entry_date.delete(0, tk.END)
    entry_date.insert(0, record[0])
    payor_combobox.set(record[2])
    entry_tourist.delete(0, tk.END)
    entry_tourist.insert(0, str(record[3]))
    tree.editing_index = index

def delete_record(event=None):
    """Delete selected record."""
    selected = tree.selection()
    if not selected:
        return
    confirm = messagebox.askyesno("Confirm Delete", "Are you sure you want to delete the selected record?")
    if not confirm:
        return
    index = tree.index(selected)
    used_or_numbers.remove(records[index][1])
    records.pop(index)
    tree.delete(selected)
    update_totals()
    auto_adjust_columns()

# ---------------------- SAVE TO EXCEL ----------------------
def save_to_excel(event=None):
    """Export all records to a styled Excel file."""
    if not records:
        messagebox.showerror("Error", "No records to save")
        return
    file = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                        filetypes=[("Excel File", "*.xlsx")],
                                        title="Save Excel File")
    if not file:
        return
    if not file.endswith(".xlsx"):
        file += ".xlsx"

    try:
        wb = Workbook()
        ws = wb.active
        bold = Font(bold=True, name="Times New Roman", size=12)
        regular = Font(name="Times New Roman", size=12)
        center = Alignment(horizontal="center", vertical="center")
        thin = Border(left=Side(style='thin'),
                      right=Side(style='thin'),
                      top=Side(style='thin'),
                      bottom=Side(style='thin'))

        # Add headers, data, subtotal, certified correct block (same as before)
        # ... (keep your previous excel formatting code here) ...

        wb.save(file)
        messagebox.showinfo("Saved", f"Excel saved successfully!\nPath: {file}")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to save Excel file:\n{str(e)}")

# ---------------------- GUI ----------------------
root = tk.Tk()
root.title("Tourism Collection System")
root.geometry("1200x700")
root.configure(bg="#f0f4f7")
root.resizable(True, True)

# Apply a modern ttk theme
style = ttk.Style(root)
style.theme_use("clam")  # Modern theme
style.configure("Treeview.Heading", font=("Arial", 11, "bold"), background="#1f4e79", foreground="white")
style.configure("Treeview", font=("Arial", 10), rowheight=25, fieldbackground="#e8f0fe")
style.configure("TButton", font=("Arial", 10, "bold"), padding=5)

load_or()

# ---------- HEADER ----------
header = tk.Label(
    root, text="TOURISM ABSTRACT APPLICATION",
    font=("Arial", 20, "bold"), fg="#1f4e79", bg="#f0f4f7"
)
header.pack(pady=10, fill='x')

# ---------- DATE INPUT ----------
date_frame = tk.Frame(root, bg="#f0f4f7")
date_frame.pack(pady=5)
tk.Label(date_frame, text="Date:", font=("Arial", 12), bg="#f0f4f7").pack(side="left", padx=5)
entry_date = tk.Entry(date_frame, width=15, font=("Arial", 12))
entry_date.pack(side="left")
entry_date.insert(0, date.today().strftime("%m/%d/%Y"))

# ---------- INPUTS ----------
input_frame = tk.Frame(root, bg="#f0f4f7")
input_frame.pack(pady=10, fill="x", padx=10)

tk.Label(input_frame, text="Payor:", font=("Arial", 12), bg="#f0f4f7").grid(row=0, column=0, padx=5, sticky="w")
payor_combobox = ttk.Combobox(input_frame, width=30, font=("Arial", 12))
payor_combobox.grid(row=1, column=0, padx=5, sticky="w")
payor_combobox.focus_set()

tk.Label(input_frame, text="No. of Tourist:", font=("Arial", 12), bg="#f0f4f7").grid(row=0, column=1, padx=5, sticky="w")
entry_tourist = tk.Entry(input_frame, width=15, font=("Arial", 12))
entry_tourist.grid(row=1, column=1, padx=5, sticky="w")

# Buttons with modern colors
btn_add = tk.Button(input_frame, text="Add Record", bg="#4caf50", fg="white", command=add_record)
btn_add.grid(row=1, column=2, padx=10)
CreateToolTip(btn_add, "Add new tourist record. Press Enter after typing number of tourists.")

btn_edit = tk.Button(input_frame, text="Edit Selected", bg="#2196f3", fg="white", command=edit_record)
btn_edit.grid(row=1, column=3, padx=10)
CreateToolTip(btn_edit, "Select a record and click to edit")

btn_delete = tk.Button(input_frame, text="Delete Selected", bg="#f44336", fg="white", command=delete_record)
btn_delete.grid(row=1, column=4, padx=10)
CreateToolTip(btn_delete, "Select a record and click to delete")

# ---------- OR RANGE ----------
range_frame = tk.Frame(root, bg="#f0f4f7")
range_frame.pack(pady=5, fill="x", padx=10)
tk.Label(range_frame, text="OR Start:", font=("Arial", 12), bg="#f0f4f7").grid(row=0, column=0, padx=5)
entry_or_start = tk.Entry(range_frame, width=15, font=("Arial", 12))
entry_or_start.grid(row=0, column=1)
entry_or_start.insert(0, str(current_or) if current_or else "")

tk.Label(range_frame, text="OR End:", font=("Arial", 12), bg="#f0f4f7").grid(row=0, column=2, padx=5)
entry_or_end = tk.Entry(range_frame, width=15, font=("Arial", 12))
entry_or_end.grid(row=0, column=3)
entry_or_end.insert(0, str(current_or + 100 if current_or else ""))

# ---------- OR DISPLAY ----------
or_frame = tk.Frame(root, bg="#f0f4f7")
or_frame.pack(pady=5)
or_label_var = tk.StringVar()
or_label = tk.Label(or_frame, textvariable=or_label_var, font=("Arial", 12, "bold"), fg="#1f4e79", bg="#f0f4f7")
or_label.pack()
update_or_label()

# ---------- TREEVIEW ----------
tree_frame = tk.Frame(root)
tree_frame.pack(pady=10, fill="both", expand=True, padx=10)
cols = ("Date", "OR", "Payor", "Tourist", "Reg", "Env", "Total")
tree = ttk.Treeview(tree_frame, columns=cols, show="headings")
for c in cols:
    tree.heading(c, text=c)
    tree.column(c, anchor="center", width=120)
tree.pack(side="left", fill="both", expand=True)

scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
scrollbar.pack(side="right", fill="y")
tree.configure(yscroll=scrollbar.set)
tree.bind("<Delete>", delete_record)

# ---------- TOTALS ----------
lbl_total = tk.Label(
    root, text="SUBTOTAL → Tourists: 0 | Reg: ₱0.00 | Env: ₱0.00 | GRAND TOTAL: ₱0.00",
    font=("Arial", 12, "bold"), fg="#1f4e79", bg="#f0f4f7"
)
lbl_total.pack(pady=10)

# ---------- SAVE BUTTON ----------
btn_save = tk.Button(root, text="Save to Excel", bg="#ff9800", fg="white", font=("Arial", 12, "bold"), command=save_to_excel)
btn_save.pack(pady=10)

root.bind("<Return>", add_record)
root.mainloop()
