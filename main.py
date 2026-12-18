import tkinter as tk
import openpyxl
import os
import re
import calendar
from tkinter import messagebox, ttk
from datetime import datetime, timedelta


# Convert Duration into Minutes
def parse_duration(value, allow_legacy_number=False):
    text = str(value).strip().lower()

    pattern = r'^(?:(\d+)\s*(?:hours?|hrs?|h))?\s*(?:(\d+)\s*(?:minutes?|mins?|m))?$'

    match = re.fullmatch(pattern, text)

    if match and (match.group(1) or match.group(2)):
        hours = int(match.group(1) or 0)
        minutes = int(match.group(2) or 0)

        total_minutes = (hours * 60) + minutes

        if total_minutes > 0:
            return total_minutes

    # Old records were stored as hours
    if allow_legacy_number:
        try:
            old_hours = float(text)

            if old_hours > 0:
                return round(old_hours * 60)
        except ValueError:
            pass

    raise ValueError("Invalid Duration")


# Convert Minutes into Readable Format
def format_duration(total_minutes):
    hours, minutes = divmod(total_minutes, 60)

    result = []

    if hours > 0:
        result.append(f"{hours} hr")

    if minutes > 0:
        result.append(f"{minutes} min")

    return " ".join(result) if result else "0 min"


# Replace None (empty Excel cells) with empty text
def clean_row(row):
    return tuple("" if v is None else v for v in row[:4])


# Main Window
root = tk.Tk()
root.title("Daily Activity Tracker")
root.geometry("1000x800")

# "zoomed" works only on Windows; fall back for Linux
try:
    root.state("zoomed")
except tk.TclError:
    try:
        root.attributes("-zoomed", True)
    except tk.TclError:
        pass

root.config(bg="#f0f2f5")

# Excel File
file_name = "activities.xlsx"

if not os.path.exists(file_name):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Activities"
    sheet.append(["Date", "Activity Name", "Duration", "Description"])
    workbook.save(file_name)


# View Records Function
# Each table row uses its Excel row number as its item id (iid),
# so Update/Delete always hit the exact row, even with duplicates.
def view_records():

    for row in tree.get_children():
        tree.delete(row)

    try:
        workbook = openpyxl.load_workbook(file_name)
    except PermissionError:
        messagebox.showerror("Error", "Please close the Excel file first!")
        return

    sheet = workbook.active

    for excel_row, row in enumerate(
        sheet.iter_rows(min_row=2, values_only=True), start=2
    ):
        if all(v is None for v in row[:4]):
            continue

        tree.insert("", tk.END, iid=str(excel_row), values=clean_row(row))

    workbook.close()

    update_dashboard()


# Search Record Function
def search_record():

    search_value = activity_entry.get().strip().lower()

    if search_value == "":
        messagebox.showwarning("Warning", "Enter Activity Name to Search!")
        return

    for row in tree.get_children():
        tree.delete(row)

    try:
        workbook = openpyxl.load_workbook(file_name)
    except PermissionError:
        messagebox.showerror("Error", "Please close the Excel file first!")
        return

    sheet = workbook.active

    found = False

    for excel_row, row in enumerate(
        sheet.iter_rows(min_row=2, values_only=True), start=2
    ):
        if search_value in str(row[1]).lower():
            tree.insert("", tk.END, iid=str(excel_row), values=clean_row(row))
            found = True

    workbook.close()

    if not found:
        messagebox.showinfo("Not Found", "No Activity Found!")


# Select Record Function
def select_record(event):

    selected_item = tree.selection()

    if selected_item:
        values = tree.item(selected_item[0], "values")

        # Keep the row selected so Update / Delete can work
        clear_fields(clear_selection=False)

        # clear_fields() fills today's date; replace it with the record's date
        date_entry.delete(0, tk.END)
        date_entry.insert(0, values[0])
        activity_entry.insert(0, values[1])
        duration_entry.insert(0, values[2])
        description_entry.insert(0, values[3])


# Update Record Function
def update_record():

    selected_item = tree.selection()

    if not selected_item:
        messagebox.showwarning("Warning", "Please select a record from the table!")
        return

    date = date_entry.get().strip()
    activity = activity_entry.get().strip()
    duration = duration_entry.get().strip()
    description = description_entry.get().strip()

    if date == "" or activity == "" or duration == "":
        messagebox.showwarning("Warning", "Please fill all required fields!")
        return

    try:
        datetime.strptime(date, "%d-%m-%Y")
    except ValueError:
        messagebox.showwarning("Invalid Date", "Enter Date in DD-MM-YYYY format!")
        return

    try:
        duration = format_duration(
            parse_duration(duration, allow_legacy_number=True)
        )
    except ValueError:
        messagebox.showwarning(
            "Invalid Duration",
            "Enter Duration like 30 min or 1 hr 45 min!"
        )
        return

    excel_row = int(selected_item[0])

    try:
        workbook = openpyxl.load_workbook(file_name)
        sheet = workbook.active

        sheet.cell(excel_row, 1).value = date
        sheet.cell(excel_row, 2).value = activity
        sheet.cell(excel_row, 3).value = duration
        sheet.cell(excel_row, 4).value = description

        workbook.save(file_name)
        workbook.close()

    except PermissionError:
        messagebox.showerror("Error", "Please close the Excel file first!")
        return

    except Exception as e:
        messagebox.showerror("Error", str(e))
        return

    messagebox.showinfo("Success", "Record Updated Successfully!")
    view_records()
    clear_fields()


# Delete Record Function
def delete_record():

    selected_item = tree.selection()

    if not selected_item:
        messagebox.showwarning("Warning", "Please select a record!")
        return

    confirm = messagebox.askyesno(
        "Confirm Delete",
        "Are you sure you want to delete this record?"
    )

    if not confirm:
        return

    excel_row = int(selected_item[0])

    try:
        workbook = openpyxl.load_workbook(file_name)
        sheet = workbook.active

        sheet.delete_rows(excel_row, 1)

        workbook.save(file_name)
        workbook.close()

    except PermissionError:
        messagebox.showerror("Error", "Please close the Excel file first!")
        return

    except Exception as e:
        messagebox.showerror("Error", str(e))
        return

    messagebox.showinfo("Success", "Record Deleted Successfully!")

    view_records()
    clear_fields()


# Add Record Function
def add_record():

    date = date_entry.get().strip()
    activity = activity_entry.get().strip()
    duration = duration_entry.get().strip()
    description = description_entry.get().strip()

    if date == "" or activity == "" or duration == "":
        messagebox.showwarning("Warning", "Please fill all required fields!")
        return

    try:
        datetime.strptime(date, "%d-%m-%Y")
    except ValueError:
        messagebox.showwarning(
            "Invalid Date",
            "Enter Date in DD-MM-YYYY format!"
        )
        return

    try:
        duration = format_duration(parse_duration(duration))
    except ValueError:
        messagebox.showwarning(
            "Invalid Duration",
            "Enter Duration like 30 min or 1 hr 45 min!"
        )
        return

    try:
        workbook = openpyxl.load_workbook(file_name)
        sheet = workbook.active
        sheet.append([date, activity, duration, description])
        workbook.save(file_name)
        workbook.close()

        messagebox.showinfo("Success", "Activity Added Successfully!")
        clear_fields()
        view_records()

    except PermissionError:
        messagebox.showerror("Error", "Please close the Excel file first!")

    except Exception as e:
        messagebox.showerror("Error", str(e))


# Heading
heading_frame = tk.Frame(root, bg="#2c3e50", height=80)
heading_frame.pack(fill="x")

heading = tk.Label(
    heading_frame,
    text="DAILY ACTIVITY TRACKER",
    font=("Arial", 24, "bold"),
    bg="#2c3e50",
    fg="white"
)
heading.pack(pady=20)


# Dashboard Frame
dashboard_frame = tk.Frame(root, bg="#f0f2f5")
dashboard_frame.pack(fill="x", padx=20, pady=5)

# Dashboard Title
tk.Label(
    dashboard_frame,
    text="DASHBOARD",
    font=("Arial", 14, "bold"),
    bg="#f0f2f5",
    fg="#2c3e50"
).pack(anchor="w", pady=5)

# Cards Frame
cards_frame = tk.Frame(dashboard_frame, bg="#f0f2f5")
cards_frame.pack(fill="x")


def create_card(parent, title, color):
    card = tk.Frame(parent, bg=color, padx=15, pady=10)
    card.pack(side="left", fill="both", expand=True, padx=5)

    tk.Label(
        card,
        text=title,
        font=("Arial", 10, "bold"),
        bg=color,
        fg="white"
    ).pack()

    value_label = tk.Label(
        card,
        text="0",
        font=("Arial", 18, "bold"),
        bg=color,
        fg="white"
    )
    value_label.pack(pady=5)

    return value_label


total_activities_label = create_card(
    cards_frame, "Total Activities", "#2980b9"
)

total_hours_label = create_card(
    cards_frame, "Total Time", "#27ae60"
)

today_activities_label = create_card(
    cards_frame, "Today's Activities", "#8e44ad"
)


def update_dashboard():

    total_activities = 0
    total_minutes = 0
    today_activities = 0

    today = datetime.now().strftime("%d-%m-%Y")

    if os.path.exists(file_name):

        try:
            workbook = openpyxl.load_workbook(file_name)
        except PermissionError:
            return

        sheet = workbook.active

        for row in sheet.iter_rows(min_row=2, values_only=True):

            if not row[0]:
                continue

            total_activities += 1

            try:
                total_minutes += parse_duration(
                    row[2],
                    allow_legacy_number=True
                )
            except ValueError:
                pass

            if str(row[0]) == today:
                today_activities += 1

        workbook.close()

    total_activities_label.config(text=str(total_activities))
    total_hours_label.config(text=format_duration(total_minutes))
    today_activities_label.config(text=str(today_activities))


# Form Frame
form_frame = tk.Frame(
    root,
    bg="white",
    padx=40,
    pady=10,
    highlightbackground="#dcdde1",
    highlightthickness=1
)
form_frame.pack(pady=5)

# Date
tk.Label(form_frame, text="Date:", font=("Arial", 12),
         bg="white").grid(row=0, column=0, sticky="w", pady=10)

date_entry = tk.Entry(form_frame, font=("Arial", 12), width=35)
date_entry.grid(row=0, column=1, pady=10)

# Auto-fill today's date
date_entry.insert(0, datetime.now().strftime("%d-%m-%Y"))


# Calendar Picker
def open_calendar():

    try:
        current = datetime.strptime(date_entry.get().strip(), "%d-%m-%Y")
    except ValueError:
        current = datetime.now()

    state = {"year": current.year, "month": current.month}
    selected = (current.year, current.month, current.day)
    today = datetime.now()
    today_tuple = (today.year, today.month, today.day)

    win = tk.Toplevel(root)
    win.title("Select Date")
    win.config(bg="white", padx=10, pady=10)
    win.resizable(False, False)
    win.transient(root)
    win.geometry(
        f"+{date_button.winfo_rootx()}+{date_button.winfo_rooty() + 35}"
    )
    win.grab_set()

    header = tk.Frame(win, bg="white")
    header.pack(fill="x")

    title_label = tk.Label(
        header, font=("Arial", 12, "bold"), bg="white", fg="#2c3e50", width=16
    )

    days_frame = tk.Frame(win, bg="white")
    days_frame.pack(pady=5)

    def pick(day):
        date_entry.delete(0, tk.END)
        date_entry.insert(
            0, f"{day:02d}-{state['month']:02d}-{state['year']}"
        )
        win.destroy()

    def draw():
        for widget in days_frame.winfo_children():
            widget.destroy()

        title_label.config(
            text=f"{calendar.month_name[state['month']]} {state['year']}"
        )

        for col, name in enumerate(["Mo", "Tu", "We", "Th", "Fr", "Sa", "Su"]):
            tk.Label(
                days_frame, text=name, width=4,
                font=("Arial", 10, "bold"), bg="white", fg="#7f8c8d"
            ).grid(row=0, column=col)

        for r, week in enumerate(
            calendar.monthcalendar(state["year"], state["month"]), start=1
        ):
            for c, day in enumerate(week):
                if day == 0:
                    continue

                key = (state["year"], state["month"], day)

                if key == selected:
                    bg, fg = "#3498db", "white"
                elif key == today_tuple:
                    bg, fg = "#d6eaf8", "#2c3e50"
                else:
                    bg, fg = "white", "#2c3e50"

                tk.Button(
                    days_frame, text=str(day), width=4, bg=bg, fg=fg,
                    relief="flat", font=("Arial", 10),
                    command=lambda d=day: pick(d)
                ).grid(row=r, column=c, padx=1, pady=1)

    def change_month(step):
        month = state["month"] + step
        year = state["year"]

        if month < 1:
            month, year = 12, year - 1
        elif month > 12:
            month, year = 1, year + 1

        state["month"], state["year"] = month, year
        draw()

    tk.Button(
        header, text="<", width=3, relief="flat", bg="white",
        font=("Arial", 11, "bold"), command=lambda: change_month(-1)
    ).pack(side="left")

    title_label.pack(side="left", expand=True)

    tk.Button(
        header, text=">", width=3, relief="flat", bg="white",
        font=("Arial", 11, "bold"), command=lambda: change_month(1)
    ).pack(side="right")

    tk.Button(
        win, text="Today", bg="#27ae60", fg="white", relief="flat",
        font=("Arial", 10, "bold"),
        command=lambda: (
            date_entry.delete(0, tk.END),
            date_entry.insert(0, datetime.now().strftime("%d-%m-%Y")),
            win.destroy()
        )
    ).pack(pady=(5, 0))

    draw()


date_button = tk.Button(
    form_frame, text="Pick", width=6, bg="#2980b9", fg="white",
    font=("Arial", 10, "bold"), command=open_calendar
)
date_button.grid(row=0, column=2, padx=(8, 0))

# Activity Name
tk.Label(form_frame, text="Activity Name:", font=("Arial", 12),
         bg="white").grid(row=1, column=0, sticky="w", pady=10)

activity_entry = tk.Entry(form_frame, font=("Arial", 12), width=35)
activity_entry.grid(row=1, column=1, pady=10)

# Duration
tk.Label(form_frame, text="Duration:", font=("Arial", 12),
         bg="white").grid(row=2, column=0, sticky="w", pady=10)

duration_entry = tk.Entry(form_frame, font=("Arial", 12), width=35)
duration_entry.grid(row=2, column=1, pady=10)

# Description
tk.Label(form_frame, text="Description:", font=("Arial", 12),
         bg="white").grid(row=3, column=0, sticky="w", pady=10)

description_entry = tk.Entry(form_frame, font=("Arial", 12), width=35)
description_entry.grid(row=3, column=1, pady=10)


# Clear Form Fields
def clear_fields(clear_selection=True):
    date_entry.delete(0, tk.END)
    date_entry.insert(0, datetime.now().strftime("%d-%m-%Y"))
    activity_entry.delete(0, tk.END)
    duration_entry.delete(0, tk.END)
    description_entry.delete(0, tk.END)

    if clear_selection:
        for item in tree.selection():
            tree.selection_remove(item)


# Button Hover Effect
def on_enter(event):
    event.widget.config(bg="#1abc9c")


def on_leave(event, original_color):
    event.widget.config(bg=original_color)


# Summary: total time per day or per week (Monday to Sunday)
def build_summary(mode):
    """Return [(period_start_date, [activity_count, total_minutes]), ...]
    sorted newest first. mode is "Daily" or "Weekly"."""

    totals = {}

    workbook = openpyxl.load_workbook(file_name)
    sheet = workbook.active

    for row in sheet.iter_rows(min_row=2, values_only=True):

        if not row[0]:
            continue

        try:
            day = datetime.strptime(str(row[0]).strip(), "%d-%m-%Y").date()
        except ValueError:
            continue

        try:
            minutes = parse_duration(row[2], allow_legacy_number=True)
        except ValueError:
            minutes = 0

        start = day if mode == "Daily" else day - timedelta(days=day.weekday())

        entry = totals.setdefault(start, [0, 0])
        entry[0] += 1
        entry[1] += minutes

    workbook.close()

    return sorted(totals.items(), reverse=True)


def show_summary():

    win = tk.Toplevel(root)
    win.title("Time Summary")
    win.geometry("560x480")
    win.config(bg="#f0f2f5")
    win.transient(root)

    top = tk.Frame(win, bg="#f0f2f5")
    top.pack(fill="x", padx=15, pady=10)

    tk.Label(
        top, text="Summary by:", font=("Arial", 12, "bold"),
        bg="#f0f2f5", fg="#2c3e50"
    ).pack(side="left")

    mode_box = ttk.Combobox(
        top, values=["Daily", "Weekly"], state="readonly",
        font=("Arial", 11), width=10
    )
    mode_box.current(0)
    mode_box.pack(side="left", padx=10)

    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=15)

    summary_tree = ttk.Treeview(
        frame, columns=("Period", "Activities", "Total Time"),
        show="headings"
    )

    for col, width in (("Period", 220), ("Activities", 100), ("Total Time", 140)):
        summary_tree.heading(col, text=col)
        summary_tree.column(col, width=width, anchor="center")

    scroll = ttk.Scrollbar(frame, orient="vertical", command=summary_tree.yview)
    summary_tree.configure(yscrollcommand=scroll.set)

    summary_tree.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")

    grand_label = tk.Label(
        win, font=("Arial", 12, "bold"), bg="#f0f2f5", fg="#2c3e50"
    )
    grand_label.pack(pady=10)

    def refresh(event=None):

        for item in summary_tree.get_children():
            summary_tree.delete(item)

        mode = mode_box.get()

        try:
            data = build_summary(mode)
        except PermissionError:
            messagebox.showerror("Error", "Please close the Excel file first!")
            return

        grand_count = 0
        grand_minutes = 0

        for start, (count, minutes) in data:

            if mode == "Daily":
                period = start.strftime("%d-%m-%Y (%a)")
            else:
                end = start + timedelta(days=6)
                period = (
                    f"{start.strftime('%d-%m-%Y')} to {end.strftime('%d-%m-%Y')}"
                )

            summary_tree.insert(
                "", tk.END,
                values=(period, count, format_duration(minutes))
            )

            grand_count += count
            grand_minutes += minutes

        grand_label.config(
            text=f"Total: {grand_count} activities, "
                 f"{format_duration(grand_minutes)}"
        )

    mode_box.bind("<<ComboboxSelected>>", refresh)
    refresh()


# Button Frame
button_frame = tk.Frame(root, bg="#f0f2f5")
button_frame.pack(pady=5)


def make_button(text, color, command, row, column):
    button = tk.Button(
        button_frame,
        text=text,
        width=15,
        bg=color,
        fg="white",
        font=("Arial", 11, "bold"),
        command=command
    )
    button.grid(row=row, column=column, padx=5, pady=5)
    button.bind("<Enter>", on_enter)
    button.bind("<Leave>", lambda event: on_leave(event, color))
    return button


make_button("Add Record", "#27ae60", add_record, 0, 0)
make_button("View Records", "#2980b9", view_records, 0, 1)
make_button("Search Record", "#8e44ad", search_record, 0, 2)
make_button("Update Record", "#e67e22", update_record, 1, 0)
make_button("Delete Record", "#e74c3c", delete_record, 1, 1)
make_button("Clear Fields", "#34495e", clear_fields, 1, 2)
make_button("Summary", "#16a085", show_summary, 2, 1)


# Records Table
table_frame = tk.Frame(root)
table_frame.pack(pady=10, padx=20, fill="both", expand=True)

columns = ("Date", "Activity", "Duration", "Description")


# Table Style
style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Treeview",
    background="white",
    foreground="#2c3e50",
    rowheight=30,
    fieldbackground="white",
    font=("Arial", 11)
)

style.configure(
    "Treeview.Heading",
    background="#2c3e50",
    foreground="white",
    font=("Arial", 11, "bold"),
    padding=8
)

style.map(
    "Treeview",
    background=[("selected", "#3498db")],
    foreground=[("selected", "white")]
)


tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings",
    height=6
)

tree.configure(selectmode="browse")

# Table Headings
for col in columns:
    tree.heading(col, text=col)
    tree.column(col, width=190, minwidth=120)

# Vertical Scrollbar
vertical_scrollbar = ttk.Scrollbar(
    table_frame,
    orient="vertical",
    command=tree.yview
)

# Horizontal Scrollbar
horizontal_scrollbar = ttk.Scrollbar(
    table_frame,
    orient="horizontal",
    command=tree.xview
)

tree.configure(
    yscrollcommand=vertical_scrollbar.set,
    xscrollcommand=horizontal_scrollbar.set
)

tree.grid(row=0, column=0, sticky="nsew")
vertical_scrollbar.grid(row=0, column=1, sticky="ns")
horizontal_scrollbar.grid(row=1, column=0, sticky="ew")

table_frame.grid_rowconfigure(0, weight=1)
table_frame.grid_columnconfigure(0, weight=1)

tree.bind("<<TreeviewSelect>>", select_record)


# Load existing records when the app starts
view_records()

root.mainloop()