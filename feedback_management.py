
import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook, load_workbook
import os

FILE_NAME = "feedback_data.xlsx"

def create_excel():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Feedback"
        ws.append(["ID", "Name", "Department", "Feedback", "Rating"])
        wb.save(FILE_NAME)

def submit_feedback():
    name = name_entry.get().strip()
    dept = dept_entry.get().strip()
    feedback = feedback_entry.get().strip()
    rate = rating.get()

    if not name or not dept or not feedback or not rate:
        messagebox.showwarning("Warning", "Fill all fields!")
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active
    new_id = max([row[0] for row in ws.iter_rows(
        min_row=2, values_only=True) if row[0] is not None] + [0]) + 1
    ws.append([new_id, name, dept, feedback, rate])
    wb.save(FILE_NAME)

    messagebox.showinfo("Success", "Feedback Saved!")
    clear_fields()
    view_feedback()

def clear_fields():
    name_entry.delete(0, tk.END)
    dept_entry.delete(0, tk.END)
    feedback_entry.delete(0, tk.END)
    rating.set("")
    id_entry.delete(0, tk.END)

def view_feedback():
    for item in table.get_children():
        table.delete(item)

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            table.insert("", tk.END, values=row)

def search_feedback():
    search_id = id_entry.get().strip()

    if not search_id:
        messagebox.showwarning("Warning", "Enter Feedback ID!")
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0]) == search_id:
            name_entry.delete(0, tk.END)
            name_entry.insert(0, row[1])
            dept_entry.delete(0, tk.END)
            dept_entry.insert(0, row[2])
            feedback_entry.delete(0, tk.END)
            feedback_entry.insert(0, row[3])
            rating.set(str(row[4]))
            messagebox.showinfo("Found", "Feedback Found!")
            return

    messagebox.showerror("Error", "Feedback Not Found!")

def update_feedback():
    search_id = id_entry.get().strip()

    if not search_id:
        messagebox.showwarning("Warning", "Enter Feedback ID!")
        return

    name = name_entry.get().strip()
    dept = dept_entry.get().strip()
    feedback = feedback_entry.get().strip()
    rate = rating.get()

    if not name or not dept or not feedback or not rate:
        messagebox.showwarning("Warning", "Fill all fields!")
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in ws.iter_rows(min_row=2):
        if str(row[0].value) == search_id:
            row[1].value = name
            row[2].value = dept
            row[3].value = feedback
            row[4].value = rate
            wb.save(FILE_NAME)
            messagebox.showinfo("Success", "Feedback Updated!")
            view_feedback()
            return

    messagebox.showerror("Error", "Feedback Not Found!")

def delete_feedback():
    search_id = id_entry.get().strip()

    if not search_id:
        messagebox.showwarning("Warning", "Enter Feedback ID!")
        return

    if not messagebox.askyesno("Confirm", "Delete this feedback?"):
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 1).value) == search_id:
            ws.delete_rows(row, 1)
            wb.save(FILE_NAME)
            messagebox.showinfo("Success", "Feedback Deleted!")
            clear_fields()
            view_feedback()
            return

    messagebox.showerror("Error", "Feedback Not Found!")

def select_record(event):
    selected = table.selection()
    if selected:
        values = table.item(selected[0], "values")
        clear_fields()
        id_entry.insert(0, values[0])
        name_entry.insert(0, values[1])
        dept_entry.insert(0, values[2])
        feedback_entry.insert(0, values[3])
        rating.set(values[4])

root = tk.Tk()
root.title("Feedback Management System")
root.geometry("1100x750")
root.configure(bg="#dceeff")

tk.Label(root, text="FEEDBACK MANAGEMENT SYSTEM",
         font=("Arial", 22, "bold"),
         bg="#dceeff", fg="#154360").pack(pady=15)

form = tk.Frame(root, bg="white", padx=25, pady=15)
form.pack(pady=10)

tk.Label(form, text="Feedback ID:", bg="white").grid(row=0, column=0, padx=10, pady=8)
id_entry = tk.Entry(form, width=30)
id_entry.grid(row=0, column=1)

tk.Label(form, text="Name:", bg="white").grid(row=1, column=0, padx=10, pady=8)
name_entry = tk.Entry(form, width=30)
name_entry.grid(row=1, column=1)

tk.Label(form, text="Department:", bg="white").grid(row=2, column=0, padx=10, pady=8)
dept_entry = tk.Entry(form, width=30)
dept_entry.grid(row=2, column=1)

tk.Label(form, text="Feedback:", bg="white").grid(row=3, column=0, padx=10, pady=8)
feedback_entry = tk.Entry(form, width=30)
feedback_entry.grid(row=3, column=1)

tk.Label(form, text="Rating:", bg="white").grid(row=4, column=0, padx=10, pady=8)
rating = ttk.Combobox(form, values=["1", "2", "3", "4", "5"],
                      width=27, state="readonly")
rating.grid(row=4, column=1)

buttons = tk.Frame(form, bg="white")
buttons.grid(row=5, column=0, columnspan=2, pady=12)

tk.Button(buttons, text="Submit", bg="#154360", fg="white",
          command=submit_feedback).grid(row=0, column=0, padx=5)

tk.Button(buttons, text="Search", bg="#2874a6", fg="white",
          command=search_feedback).grid(row=0, column=1, padx=5)

tk.Button(buttons, text="Update", bg="#218838", fg="white",
          command=update_feedback).grid(row=0, column=2, padx=5)

tk.Button(buttons, text="Delete", bg="#c0392b", fg="white",
          command=delete_feedback).grid(row=0, column=3, padx=5)

tk.Button(buttons, text="Clear", command=clear_fields).grid(
    row=0, column=4, padx=5)

tk.Label(root, text="All Feedback Records",
         font=("Arial", 16, "bold"),
         bg="#eaf2f8", fg="#154360").pack(pady=10)

columns = ("ID", "Name", "Department", "Feedback", "Rating")
table = ttk.Treeview(root, columns=columns, show="headings", height=12)

for col in columns:
    table.heading(col, text=col)
    table.column(col, width=190, anchor="center")

table.pack(padx=20, pady=10, fill="both", expand=True)
table.bind("<<TreeviewSelect>>", select_record)

tk.Button(root, text="View Feedback", bg="#2874a6",
          fg="white", command=view_feedback).pack(pady=10)

create_excel()
view_feedback()
root.mainloop()

