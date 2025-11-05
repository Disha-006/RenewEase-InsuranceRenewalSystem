import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from datetime import datetime

def read_excel(file_path):
    try:
        df = pd.read_excel(file_path)
        df.columns = [col.strip() for col in df.columns]

        required_columns = ["Policy Number", "Product Name", "Policy Expiry Date", "Insured Name", "Insured Telephone 3"]
        available = [col for col in required_columns if col in df.columns]

        if len(available) < len(required_columns):
            missing = set(required_columns) - set(available)
            messagebox.showwarning("Missing Columns", f"Missing columns: {', '.join(missing)}")

        df = df[available].copy()
        df["Policy Expiry Date"] = pd.to_datetime(df["Policy Expiry Date"], errors='coerce').dt.strftime("%d-%b-%Y")
        df.dropna(subset=["Policy Expiry Date"], inplace=True)
        return df
    except Exception as e:
        messagebox.showerror("Error", f"Error reading Excel file:\n{e}")
        return pd.DataFrame()

def upload_excel():
    file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
    if not file_path:
        return

    global df_policies
    df_policies = read_excel(file_path)

    if df_policies.empty:
        messagebox.showwarning("No Data Found", "No valid records found in this file.")
        return

    show_todays_policies()

def show_todays_policies():
    for row in tree.get_children():
        tree.delete(row)

    today_str = datetime.today().strftime("%d-%b-%Y")
    filtered = df_policies[df_policies["Policy Expiry Date"] == today_str]

    if filtered.empty:
        messagebox.showinfo("Today's Renewals", "No policies expiring today.")
    else:
        for _, row in filtered.iterrows():
            tree.insert("", "end", values=tuple(row[col] for col in tree["columns"]))

def view_all_policies():
    if df_policies.empty:
        messagebox.showinfo("No Data", "Please upload a valid Excel file first.")
        return

    top = tk.Toplevel(root)
    top.title("All Policies - Sorted by Expiry Date")
    top.geometry("900x400")

    cols = tree["columns"]
    view_tree = ttk.Treeview(top, columns=cols, show="headings")
    for col in cols:
        view_tree.heading(col, text=col)
        view_tree.column(col, width=170)
    view_tree.pack(fill=tk.BOTH, expand=True)

    sorted_df = df_policies.sort_values("Policy Expiry Date")
    for _, row in sorted_df.iterrows():
        view_tree.insert("", "end", values=tuple(row[col] for col in cols))

root = tk.Tk()
root.title("Insurance Renewal Tracker (Excel Version)")
root.geometry("900x500")
root.configure(bg="#f0f9f6")

tk.Label(root, text="Insurance Renewal Tracker", font=("Arial", 18, "bold"), bg="#f0f9f6", fg="#00796b").pack(pady=10)

columns = ["Policy Number", "Product Name", "Policy Expiry Date", "Insured Name", "Insured Telephone 3"]
tree = ttk.Treeview(root, columns=columns, show="headings", height=10)
for col in columns:
    tree.heading(col, text=col)
    tree.column(col, width=170)
tree.pack(fill=tk.BOTH, padx=10, pady=10)

btn_frame = tk.Frame(root, bg="#f0f9f6")
btn_frame.pack(pady=10)

tk.Button(btn_frame, text="Upload Excel", command=upload_excel, bg="#00796b", fg="white", font=("Arial", 12, "bold")).grid(row=0, column=0, padx=10)
tk.Button(btn_frame, text="View All Policies", command=view_all_policies, bg="#004d40", fg="white", font=("Arial", 12, "bold")).grid(row=0, column=1, padx=10)
tk.Button(btn_frame, text="Exit", command=root.quit, bg="#b71c1c", fg="white", font=("Arial", 12, "bold")).grid(row=0, column=2, padx=10)

root.mainloop()