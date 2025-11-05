import tkinter as tk
from tkinter import messagebox, filedialog, ttk
from PIL import Image, ImageTk
import mysql.connector
import pandas as pd
from datetime import datetime, timedelta

# ---------------- DATABASE CONNECTION ----------------
def connect_db():
    try:
        conn = mysql.connector.connect(
            host="localhost",
            user="root",
            password="disha06",
            database="insurance"
        )
        return conn
    except mysql.connector.Error as err:
        messagebox.showerror("Database Error", f"Error: {err}")
        return None


# ---------------- LOGIN FUNCTION ----------------
def login_user():
    username = login_username_entry.get()
    password = login_password_entry.get()

    conn = connect_db()
    if conn is None:
        return

    cursor = conn.cursor()
    cursor.execute("SELECT * FROM users WHERE username=%s AND password=%s", (username, password))
    row = cursor.fetchone()

    if row:
        messagebox.showinfo("Success", "Login Successful!")
        login_frame.pack_forget()
        show_excel_dashboard()
    else:
        messagebox.showerror("Error", "Invalid Username or Password")
    conn.close()


# ---------------- REGISTRATION FUNCTION ----------------
def register_user():
    fullname = fullname_entry.get()
    email = email_entry.get()
    username = reg_username_entry.get()
    password = reg_password_entry.get()
    phone = phone_entry.get()

    if not (fullname and email and username and password and phone):
        messagebox.showerror("Error", "All fields are required!")
        return

    conn = connect_db()
    if conn is None:
        return

    cursor = conn.cursor()
    try:
        cursor.execute("""
            INSERT INTO users (fullname, email, username, password, phone)
            VALUES (%s, %s, %s, %s, %s)
        """, (fullname, email, username, password, phone))
        conn.commit()
        messagebox.showinfo("Success", "Registration Successful!")
        show_login_page()
    except mysql.connector.IntegrityError:
        messagebox.showerror("Error", "Email or Username already registered!")
    finally:
        conn.close()


# ---------------- PAGE NAVIGATION ----------------
def show_register_page():
    login_frame.pack_forget()
    dashboard_frame.pack_forget()
    register_frame.pack(pady=30)

def show_login_page():
    register_frame.pack_forget()
    dashboard_frame.pack_forget()
    login_frame.pack(pady=30)

def show_excel_dashboard():
    login_frame.pack_forget()
    register_frame.pack_forget()
    dashboard_frame.pack(fill="both", expand=True, pady=10)


# ---------------- EXCEL FUNCTIONS ----------------
df = pd.DataFrame()
file_path = ""

def load_excel():
    global df, file_path
    file_path = filedialog.askopenfilename(title="Select Excel File", filetypes=[("Excel Files", "*.xlsx")])
    if file_path:
        try:
            df = pd.read_excel(file_path)
            messagebox.showinfo("✅ Success", "Excel file loaded successfully!")
        except Exception as e:
            messagebox.showerror("❌ Error", f"Failed to load Excel file:\n{e}")

def show_table(data, title):
    table_window = tk.Toplevel(root)
    table_window.title(title)
    table_window.geometry("950x400")
    table_window.configure(bg="#EAF3FA")

    ttk.Label(table_window, text=title, font=("Arial", 16, "bold"), background="#EAF3FA", foreground="#1F4E79").pack(pady=10)

    frame = ttk.Frame(table_window)
    frame.pack(fill="both", expand=True)

    columns = list(data.columns)
    tree = ttk.Treeview(frame, columns=columns, show="headings", height=15)

    style = ttk.Style()
    style.configure("Treeview.Heading", font=('Arial', 11, 'bold'))
    style.configure("Treeview", rowheight=25, font=('Arial', 10))

    for col in columns:
        tree.heading(col, text=col)
        tree.column(col, width=170)

    for _, row in data.iterrows():
        tree.insert("", "end", values=list(row))

    vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y")
    tree.pack(fill="both", expand=True)


def view_all_policies():
    if df.empty:
        messagebox.showwarning("⚠️ Warning", "Please load an Excel file first!")
        return
    show_table(df, "All Policy Records")


def view_today_policies():
    if df.empty:
        messagebox.showwarning("⚠️ Warning", "Please load an Excel file first!")
        return

    today = datetime.today().date()

    def parse_date(x):
        try:
            return datetime.strptime(str(x).strip(), "%d-%b-%Y").date()
        except:
            try:
                return pd.to_datetime(x).date()
            except:
                return None

    df['Parsed Date'] = df['Policy Expiry Date'].apply(parse_date)
    today_df = df[df['Parsed Date'] == today]

    if today_df.empty:
        messagebox.showinfo("ℹ️ Info", f"No policies expiring on {today.strftime('%d-%b-%Y')}.")
    else:
        show_table(today_df, f"Policies Expiring on {today.strftime('%d-%b-%Y')}")


def view_week_policies():
    if df.empty:
        messagebox.showwarning("⚠️ Warning", "Please load an Excel file first!")
        return
    today = datetime.today()
    week_later = today + timedelta(days=7)

    def parse_date(x):
        try:
            return datetime.strptime(str(x).strip(), "%d-%b-%Y")
        except:
            return None

    df['Parsed Date'] = df['Policy Expiry Date'].apply(parse_date)
    week_df = df[df['Parsed Date'].between(today, week_later, inclusive='both')]
    if week_df.empty:
        messagebox.showinfo("Info", "No policies expiring within this week.")
    else:
        show_table(week_df, "Policies Expiring This Week")


def add_policy():
    def save_policy():
        global df, file_path
        if file_path == "":
            messagebox.showerror("Error", "Please load an Excel file first.")
            return
        new_policy = {
            "Policy Number": entry_policy_no.get(),
            "Product Name": entry_product.get(),
            "Policy Expiry Date": entry_expiry.get(),
            "Insured Name": entry_name.get(),
            "Insured Telephone 3": entry_phone.get()
        }
        df.loc[len(df)] = new_policy
        df.to_excel(file_path, index=False)
        messagebox.showinfo("✅ Saved", "New policy added successfully!")
        add_window.destroy()

    add_window = tk.Toplevel(root)
    add_window.title("➕ Add New Policy")
    add_window.geometry("350x330")
    add_window.configure(bg="#F5F9FF")

    tk.Label(add_window, text="Add New Policy Details", font=("Arial", 13, "bold"), bg="#F5F9FF", fg="#1F4E79").pack(pady=10)

    fields = ["Policy Number", "Product Name", "Policy Expiry Date (DD-MMM-YYYY)", "Insured Name", "Insured Telephone 3"]
    entries = []

    for f in fields:
        tk.Label(add_window, text=f, bg="#F5F9FF", anchor="w").pack(pady=2)
        e = tk.Entry(add_window, width=30)
        e.pack(pady=2)
        entries.append(e)

    entry_policy_no, entry_product, entry_expiry, entry_name, entry_phone = entries
    tk.Button(add_window, text="Save Policy", command=save_policy, bg="#1F4E79", fg="white", width=15, font=("Arial", 11, "bold")).pack(pady=10)


def delete_policy():
    if df.empty:
        messagebox.showwarning("⚠️ Warning", "Please load an Excel file first!")
        return

    delete_win = tk.Toplevel(root)
    delete_win.title("🗑️ Delete Policy")
    delete_win.geometry("350x200")
    delete_win.configure(bg="#f5f5f5")

    tk.Label(delete_win, text="Enter Policy Number to Delete:", bg="#f5f5f5", font=("Arial", 12, "bold")).pack(pady=15)
    policy_entry = tk.Entry(delete_win, font=("Arial", 12), width=25)
    policy_entry.pack(pady=5)

    def perform_delete():
        policy_no = policy_entry.get().strip()
        global df
        if policy_no == "":
            messagebox.showerror("Error", "Please enter a policy number.")
            return

        if policy_no not in df['Policy Number'].astype(str).values:
            messagebox.showerror("Error", f"Policy number {policy_no} not found.")
            return

        df.drop(df[df['Policy Number'].astype(str) == policy_no].index, inplace=True)
        df.reset_index(drop=True, inplace=True)

        try:
            df.to_excel(file_path, index=False)
            messagebox.showinfo("✅ Success", f"Policy {policy_no} deleted successfully!")
            delete_win.destroy()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to update Excel file: {e}")


# ---------------- MAIN WINDOW ----------------
root = tk.Tk()
root.title("RenewEase – Easy Insurance Renewal Tracking")
root.geometry("1100x700")
root.resizable(False, False)

# ---------------- BACKGROUND IMAGE ----------------
bg_image = Image.open("background1.jpg")
bg_image = bg_image.resize((1100, 700))
bg_photo = ImageTk.PhotoImage(bg_image)
bg_label = tk.Label(root, image=bg_photo)
bg_label.place(x=0, y=0, relwidth=1, relheight=1)

overlay = tk.Frame(root, bg="#ffffff", bd=2, relief="ridge")
overlay.place(x=250, y=80, width=600, height=550)

# ---------------- LOGIN FRAME ----------------
login_frame = tk.Frame(overlay, bg="#ffffff")

tk.Label(login_frame, text="User Login", font=("Arial", 22, "bold"), bg="#ffffff", fg="#003366").grid(row=0, columnspan=2, pady=20)
tk.Label(login_frame, text="Username:", font=("Arial", 14), bg="#ffffff").grid(row=1, column=0, padx=10, pady=10, sticky="e")
login_username_entry = tk.Entry(login_frame, width=30, font=("Arial", 12))
login_username_entry.grid(row=1, column=1, padx=10, pady=10)

tk.Label(login_frame, text="Password:", font=("Arial", 14), bg="#ffffff").grid(row=2, column=0, padx=10, pady=10, sticky="e")
login_password_entry = tk.Entry(login_frame, width=30, font=("Arial", 12), show="*")
login_password_entry.grid(row=2, column=1, padx=10, pady=10)

tk.Button(login_frame, text="Login", bg="#003366", fg="white", font=("Arial", 14, "bold"), width=20, command=login_user).grid(row=3, columnspan=2, pady=20)
tk.Button(login_frame, text="New Agent? Register Here", bg="#0066CC", fg="white", font=("Arial", 12, "bold"), width=30, command=show_register_page).grid(row=4, columnspan=2, pady=10)

# ---------------- REGISTER FRAME ----------------
register_frame = tk.Frame(overlay, bg="#ffffff")

tk.Label(register_frame, text="User Registration", font=("Arial", 22, "bold"), bg="#ffffff", fg="#003366").grid(row=0, columnspan=2, pady=20)
labels = ["Full Name:", "Email:", "Username:", "Password:", "Phone:"]
entries = []
for i, label_text in enumerate(labels):
    tk.Label(register_frame, text=label_text, font=("Arial", 14), bg="#ffffff").grid(row=i+1, column=0, padx=10, pady=10, sticky="e")
    entry = tk.Entry(register_frame, width=35, font=("Arial", 12), show="*" if "Password" in label_text else "")
    entry.grid(row=i+1, column=1, padx=10, pady=10)
    entries.append(entry)
fullname_entry, email_entry, reg_username_entry, reg_password_entry, phone_entry = entries

tk.Button(register_frame, text="Register", bg="#003366", fg="white", font=("Arial", 14, "bold"), width=20, command=register_user).grid(row=6, columnspan=2, pady=20)
tk.Button(register_frame, text="Already have an account? Login Here", bg="#0066CC", fg="white", font=("Arial", 12, "bold"), width=35, command=show_login_page).grid(row=7, columnspan=2, pady=20)

# ---------------- DASHBOARD FRAME ----------------
dashboard_frame = tk.Frame(overlay, bg="#ffffff")

tk.Label(dashboard_frame, text="Insurance Policy Dashboard", font=("Arial", 20, "bold"), bg="#ffffff", fg="#003366").pack(pady=10)
tk.Label(dashboard_frame, text="Welcome to RenewEase – Track, Manage & Renew Policies", font=("Arial", 12), bg="#ffffff", fg="#333333").pack(pady=5)

# Button frame
btn_frame = tk.Frame(dashboard_frame, bg="#ffffff")
btn_frame.pack(pady=20)

def make_button(text, color, command):
    return tk.Button(btn_frame, text=text, width=20, height=2, bg=color, fg="white",
                     font=("Arial", 11, "bold"), activebackground="#333", relief="flat", command=command)

buttons = [
    ("📁 Load Excel File", "#4CAF50", load_excel),
    ("📋 View All Policies", "#2196F3", view_all_policies),
    ("⏰ Expiring Today", "#FF9800", view_today_policies),
    ("📅 Expiring This Week", "#9C27B0", view_week_policies),
    ("➕ Add New Policy", "#607D8B", add_policy),
    ("🗑️ Delete Policy", "#B22222", delete_policy),
    ("🔙 Logout", "#b71c1c", show_login_page)
]

for i, (text, color, cmd) in enumerate(buttons):
    row = i // 2
    col = i % 2
    btn = make_button(text, color, cmd)
    btn.grid(row=row, column=col, padx=15, pady=10)

# ---------------- DEFAULT PAGE ----------------
login_frame.pack(pady=30)

root.mainloop()
