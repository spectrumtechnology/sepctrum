import os
import json
import sqlite3
import datetime
import csv
import urllib.request
import tkinter as tk
from tkinter import ttk, messagebox

COMPANY_NAME = "Spectrum Technology"
APP_DIR = os.path.join(os.path.expanduser("~"), "Documents", "Spectrum_Technology_Data")
if not os.path.exists(APP_DIR):
    os.makedirs(APP_DIR)

DB_PATH = os.path.join(APP_DIR, "spectrum.db")
CONFIG_PATH = os.path.join(APP_DIR, "config.json")

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS sales (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    entry_date TEXT, emp_name TEXT, emp_id TEXT,
                    customer_name TEXT, phone TEXT, model_serial TEXT,
                    qty INTEGER, amount REAL, payment_mode TEXT, remarks TEXT, synced INTEGER DEFAULT 0
                )''')
    c.execute('''CREATE TABLE IF NOT EXISTS service (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    entry_date TEXT, emp_name TEXT, emp_id TEXT,
                    rma_no TEXT, customer_name TEXT, phone TEXT,
                    model_serial TEXT, problem TEXT, status TEXT, charge REAL, remarks TEXT, synced INTEGER DEFAULT 0
                )''')
    c.execute('''CREATE TABLE IF NOT EXISTS stock (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    entry_date TEXT, emp_name TEXT, emp_id TEXT,
                    item_name TEXT, model_no TEXT, action_type TEXT,
                    qty INTEGER, remarks TEXT, synced INTEGER DEFAULT 0
                )''')
    conn.commit()
    conn.close()

def load_config():
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"web_url": ""}

def save_config(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)

class SpectrumApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{COMPANY_NAME} - Sales, Service & Stock Software")
        self.root.geometry("1050x650")
        self.root.configure(bg="#f0f4f8")

        init_db()
        self.config = load_config()

        header = tk.Frame(root, bg="#0d47a1", height=55)
        header.pack(fill="x")
        tk.Label(header, text=f"✦ {COMPANY_NAME.upper()} ✦", font=("Arial", 17, "bold"), bg="#0d47a1", fg="white").pack(side="left", padx=20, pady=10)
        tk.Label(header, text="Sales • Service • Stock Manager", font=("Arial", 11), bg="#0d47a1", fg="#bbdefb").pack(side="right", padx=20)

        top_panel = tk.LabelFrame(root, text="Employee Info & Google Sheet Connection", font=("Arial", 10, "bold"), bg="white", fg="#0d47a1", padx=12, pady=8)
        top_panel.pack(fill="x", padx=15, pady=8)

        tk.Label(top_panel, text="Employee Name:", bg="white", font=("Arial", 9, "bold")).grid(row=0, column=0, sticky="w", pady=4)
        self.emp_name_var = tk.StringVar()
        tk.Entry(top_panel, textvariable=self.emp_name_var, width=22, font=("Arial", 10)).grid(row=0, column=1, padx=6, pady=4)

        tk.Label(top_panel, text="Employee ID:", bg="white", font=("Arial", 9, "bold")).grid(row=0, column=2, sticky="w", pady=4)
        self.emp_id_var = tk.StringVar()
        tk.Entry(top_panel, textvariable=self.emp_id_var, width=18, font=("Arial", 10)).grid(row=0, column=3, padx=6, pady=4)

        tk.Label(top_panel, text="Google Sheet Link:", bg="white", font=("Arial", 9, "bold")).grid(row=1, column=0, sticky="w", pady=4)
        self.url_var = tk.StringVar(value=self.config.get("web_url", ""))
        tk.Entry(top_panel, textvariable=self.url_var, width=60, font=("Arial", 10)).grid(row=1, column=1, columnspan=3, sticky="we", padx=6, pady=4)

        tk.Button(top_panel, text="⚙ Setup Google Sheet", command=self.setup_sheet, bg="#e65100", fg="white", font=("Arial", 9, "bold"), padx=12, pady=3).grid(row=1, column=4, padx=8)
        tk.Button(top_panel, text="☁ Sync Offline Data", command=self.sync_offline, bg="#1565c0", fg="white", font=("Arial", 9, "bold"), padx=10, pady=3).grid(row=1, column=5, padx=4)

        style = ttk.Style()
        style.configure("TNotebook.Tab", font=("Arial", 11, "bold"), padding=[15, 5])
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True, padx=15, pady=5)

        self.sales_tab = tk.Frame(self.notebook, bg="white")
        self.service_tab = tk.Frame(self.notebook, bg="white")
        self.stock_tab = tk.Frame(self.notebook, bg="white")

        self.notebook.add(self.sales_tab, text="🛒 SALES ENTRY")
        self.notebook.add(self.service_tab, text="🛠 SERVICE / REPAIR")
        self.notebook.add(self.stock_tab, text="📦 STOCK MANAGEMENT")

        self.build_sales_tab()
        self.build_service_tab()
        self.build_stock_tab()

        footer = tk.Frame(root, bg="#e3f2fd", height=30)
        footer.pack(fill="x", side="bottom")
        self.status_bar = tk.Label(footer, text="Ready • Local Auto-Backup Active", bg="#e3f2fd", fg="#0d47a1", font=("Arial", 9, "bold"))
        self.status_bar.pack(side="left", padx=15, pady=4)
        tk.Button(footer, text="📂 Open Excel Folder", command=lambda: os.startfile(APP_DIR), bg="#2e7d32", fg="white", font=("Arial", 8, "bold")).pack(side="right", padx=15, pady=2)

    def send_to_google(self, payload):
        url = self.url_var.get().strip()
        if not url:
            return False
        try:
            data = json.dumps(payload).encode("utf-8")
            req = urllib.request.Request(url, data=data, headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                res = json.loads(resp.read().decode("utf-8"))
                return res.get("status") == "success"
        except Exception:
            return False

    def setup_sheet(self):
        url = self.url_var.get().strip()
        if not url:
            messagebox.showwarning("সতর্কতা", "দয়া করে Google Sheet Link বক্সে লিংকটি পেস্ট করুন!")
            return
        self.config["web_url"] = url
        save_config(self.config)
        self.status_bar.config(text="Setting up Google Sheet Tables...", fg="#e65100")
        self.root.update()

        if self.send_to_google({"action": "setup"}):
            self.status_bar.config(text="Google Sheet Setup Complete ✔", fg="green")
            messagebox.showinfo("সফল", "আপনার Google Sheet-এ অটোমেটিক Sales, Service এবং Stock টেবিল তৈরি হয়ে গেছে!")
        else:
            self.status_bar.config(text="Setup Failed ❌", fg="red")
            messagebox.showerror("ত্রুটি", "লিংকটি সঠিক নয় অথবা ইন্টারনেট সংযোগ নেই।")

    def validate_emp(self):
        name = self.emp_name_var.get().strip()
        eid = self.emp_id_var.get().strip()
        if not name or not eid:
            messagebox.showwarning("সতর্কতা", "উপরে Employee Name এবং Employee ID লিখুন!")
            return None, None
        return name, eid

    def build_sales_tab(self):
        f = tk.Frame(self.sales_tab, bg="white", padx=15, pady=10)
        f.pack(fill="x")

        tk.Label(f, text="Customer Name:", bg="white", font=("Arial", 9, "bold")).grid(row=0, column=0, sticky="w", pady=4)
        self.s_cust = tk.Entry(f, width=22); self.s_cust.grid(row=0, column=1, padx=6)

        tk.Label(f, text="Phone Number:", bg="white", font=("Arial", 9, "bold")).grid(row=0, column=2, sticky="w", pady=4)
        self.s_phone = tk.Entry(f, width=20); self.s_phone.grid(row=0, column=3, padx=6)

        tk.Label(f, text="Model / Serial No:", bg="white", font=("Arial", 9, "bold")).grid(row=0, column=4, sticky="w", pady=4)
        self.s_model = tk.Entry(f, width=22); self.s_model.grid(row=0, column=5, padx=6)

        tk.Label(f, text="Quantity:", bg="white", font=("Arial", 9, "bold")).grid(row=1, column=0, sticky="w", pady=4)
        self.s_qty = tk.Entry(f, width=22); self.s_qty.insert(0, "1"); self.s_qty.grid(row=1, column=1, padx=6)

        tk.Label(f, text="Total Amount (₹):", bg="white", font=("Arial", 9, "bold")).grid(row=1, column=2, sticky="w", pady=4)
        self.s_amt = tk.Entry(f, width=20); self.s_amt.grid(row=1, column=3, padx=6)

        tk.Label(f, text="Payment Mode:", bg="white", font=("Arial", 9, "bold")).grid(row=1, column=4, sticky="w", pady=4)
        self.s_pay = ttk.Combobox(f, values=["Cash", "UPI / Online", "Bank Transfer", "Due / Credit"], state="readonly", width=19)
        self.s_pay.set("Cash"); self.s_pay.grid(row=1, column=5, padx=6)

        tk.Label(f, text="Remarks:", bg="white", font=("Arial", 9, "bold")).grid(row=2, column=0, sticky="w", pady=4)
        self.s_rem = tk.Entry(f, width=55); self.s_rem.grid(row=2, column=1, columnspan=3, sticky="we", padx=6)

        tk.Button(f, text="✔ Save Sales Entry", command=self.save_sales, bg="#2e7d32", fg="white", font=("Arial", 10, "bold"), padx=15).grid(row=2, column=4, columnspan=2, pady=6)

        cols = ("ID", "Date", "Emp Name", "Emp ID", "Customer", "Phone", "Model/Serial", "Qty", "Amount", "Payment", "Sync")
        self.sales_tree = ttk.Treeview(self.sales_tab, columns=cols, show="headings", height=11)
        for c in cols:
            self.sales_tree.heading(c, text=c)
            self.sales_tree.column(c, width=88, anchor="center")
        self.sales_tree.pack(fill="both", expand=True, padx=15, pady=8)
        self.load_sales()

    def save_sales(self):
        emp_name, emp_id = self.validate_emp()
        if not emp_name: return
        cust = self.s_cust.get().strip()
        phone = self.s_phone.get().strip()
        model = self.s_model.get().strip()
        qty = self.s_qty.get().strip() or "1"
        amt = self.s_amt.get().strip() or "0"
        pay = self.s_pay.get()
        rem = self.s_rem.get().strip()

        if not cust or not phone:
            messagebox.showwarning("সতর্কতা", "Customer Name এবং Phone Number লিখুন!")
            return

