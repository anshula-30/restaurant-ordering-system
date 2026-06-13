import tkinter as tk
from tkinter import messagebox
import openpyxl
from datetime import datetime

# ---------------- BACKEND SETUP ----------------
try:
    wb = openpyxl.load_workbook("orders.xlsx")
    sheet = wb.active
except:
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.append(["Customer Name", "Contact No", "Table No", "Date", "Time", "Food Item", "Price"])

# ---------------- MENU ITEMS ----------------
veg_menu = {
    "🥣 Hot & Sour Soup": {"Half": 80, "Full": 110},
    "🥦 Paneer Tikka": {"Half": 180, "Full": 350},
    "🥦 Hara Bhara Kebab (8 pcs)": {"Full": 160},
    "🥟 Veg. Spring Rolls": {"Half": 100, "Full": 140},
}

nonveg_menu = {
    "🍲 Chicken Hot & Sour Soup": {"Half": 110, "Full": 160},
    "🍗 Chicken Tikka (8 pcs)": {"Half": 160, "Full": 320},
    "🍗 Tandoori Chicken": {"Half": 190, "Full": 350},
    "🍖 Chicken Lollipop (8 pcs)": {"Half": 170, "Full": 300},
}

# Global lists (will be populated once during menu creation)
selected_items = []   # list of tk.StringVar — one per menu item
customer_details = {}

# ---------------- MAIN APP ----------------
root = tk.Tk()
root.title("Spice And Symphony — Ordering System")
root.attributes("-fullscreen", True)
root.configure(bg="white")

root.grid_rowconfigure(0, weight=1)
root.grid_columnconfigure(0, weight=1)

frames = {}

def show_frame(name):
    frames[name].tkraise()

# ---------------- RESET FUNCTION ----------------
# Called every time a new session starts (new customer presses "Start Order")
def reset_for_new_customer():
    # 1. Clear customer entry fields
    name_entry.delete(0, tk.END)
    contact_entry.delete(0, tk.END)
    table_entry.delete(0, tk.END)

    # 2. Clear all menu radio button selections
    for var in selected_items:
        var.set("")          # empty string = nothing selected

    # 3. Navigate to menu
    show_frame("menu")

# ---------------- SLIDE 1 : GREETING ----------------
slide1 = tk.Frame(root, bg="#FDE2E4")
frames["greeting"] = slide1
slide1.grid(row=0, column=0, sticky="nsew")

tk.Label(slide1, text="🌸 Spice And Symphony 🌸",
         font=("Arial", 48, "bold"), fg="#5C5470", bg="#FDE2E4").pack(expand=True)
tk.Label(slide1, text="Turn Up The Heat, Tune Into Taste",
         font=("Arial", 20), fg="#5C5470", bg="#FDE2E4").pack()

tk.Button(slide1, text="Start Order",
          command=reset_for_new_customer,        # <-- resets before showing menu
          font=("Arial", 24, "bold"), bg="#BEE1E6", fg="#1B262C",
          padx=40, pady=20).pack(pady=60)

tk.Button(slide1, text="Exit",
          command=root.destroy,
          font=("Arial", 18, "bold"), bg="#FFB7B2", fg="#1B262C",
          padx=30, pady=12).pack(pady=10)

# ---------------- SLIDE 2 : MENU ----------------
slide2 = tk.Frame(root, bg="#E2F0CB")
frames["menu"] = slide2
slide2.grid(row=0, column=0, sticky="nsew")

tk.Label(slide2, text="🍴 Menu Card 🍴",
         font=("Arial", 36, "bold"), fg="#2C2C54", bg="#E2F0CB").pack(pady=20)

canvas = tk.Canvas(slide2, bg="#E2F0CB", highlightthickness=0)
scrollbar = tk.Scrollbar(slide2, orient="vertical", command=canvas.yview)
scroll_frame = tk.Frame(canvas, bg="#E2F0CB")

scroll_frame.bind("<Configure>",
    lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

def create_menu_section(title, menu_data, color):
    tk.Label(scroll_frame, text=title,
             font=("Arial", 26, "bold"), fg=color, bg="#E2F0CB").pack(pady=10)
    for item, sizes in menu_data.items():
        var = tk.StringVar(value="")          # start blank every time app launches
        row = tk.Frame(scroll_frame, bg="#FFF1E6")
        row.pack(fill="x", padx=20, pady=6)
        tk.Label(row, text=item,
                 font=("Arial", 18, "bold"), bg="#FFF1E6").pack(side="left", padx=10)
        for size, price in sizes.items():
            tk.Radiobutton(row,
                           text=f"{size}  ₹{price}",
                           variable=var,
                           value=f"{item} ({size})|{price}",
                           bg="#FFF1E6", fg="#1B262C",
                           font=("Arial", 14)).pack(side="left", padx=10)
        selected_items.append(var)          # store reference once

create_menu_section("🥦 VEG MENU", veg_menu, "green")
create_menu_section("🍗 NON-VEG MENU", nonveg_menu, "tomato")

# ---- Customer details form (inside slide2) ----
form = tk.Frame(slide2, bg="#E2F0CB")
form.pack(pady=20)

tk.Label(form, text="Customer Name:", bg="#E2F0CB",
         font=("Arial", 16)).grid(row=0, column=0, padx=5, pady=5, sticky="e")
name_entry = tk.Entry(form, font=("Arial", 16))
name_entry.grid(row=0, column=1, pady=5)

tk.Label(form, text="Contact No:", bg="#E2F0CB",
         font=("Arial", 16)).grid(row=1, column=0, padx=5, pady=5, sticky="e")
contact_entry = tk.Entry(form, font=("Arial", 16))
contact_entry.grid(row=1, column=1, pady=5)

tk.Label(form, text="Table No:", bg="#E2F0CB",
         font=("Arial", 16)).grid(row=2, column=0, padx=5, pady=5, sticky="e")
table_entry = tk.Entry(form, font=("Arial", 16))
table_entry.grid(row=2, column=1, pady=5)

def go_to_bill():
    name    = name_entry.get().strip()
    contact = contact_entry.get().strip()
    table   = table_entry.get().strip()

    if not name or not contact or not table:
        messagebox.showerror("Missing Details", "Please fill in all customer details!")
        return

    # Validate: at least one item must be selected
    chosen = [v.get() for v in selected_items if v.get()]
    if not chosen:
        messagebox.showerror("No Items Selected", "Please select at least one item from the menu!")
        return

    customer_details["name"]    = name
    customer_details["contact"] = contact
    customer_details["table"]   = table

    update_bill()
    show_frame("bill")

btn_frame = tk.Frame(slide2, bg="#E2F0CB")
btn_frame.pack(pady=20)

tk.Button(btn_frame, text="⬅ Back",
          command=lambda: show_frame("greeting"),
          font=("Arial", 16, "bold"), bg="#FFD6A5", fg="#1B262C",
          padx=20, pady=10).pack(side="left", padx=20)

tk.Button(btn_frame, text="Proceed to Bill ➡",
          command=go_to_bill,
          font=("Arial", 20, "bold"), bg="#CDEAC0", fg="#1B262C",
          padx=30, pady=15).pack(side="left", padx=20)

# ---------------- SLIDE 3 : BILL ----------------
slide3 = tk.Frame(root, bg="#FFF5BA")
frames["bill"] = slide3
slide3.grid(row=0, column=0, sticky="nsew")

bill_canvas = tk.Canvas(slide3, bg="#FFF5BA", highlightthickness=0)
bill_scrollbar = tk.Scrollbar(slide3, orient="vertical", command=bill_canvas.yview)
bill_inner = tk.Frame(bill_canvas, bg="#FFF5BA")

bill_inner.bind("<Configure>",
    lambda e: bill_canvas.configure(scrollregion=bill_canvas.bbox("all")))
bill_canvas.create_window((0, 0), window=bill_inner, anchor="nw")
bill_canvas.configure(yscrollcommand=bill_scrollbar.set)

bill_canvas.pack(side="left", fill="both", expand=True)
bill_scrollbar.pack(side="right", fill="y")

bill_total_var = tk.StringVar()

def update_bill():
    # Clear previous bill display
    for widget in bill_inner.winfo_children():
        widget.destroy()

    now        = datetime.now()
    visit_date = now.strftime("%Y-%m-%d")
    visit_time = now.strftime("%H:%M:%S")

    tk.Label(bill_inner, text="🧾 Your Bill 🧾",
             font=("Arial", 36, "bold"), bg="#FFF5BA", fg="#1B262C").pack(pady=15)

    tk.Label(bill_inner,
             text=(f"Name : {customer_details['name']}   |   "
                   f"Table : {customer_details['table']}   |   "
                   f"Date : {visit_date}   |   Time : {visit_time}"),
             font=("Arial", 14), bg="#FFF5BA", fg="#555").pack(pady=5)

    tk.Label(bill_inner, text="─" * 80, bg="#FFF5BA").pack()

    total = 0
    for var in selected_items:
        val = var.get()
        if val:
            food, price = val.split("|")
            price = int(price)
            row = tk.Frame(bill_inner, bg="#FFF5BA")
            row.pack(fill="x", padx=60, pady=3)
            tk.Label(row, text=food,  font=("Arial", 18), bg="#FFF5BA",
                     anchor="w").pack(side="left")
            tk.Label(row, text=f"₹{price}", font=("Arial", 18, "bold"),
                     bg="#FFF5BA", fg="#333", anchor="e").pack(side="right")
            total += price
            sheet.append([customer_details["name"], customer_details["contact"],
                          customer_details["table"], visit_date, visit_time, food, price])

    wb.save("orders.xlsx")

    tk.Label(bill_inner, text="─" * 80, bg="#FFF5BA").pack(pady=5)
    tk.Label(bill_inner, text=f"TOTAL  =  ₹{total}",
             font=("Arial", 28, "bold"), bg="#FFF5BA", fg="#1B262C").pack(pady=10)

    bill_total_var.set(str(total))

    # ── Payment Section ──────────────────────────────────────────
    pay_outer = tk.Frame(bill_inner, bg="#FFF5BA")
    pay_outer.pack(pady=15)

    pay_box = tk.Frame(pay_outer, bg="#FFFFFF",
                       highlightthickness=2, highlightbackground="#AAAAAA",
                       padx=30, pady=20)
    pay_box.pack()

    tk.Label(pay_box, text="💳  Payment",
             font=("Arial", 20, "bold"), bg="#FFFFFF", fg="#1B262C").pack(pady=(0, 12))

    # UPI row
    upi_row = tk.Frame(pay_box, bg="#F0F0F0", padx=16, pady=10)
    upi_row.pack(fill="x", pady=4)
    tk.Label(upi_row, text="UPI ID :", font=("Arial", 14), bg="#F0F0F0",
             fg="#555").pack(side="left")
    tk.Label(upi_row, text="yourname@upi",          # <-- replace with your UPI ID
             font=("Arial", 14, "bold"), bg="#F0F0F0", fg="#1B262C").pack(side="left", padx=8)

    # Amount row
    amt_row = tk.Frame(pay_box, bg="#F0F0F0", padx=16, pady=10)
    amt_row.pack(fill="x", pady=4)
    tk.Label(amt_row, text="Amount :", font=("Arial", 14), bg="#F0F0F0",
             fg="#555").pack(side="left")
    tk.Label(amt_row, text=f"₹{total}",
             font=("Arial", 14, "bold"), bg="#F0F0F0", fg="#2C7A2C").pack(side="left", padx=8)

    tk.Label(pay_box,
             text="Please pay at the counter or show this screen to staff.",
             font=("Arial", 11, "italic"), bg="#FFFFFF", fg="#888").pack(pady=(12, 0))
    # ─────────────────────────────────────────────────────────────

    # Confirm button
    tk.Button(bill_inner, text="✅ Confirm Order",
              font=("Arial", 20, "bold"), bg="#A0E7E5", fg="#1B262C",
              padx=30, pady=15,
              command=lambda: show_frame("thankyou")).pack(pady=20)

    tk.Button(bill_inner, text="⬅ Go Back & Edit",
              font=("Arial", 14), bg="#FFD6A5", fg="#1B262C",
              padx=20, pady=8,
              command=lambda: show_frame("menu")).pack(pady=5)

# ---------------- SLIDE 4 : THANK YOU ----------------
slide4 = tk.Frame(root, bg="#B5EAD7")
frames["thankyou"] = slide4
slide4.grid(row=0, column=0, sticky="nsew")

tk.Label(slide4, text="🙏 Thank You for Visiting! 🙏",
         font=("Arial", 44, "bold"), fg="#2C2C54", bg="#B5EAD7").pack(pady=120)

tk.Label(slide4, text="We hope you enjoy your meal!\nPlease visit us again 💖",
         font=("Arial", 24), bg="#B5EAD7").pack(pady=20)

# "New Order" resets everything and goes back to greeting
tk.Button(slide4, text="🔄 New Customer",
          command=lambda: show_frame("greeting"),
          font=("Arial", 20, "bold"), bg="#CDEAC0", fg="#1B262C",
          padx=30, pady=15).pack(pady=20)

tk.Button(slide4, text="❌ Exit",
          command=root.destroy,
          font=("Arial", 20, "bold"), bg="#FFB7B2", fg="#1B262C",
          padx=30, pady=15).pack(pady=10)

# NOTE: Dashboard is intentionally removed — it is a staff-only feature
# and should not be accessible to customers from the ordering screen.

# ---------------- START ----------------
show_frame("greeting")
root.mainloop()
