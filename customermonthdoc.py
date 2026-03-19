import tkinter as tk
from tkinter import filedialog
from tkinter import ttk
import csv
import pandas as pd

def choose_file():
    file = filedialog.asksaveasfilename(
        defaultextension=".txt",
        initialfile="monthly_report.txt"
    )
    path_entry.delete(0, tk.END)
    path_entry.insert(0, file)

def generate():
    month = month_var.get()
    save_path = path_entry.get()

    # Load the Excel sheet
    df = pd.read_excel("S:/Approach Records 1993-2026 XLS/customer_analysis.xlsx", sheet_name="Seasonal_Customers")

    report = []

    for _, row in df.iterrows():
        name = str(row.get("CUST_NAME", ""))  # fallback to empty string
        email = str(row.get("EMAIL", ""))
        date_item_pairs = str(row["DATE_ITEM_PAIRS"]).split(";")

        # Filter only the orders for the selected month
        matches = []
        for pair in date_item_pairs:
            pair = pair.strip()
            if len(pair) < 10:
                continue
            date = pair[:10]  # 'YYYY-MM-DD'
            if date[5:7] == month:
                matches.append(pair)    

        if matches:
            report.append(name)
            report.append(email)
            report.extend(matches)
            report.append("")

    # Write to the selected text file
    with open(save_path, "w", encoding="utf-8") as f:
        f.write("\n".join(report))

    print("Report created!")

root = tk.Tk()
root.title("Repeat Customer Report")

month_var = tk.StringVar()

tk.Label(root, text="Month").pack()

month_dropdown = ttk.Combobox(
    root,
    textvariable=month_var,
    values=[f"{i:02d}" for i in range(1,13)]
)
month_dropdown.pack()

tk.Label(root, text="Save Location").pack()

path_entry = tk.Entry(root, width=40)
path_entry.insert(0, "S:/Approach Records 1993-2026 XLS/Email Docs/monthly_report.txt")
path_entry.pack()

tk.Button(root, text="Browse", command=choose_file).pack()

tk.Button(root, text="Generate Report", command=generate).pack()

root.mainloop()