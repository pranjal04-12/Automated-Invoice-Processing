import pandas as pd
from pathlib import Path

# Create input folder
input_folder = Path("input_invoices")
input_folder.mkdir(exist_ok=True)

# Sample invoice data - 50 invoices
vendors = [
    "ABC Technologies",
    "XYZ Solutions",
    "Global Supplies",
    "Tech World",
    "Office Mart",
    "Digital Systems",
    "Prime Services",
    "Smart Solutions",
    "NextGen Technologies",
    "Reliable Supplies"
]

departments = ["IT", "HR", "Finance", "Admin", "Operations"]
statuses = ["Pending", "Paid"]

invoices = []

for i in range(1, 51):
    invoices.append({
        "Invoice_ID": f"INV{i:03d}",
        "Vendor": vendors[(i - 1) % len(vendors)],
        "Amount": [25000, 45000, 75000, 12000, 150000][(i - 1) % 5],
        "Department": departments[(i - 1) % len(departments)],
        "Status": statuses[(i - 1) % len(statuses)]
    })

df = pd.DataFrame(invoices)

# Save invoice data as Excel
file_path = input_folder / "invoices.xlsx"
df.to_excel(file_path, index=False)

print(f"Successfully created {len(df)} invoices.")
print(f"Invoice file: {file_path}")