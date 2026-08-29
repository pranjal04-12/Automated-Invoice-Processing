import pandas as pd
from pathlib import Path
from datetime import datetime

# File paths
input_file = Path("input_invoices/invoices.xlsx")
output_folder = Path("output")
output_folder.mkdir(exist_ok=True)

# Read invoice data
df = pd.read_excel(input_file)

print("Invoice data loaded successfully.")

# Select pending invoices
pending = df[df["Status"].str.lower() == "pending"].copy()

# Categorize invoices based on amount
def categorize(amount):
    if amount >= 100000:
        return "High Priority"
    elif amount >= 50000:
        return "Medium Priority"
    else:
        return "Normal Priority"

pending["Priority"] = pending["Amount"].apply(categorize)

# Create department-wise summary
summary = (
    pending.groupby("Department")
    .agg(
        Pending_Invoices=("Invoice_ID", "count"),
        Total_Pending_Amount=("Amount", "sum")
    )
    .reset_index()
)

# Generate timestamp
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

# Output file
output_file = output_folder / f"invoice_report_{timestamp}.xlsx"

# Save report with two sheets
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    pending.to_excel(writer, sheet_name="Pending Invoices", index=False)
    summary.to_excel(writer, sheet_name="Department Summary", index=False)

print(f"Automation completed successfully!")
print(f"Processed invoices: {len(df)}")
print(f"Pending invoices: {len(pending)}")
print(f"Report generated: {output_file}")

# Create notification message
notification_file = output_folder / "pending_invoice_notification.txt"

with open(notification_file, "w", encoding="utf-8") as file:
    file.write("AUTOMATED INVOICE NOTIFICATION\n")
    file.write("=" * 35 + "\n\n")
    file.write(f"Total invoices processed: {len(df)}\n")
    file.write(f"Pending invoices: {len(pending)}\n\n")

    file.write("Pending Invoice Details:\n")
    file.write("-" * 35 + "\n")

    for _, row in pending.iterrows():
        file.write(
            f"{row['Invoice_ID']} | "
            f"{row['Vendor']} | "
            f"₹{row['Amount']} | "
            f"{row['Priority']}\n"
        )

print(f"Notification created: {notification_file}")