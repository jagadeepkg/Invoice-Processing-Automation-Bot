import pandas as pd
import openpyxl
from datetime import datetime

# ── Step 1 — Read the CSV file ─────────────────────────
print("=" * 50)
print("INVOICE PROCESSING BOT")
print("=" * 50)
print("Reading invoices.csv...")

df = pd.read_csv('invoices.csv')
total_invoices = len(df)
print(f"Found {total_invoices} invoices to process\n")

# ── Step 2 — Process each invoice ─────────────────────
print("Processing invoices...")
print("-" * 50)

processed = []
total_amount = 0

for index, row in df.iterrows():
    invoice_no  = row['InvoiceNo']
    vendor      = row['Vendor']
    amount      = row['Amount']
    date        = row['Date']

    # Add to total
    total_amount += amount

    # Store processed data
    processed.append({
        'InvoiceNo' : invoice_no,
        'Vendor'    : vendor,
        'Amount'    : amount,
        'Date'      : date,
        'Status'    : 'Processed'
    })

    # Show each invoice on screen
    print(f"Invoice No : {invoice_no}")
    print(f"Vendor     : {vendor}")
    print(f"Amount     : Rs.{amount}")
    print(f"Date       : {date}")
    print(f"Status     : Processed ✓")
    print("-" * 50)

# ── Step 3 — Generate Excel report ────────────────────
print("\nGenerating Excel report...")

report_df = pd.DataFrame(processed)
report_df.to_excel('invoice_report.xlsx', index=False)

# ── Step 4 — Show summary ──────────────────────────────
now = datetime.now().strftime("%d %B %Y, %I:%M %p")

print("\n" + "=" * 50)
print("PROCESSING SUMMARY")
print("=" * 50)
print(f"Total invoices processed : {total_invoices}")
print(f"Total amount             : Rs.{total_amount:,}")
print(f"Report generated at      : {now}")
print(f"Output file              : invoice_report.xlsx")
print("=" * 50)
print("Bot completed successfully!")