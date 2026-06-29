"""
make_sample.py — generate a deliberately messy sample workbook.

It mimics the real-world mess sheet-query is built for:
  - title / metadata rows ABOVE the real header
  - an account "code" column that must stay text (not be turned into a number)
  - embedded subtotal + grand-total rows mixed into the data
  - a blank separator row and a trailing free-text note

Run:  python make_sample.py   ->  writes sample_accounts.xlsx
"""
import openpyxl

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "GL"

rows = [
    ["Acme Corp — General Ledger", None, None, None],   # title row (junk)
    ["Period: Q2 2026", None, None, None],              # metadata row (junk)
    [None, None, None, None],                           # blank row
    ["Account Code", "Description", "Category", "Amount"],   # the REAL header
    ["1000", "Cash in bank", "Assets", 50000.50],
    ["1010", "Petty cash", "Assets", 420.00],
    ["Subtotal Assets", None, None, 50420.50],          # embedded subtotal (must not double-count)
    ["4000", "Product sales", "Revenue", 88000.78],
    ["4010", "Service revenue", "Revenue", 12000.25],
    ["Subtotal Revenue", None, None, 100001.03],        # embedded subtotal
    ["Grand Total", None, None, 150421.53],             # embedded grand total
    [None, None, None, None],                           # blank separator
    ["Note: figures are unaudited.", None, None, None], # trailing junk note
]
for r in rows:
    ws.append(r)

wb.save("sample_accounts.xlsx")
print("wrote sample_accounts.xlsx")
