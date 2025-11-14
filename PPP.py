# validate_10_2_P2P.py
import pandas as pd
from pathlib import Path

INPUT = "10-2 P2P Data.xlsx"
OUTPUT = "10-2 P2P Data_validated.xlsx"

# --- Helper functions ---
def is_number(v):
    try:
        if pd.isna(v): return False
        float(str(v).replace(",", "").replace("%", ""))
        return True
    except:
        return False

def parse_date(v):
    try:
        return pd.to_datetime(v, errors='coerce')
    except:
        return pd.NaT

def parse_time(v):
    try:
        t = pd.to_datetime(v, errors='coerce')
        if pd.isna(t):
            return pd.NaT
        return t.time()
    except:
        return pd.NaT

# --- Allowed values ---
ALLOWED_PAYMENT_TYPE = {"cash", "check", "transfer", "cch"}
ALLOWED_POSTING_STATUS = {"posted", "pending", "reversed"}
ALLOWED_USER_STATUS = {"active", "inactive"}

# --- Load workbook ---
xls = pd.ExcelFile(INPUT)
sheets = {name: xls.parse(name, dtype=str) for name in xls.sheet_names}
report = []

def add_report(sheet, excel_row, field, value, symptom, recommendation):
    report.append({
        "Record": excel_row,
        "SheetName": sheet,
        "Field/Attribute": field,
        "Value": value,
        "Symptom": symptom,
        "Recommendation": recommendation
    })

# --- Expected Columns ---
expected = {
    "Purchase_Orders": ["Purchase_Order_ID","Purchase_Order_Date","Supplier_Account_ID",
                        "Purchase_Order_Requisition_ID","Entered_By","Entered_Date",
                        "Entered_Time","Approved_By","Approved_By_Date","Approved_By_Time",
                        "Purchase_Order_Amount_Local","Purchase_Order_Local_Currency"],
    "Goods_Received": ["Receipt_ID","Receipt_Date","Receipt_Document_ID","Purchase_Order_ID",
                       "Entered_By","Entered_Date","Entered_Time","Approved_By",
                       "Approved_By_Date","Approved_By_Time","Receipt_Amount_Local","Receipt_Amount_Local_Currency"],
    "Invoices_Received": ["Invoice_ID","Invoice_Date","Invoice_Due_Date","Purchase_Order_ID",
                          "Supplier_Account_ID","Terms_Discount_Percentage","Terms_Discount_Days","Terms_Due_Days",
                          "Entered_By","Entered_Date","Entered_Time","Approved_By","Approved_By_Date",
                          "Approved_By_Time","Invoice_Amount","Invoice_Amount_Currency"],
    "Cash_Payments": ["Payment_ID","Payment_Date","Reference_Number","Payment_Type",
                      "Payment_Amount","Payment_Amount_Currency","Posting_Status",
                      "GL_Debit_Account_Number","GL_Credit_Account_Number","Entered_By",
                      "Entered_Date","Entered_Time","Approved_By","Approved_By_Date","Approved_By_Time"],
    "PA_Cash_Application": ["AP_Application_ID","AP_Application_Date","Payment_ID","Invoice_ID",
                            "Entered_By","Entered_Date","Entered_Time","Approved_By","Approved_By_Date",
                            "Approved_By_Time","AP_Application_Amount","Amount_Currency"],
    "AP_Adjustments": ["Adjustment_ID","Adjustment_Type","Adjustment_Document_Number","Invoice_ID",
                       "Adjustment_Date","Adjustment_Fiscal_Year","Adjustment_Period","Business_Unit_Code",
                       "Supplier_Account_ID","Entered_By","Entered_Date","Entered_Time","Approved_By",
                       "Approved_By_Date","Approved_By_Time","Adjustment_Amount","Adjustment_Amount_Currency",
                       "GL_Debit_Account_Number","GL_Credit_Account_Number"],
    "User_Listing": ["User_ID","User_Active_Status","First_Name","Last_Name",
                     "Department","Role_Responsibility","Entered_By","Entered_Date","Entered_Time"],
    "Supplier_Listing": ["Supplier_Account_ID","Supplier_Account_Name","Supplier_Group",
                         "Supplier_Physical_Street_Address1","Supplier_Physical_City","Supplier_Physical_Country",
                         "Supplier_TIN","Active_Date","Inactive_Date","Transaction_Credit_Limit","Overall_Credit_Limit",
                         "Terms_Discount_Percentage","Terms_Discount_Days","Terms_Due_Days",
                         "Entered_By","Entered_Date","Entered_Time","Approved_By","Approved_By_Date","Approved_By_Time"]
}

# --- Check sheet and schema ---
for sname, expected_cols in expected.items():
    if sname not in sheets:
        add_report(sname, "", "", "", "Sheet missing", f"Expected sheet {sname} not found.")
        continue
    df = sheets[sname]
    existing_lower = [c.lower() for c in df.columns]
    for c in expected_cols:
        if c.lower() not in existing_lower:
            add_report(sname, "", c, "", "Missing column", f"Column '{c}' missing or misnamed in sheet {sname}.")

# --- Setup for referential checks ---
po = sheets.get("Purchase_Orders", pd.DataFrame())
gr = sheets.get("Goods_Received", pd.DataFrame())
inv = sheets.get("Invoices_Received", pd.DataFrame())
pay = sheets.get("Cash_Payments", pd.DataFrame())
app = sheets.get("PA_Cash_Application", pd.DataFrame())
adj = sheets.get("AP_Adjustments", pd.DataFrame())
ul = sheets.get("User_Listing", pd.DataFrame())
sup = sheets.get("Supplier_Listing", pd.DataFrame())

purchase_order_ids = set(po['Purchase_Order_ID'].dropna().astype(str)) if 'Purchase_Order_ID' in po.columns else set()
invoice_ids = set(inv['Invoice_ID'].dropna().astype(str)) if 'Invoice_ID' in inv.columns else set()
supplier_ids = set(sup['Supplier_Account_ID'].dropna().astype(str)) if 'Supplier_Account_ID' in sup.columns else set()
user_ids = set(ul['User_ID'].dropna().astype(str)) if 'User_ID' in ul.columns else set()

# --- Validation Checks ---
# 1. Purchase Orders
if not po.empty:
    for idx, row in po.iterrows():
        excel_row = idx + 2
        if not is_number(row.get("Purchase_Order_Amount_Local", "")):
            add_report("Purchase_Orders", excel_row, "Purchase_Order_Amount_Local", row.get("Purchase_Order_Amount_Local"), "Non-numeric amount", "Fix numeric format.")
        if pd.isna(parse_date(row.get("Purchase_Order_Date"))):
            add_report("Purchase_Orders", excel_row, "Purchase_Order_Date", row.get("Purchase_Order_Date"), "Invalid date", "Fix to valid date format.")
        if str(row.get("Supplier_Account_ID")) not in supplier_ids:
            add_report("Purchase_Orders", excel_row, "Supplier_Account_ID", row.get("Supplier_Account_ID"), "Unknown supplier", "Supplier must exist in Supplier_Listing.")
        for usercol in ["Entered_By","Approved_By"]:
            if usercol in row and str(row.get(usercol)) not in user_ids:
                add_report("Purchase_Orders", excel_row, usercol, row.get(usercol), "Unknown user", "User ID missing in User_Listing.")

# 2. Goods Received
if not gr.empty:
    for idx, row in gr.iterrows():
        excel_row = idx + 2
        if str(row.get("Purchase_Order_ID")) not in purchase_order_ids:
            add_report("Goods_Received", excel_row, "Purchase_Order_ID", row.get("Purchase_Order_ID"), "PO reference missing", "PO must exist in Purchase_Orders.")
        if not is_number(row.get("Receipt_Amount_Local", "")):
            add_report("Goods_Received", excel_row, "Receipt_Amount_Local", row.get("Receipt_Amount_Local"), "Non-numeric receipt amount", "Ensure numeric format.")
        if pd.isna(parse_date(row.get("Receipt_Date"))):
            add_report("Goods_Received", excel_row, "Receipt_Date", row.get("Receipt_Date"), "Invalid date", "Fix to valid date format.")

# 3. Invoices Received
if not inv.empty:
    for idx, row in inv.iterrows():
        excel_row = idx + 2
        if str(row.get("Supplier_Account_ID")) not in supplier_ids:
            add_report("Invoices_Received", excel_row, "Supplier_Account_ID", row.get("Supplier_Account_ID"), "Unknown supplier", "Supplier must exist in Supplier_Listing.")
        if str(row.get("Purchase_Order_ID")) not in purchase_order_ids:
            add_report("Invoices_Received", excel_row, "Purchase_Order_ID", row.get("Purchase_Order_ID"), "Unknown PO", "PO must exist in Purchase_Orders.")
        if not is_number(row.get("Invoice_Amount", "")):
            add_report("Invoices_Received", excel_row, "Invoice_Amount", row.get("Invoice_Amount"), "Non-numeric amount", "Convert to numeric value.")
        if pd.isna(parse_date(row.get("Invoice_Date"))):
            add_report("Invoices_Received", excel_row, "Invoice_Date", row.get("Invoice_Date"), "Invalid date", "Fix date format.")

# 4. Cash Payments
if not pay.empty:
    for idx, row in pay.iterrows():
        excel_row = idx + 2
        pt = str(row.get("Payment_Type", "")).lower()
        if pt not in ALLOWED_PAYMENT_TYPE:
            add_report("Cash_Payments", excel_row, "Payment_Type", row.get("Payment_Type"), "Invalid payment type", f"Allowed: {ALLOWED_PAYMENT_TYPE}")
        ps = str(row.get("Posting_Status", "")).lower()
        if ps not in ALLOWED_POSTING_STATUS:
            add_report("Cash_Payments", excel_row, "Posting_Status", row.get("Posting_Status"), "Invalid posting status", f"Allowed: {ALLOWED_POSTING_STATUS}")
        if not is_number(row.get("Payment_Amount", "")):
            add_report("Cash_Payments", excel_row, "Payment_Amount", row.get("Payment_Amount"), "Non-numeric amount", "Convert to numeric value.")
        if pd.isna(parse_date(row.get("Payment_Date"))):
            add_report("Cash_Payments", excel_row, "Payment_Date", row.get("Payment_Date"), "Invalid date", "Fix to valid date format.")

# 5. PA Cash Application
if not app.empty:
    for idx, row in app.iterrows():
        excel_row = idx + 2
        if str(row.get("Payment_ID")) not in pay["Payment_ID"].astype(str).values:
            add_report("PA_Cash_Application", excel_row, "Payment_ID", row.get("Payment_ID"), "Unknown payment", "Payment_ID must exist in Cash_Payments.")
        if str(row.get("Invoice_ID")) not in invoice_ids:
            add_report("PA_Cash_Application", excel_row, "Invoice_ID", row.get("Invoice_ID"), "Unknown invoice", "Invoice_ID must exist in Invoices_Received.")
        if not is_number(row.get("AP_Application_Amount", "")):
            add_report("PA_Cash_Application", excel_row, "AP_Application_Amount", row.get("AP_Application_Amount"), "Invalid amount", "Convert to numeric value.")

# 6. AP Adjustments
if not adj.empty:
    for idx, row in adj.iterrows():
        excel_row = idx + 2
        if not is_number(row.get("Adjustment_Amount", "")):
            add_report("AP_Adjustments", excel_row, "Adjustment_Amount", row.get("Adjustment_Amount"), "Invalid amount", "Fix numeric format.")
        if str(row.get("Supplier_Account_ID")) not in supplier_ids:
            add_report("AP_Adjustments", excel_row, "Supplier_Account_ID", row.get("Supplier_Account_ID"), "Unknown supplier", "Supplier must exist in Supplier_Listing.")

# 7. User Listing
if not ul.empty and 'User_ID' in ul.columns:
    dups = ul[ul['User_ID'].duplicated(keep=False)]
    for idx, row in dups.iterrows():
        add_report("User_Listing", idx+2, "User_ID", row['User_ID'], "Duplicate user", "Ensure unique User_ID values.")

# --- Write Output ---
report_df = pd.DataFrame(report, columns=["Record","SheetName","Field/Attribute","Value","Symptom","Recommendation"])

with pd.ExcelWriter(OUTPUT, engine='openpyxl') as w:
    for name, df in sheets.items():
        df.to_excel(w, sheet_name=name, index=False)
    report_df.to_excel(w, sheet_name="Validation_Report", index=False)

print("✅ Validation complete. Issues found:", len(report_df))
print("📁 Output saved to:", OUTPUT)
