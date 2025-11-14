# validate_10-1_O2C.py
import pandas as pd
from pathlib import Path

# === Input / Output files ===
INPUT = "10-1 O2C Data.xlsx"
OUTPUT = "10-1 O2C Data_validated.xlsx"

# === Helper Functions ===
def is_number(v):
    try:
        if pd.isna(v):
            return False
        float(str(v).replace(",", ""))
        return True
    except:
        return False

def parse_date(v):
    try:
        return pd.to_datetime(v, errors="coerce")
    except:
        return pd.NaT

def parse_time(v):
    try:
        t = pd.to_datetime(v, errors="coerce")
        if pd.isna(t):
            return pd.NaT
        return t.time()
    except:
        return pd.NaT

# === Allowed Values ===
ALLOWED_RECEIPT_TYPE = {"check", "cash", "transfer"}
ALLOWED_POSTING_STATUS = {"posted", "pending", "reversed"}

# === Load Workbook ===
xls = pd.ExcelFile(INPUT)
sheets = {name: xls.parse(name, dtype=str) for name in xls.sheet_names}

report = []  # Collect validation issues

# === Expected Columns per Sheet ===
expected = {
    "Sales_Orders": [
        "Sales_Order_ID","Sales_Order_Date","Customer_Account_ID","Sales_Order_Amount",
        "Entered_By","Entered_Date","Entered_Time","Approved_By","Approved_Date",
        "Approved_Time","Last_Modified_By","Last_Modified_Date","Last_Modified_Time"
    ],
    "Shipments_Made": [
        "Shipment_ID","Shipment_Date","Shipping_Document_ID","Sales_Order_ID",
        "Sales_Order_Date","Entered_By","Entered_Date","Entered_Time","Shipping_Amount_Local"
    ],
    "Invoices_Generated": [
        "Invoice_ID","Invoice_Date","Invoice_Due_Date","Sales_Order_ID","Entered_By",
        "Entered_Date","Entered_Time","Invoice_Amount"
    ],
    "Cash_Received": [
        "Receipt_ID","Receipt_Date","Invoice_ID","Receipt_Type","Receipt_Amount",
        "Posting_Status","Entered_By","Entered_Date","Entered_Time"
    ],
    "Customer_Master": [
        "Active_Date","Inactive_Date","Transaction_Credit_Limit","Overall_Credit_Limit",
        "Terms_Discount_Percentage","Terms_Discount_Days","Terms_Due_Days"
    ],
    "User_Listing": [
        "User_ID","User_Active_Status","First_Name","Last_Name","Department",
        "Role_Responsibility","Entered_By","Entered_Date","Entered_Time"
    ],
    "AR_Adjustments": [
        "Adjustment_ID","Adjustment_Type","Invoice_ID","Adjustment_Date",
        "Adjustment_Amount","Entered_By","Entered_Date","Entered_Time",
        "Approved_By","Approved_Date","Approved_Time","Last_Modified_By",
        "Last_Modified_Date","Last_Modified_Time"
    ]
}

# === Utility to Add Validation Record ===
def add_report(sheet, excel_row, field, value, symptom, recommendation):
    report.append({
        "Record": excel_row,
        "SheetName": sheet,
        "Field/Attribute": field,
        "Value": value,
        "Symptom": symptom,
        "Recommendation": recommendation
    })

# === Schema Check ===
for sname, expected_cols in expected.items():
    if sname not in sheets:
        add_report(sname, "", "", "", "Sheet missing", f"Expected sheet {sname} missing")
        continue
    df = sheets[sname]
    existing_lower = [c.lower() for c in df.columns]
    for c in expected_cols:
        if c.lower() not in existing_lower:
            add_report(sname, "", c, "", "Missing column", f"Expected column '{c}' not found")

# === Reference Sets ===
so = sheets.get("Sales_Orders", pd.DataFrame())
sm = sheets.get("Shipments_Made", pd.DataFrame())
ig = sheets.get("Invoices_Generated", pd.DataFrame())
cr = sheets.get("Cash_Received", pd.DataFrame())
cm = sheets.get("Customer_Master", pd.DataFrame())
ul = sheets.get("User_Listing", pd.DataFrame())
ar = sheets.get("AR_Adjustments", pd.DataFrame())

sales_order_ids = set(so.get("Sales_Order_ID", pd.Series()).dropna().astype(str))
invoice_ids = set(ig.get("Invoice_ID", pd.Series()).dropna().astype(str))
user_ids = set(ul.get("User_ID", pd.Series()).dropna().astype(str))

# === SALES_ORDERS Checks ===
if not so.empty:
    for idx, row in so.iterrows():
        excel_row = idx + 2
        if not is_number(row.get("Sales_Order_Amount")):
            add_report("Sales_Orders", excel_row, "Sales_Order_Amount", row.get("Sales_Order_Amount"),
                       "Non-numeric amount", "Convert to number")
        if pd.isna(parse_date(row.get("Sales_Order_Date"))):
            add_report("Sales_Orders", excel_row, "Sales_Order_Date", row.get("Sales_Order_Date"),
                       "Invalid date", "Use YYYY-MM-DD")
        for usercol in ["Entered_By", "Approved_By", "Last_Modified_By"]:
            uid = str(row.get(usercol, "")).strip()
            if uid and uid not in user_ids:
                add_report("Sales_Orders", excel_row, usercol, uid, "Invalid user ID",
                           "User not found in User_Listing")

# === SHIPMENTS_MADE Checks ===
if not sm.empty:
    for idx, row in sm.iterrows():
        excel_row = idx + 2
        if row.get("Sales_Order_ID") not in sales_order_ids:
            add_report("Shipments_Made", excel_row, "Sales_Order_ID", row.get("Sales_Order_ID"),
                       "Invalid reference", "Sales_Order_ID not found in Sales_Orders")
        if pd.isna(parse_date(row.get("Shipment_Date"))):
            add_report("Shipments_Made", excel_row, "Shipment_Date", row.get("Shipment_Date"),
                       "Invalid date", "Reformat to YYYY-MM-DD")

# === INVOICES_GENERATED Checks ===
if not ig.empty:
    for idx, row in ig.iterrows():
        excel_row = idx + 2
        if row.get("Sales_Order_ID") not in sales_order_ids:
            add_report("Invoices_Generated", excel_row, "Sales_Order_ID", row.get("Sales_Order_ID"),
                       "Invalid reference", "Sales_Order_ID not found in Sales_Orders")
        if not is_number(row.get("Invoice_Amount")):
            add_report("Invoices_Generated", excel_row, "Invoice_Amount", row.get("Invoice_Amount"),
                       "Non-numeric", "Convert to numeric")

# === CASH_RECEIVED Checks ===
if not cr.empty:
    for idx, row in cr.iterrows():
        excel_row = idx + 2
        if row.get("Invoice_ID") not in invoice_ids:
            add_report("Cash_Received", excel_row, "Invoice_ID", row.get("Invoice_ID"),
                       "Invalid reference", "Invoice_ID not found in Invoices_Generated")
        if str(row.get("Receipt_Type", "")).lower() not in ALLOWED_RECEIPT_TYPE:
            add_report("Cash_Received", excel_row, "Receipt_Type", row.get("Receipt_Type"),
                       "Invalid type", f"Must be one of {ALLOWED_RECEIPT_TYPE}")
        if str(row.get("Posting_Status", "")).lower() not in ALLOWED_POSTING_STATUS:
            add_report("Cash_Received", excel_row, "Posting_Status", row.get("Posting_Status"),
                       "Invalid status", f"Must be one of {ALLOWED_POSTING_STATUS}")

# === AR_ADJUSTMENTS Checks ===
if not ar.empty:
    for idx, row in ar.iterrows():
        excel_row = idx + 2
        if row.get("Invoice_ID") not in invoice_ids:
            add_report("AR_Adjustments", excel_row, "Invoice_ID", row.get("Invoice_ID"),
                       "Invalid reference", "Invoice_ID not found in Invoices_Generated")

# === USER_LISTING Duplicate IDs ===
if not ul.empty and "User_ID" in ul.columns:
    dup = ul[ul["User_ID"].duplicated(keep=False)]
    for i, uid in dup["User_ID"].items():
        add_report("User_Listing", i+2, "User_ID", uid, "Duplicate User_ID", "Remove duplicate")

# === Create Report DataFrame ===
report_df = pd.DataFrame(report, columns=[
    "Record", "SheetName", "Field/Attribute", "Value", "Symptom", "Recommendation"
])

# === Add Excel-like Validation Formulas ===
report_df["Validation_Formula"] = ""
for i, row in report_df.iterrows():
    field = str(row["Field/Attribute"]).lower()
    if "date" in field:
        report_df.loc[i, "Validation_Formula"] = '=IF(ISDATE(D2),"OK","Invalid Date")'
    elif "amount" in field:
        report_df.loc[i, "Validation_Formula"] = '=IF(ISNUMBER(D2),"OK","Invalid Amount")'
    elif "id" in field:
        report_df.loc[i, "Validation_Formula"] = '=IF(LEN(D2)>0,"OK","Missing ID")'
    elif "type" in field:
        report_df.loc[i, "Validation_Formula"] = '=IF(OR(D2="cash",D2="check",D2="transfer"),"OK","Invalid Type")'
    elif "status" in field:
        report_df.loc[i, "Validation_Formula"] = '=IF(OR(D2="posted",D2="pending",D2="reversed"),"OK","Invalid Status")'
    else:
        report_df.loc[i, "Validation_Formula"] = '=IF(D2<>"","Check","Missing")'

# === Create Summary Sheet ===
summary = pd.DataFrame(report_df["SheetName"].value_counts()).reset_index()
summary.columns = ["SheetName", "Error_Count"]

# === Save Output Workbook ===
with pd.ExcelWriter(OUTPUT, engine="openpyxl") as w:
    for name, df in sheets.items():
        df.to_excel(w, sheet_name=name, index=False)
    summary.to_excel(w, sheet_name="Summary", index=False)
    report_df.to_excel(w, sheet_name="Validation_Report", index=False)

print(f"✅ Validation complete! Found {len(report_df)} issues.")
print(f"📁 Output saved to: {OUTPUT}")
