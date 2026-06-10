from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule, FormulaRule
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from io import StringIO
import pandas as pd

# ── CONFIG ──────────────────────────────────────────────────────────────────
AS_OF_DATE = date(2026, 6, 9)
OUTPUT_PATH = r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_test1_MedRoute_AR_Aging_2026-06-09_v2.xlsx"

AUDIT_LOG = []

def log(event_type, detail):
    AUDIT_LOG.append((datetime.now().strftime("%Y-%m-%d %H:%M:%S"), event_type, detail))

# ── STYLES ───────────────────────────────────────────────────────────────────
BLUE   = "FF0000FF"
BLACK  = "FF000000"
GREEN  = "FF008000"
GREY   = "FFD9D9D9"
RED    = "FFFF0000"
ORANGE = "FFFFA500"
YELLOW = "FFFFFF00"
WHITE  = "FFFFFFFF"

ACCT_FMT = '$#,##0.00;($#,##0.00);-'
DATE_FMT  = 'MM/DD/YYYY'

def hdr_font(color=BLACK):   return Font(name="Arial", size=11, bold=True, color=color)
def data_font(color=BLACK):  return Font(name="Arial", size=11, color=color)
def small_font(color=BLACK): return Font(name="Arial", size=10, color=color)
def fill(hex_color):         return PatternFill("solid", start_color=hex_color, fgColor=hex_color)
def center():                return Alignment(horizontal="center", vertical="center")
def left():                  return Alignment(horizontal="left", vertical="center")
def right():                 return Alignment(horizontal="right", vertical="center")

thin = Side(style="thin", color="FFD9D9D9")
def border(): return Border(left=thin, right=thin, top=thin, bottom=thin)

# ── STEP 1: PARSE INPUT ───────────────────────────────────────────────────────
RAW = """MedRoute Distributors Inc.
Open Invoices
As of June 09, 2026

Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
Apollo Hospital Group,Invoice,03/01/2026,INV-1041,03/31/2026,48500.00,48500.00,N
Apollo Hospital Group,Invoice,04/15/2026,INV-1067,05/15/2026,31200.00,31200.00,N
Apollo Hospital Group,Invoice,05/20/2026,INV-1089,06/19/2026,27800.00,27800.00,N
Sunrise Pharmacy Chain,Invoice,01/10/2026,INV-1003,02/09/2026,62400.00,62400.00,N
Sunrise Pharmacy Chain,Invoice,02/28/2026,INV-1022,03/30/2026,19750.00,19750.00,N
Sunrise Pharmacy Chain,Invoice,05/01/2026,INV-1078,05/31/2026,44100.00,44100.00,N
City Care Clinics,Invoice,04/01/2026,INV-1055,05/01/2026,11300.00,11300.00,N
City Care Clinics,Invoice,05/10/2026,INV-1083,06/09/2026,8900.00,8900.00,N
HealthPlus Retail Pharmacy,Invoice,12/15/2025,INV-0971,01/14/2026,73200.00,73200.00,N
HealthPlus Retail Pharmacy,Invoice,02/01/2026,INV-1014,03/03/2026,38600.00,38600.00,N
HealthPlus Retail Pharmacy,Invoice,05/25/2026,INV-1092,06/24/2026,16400.00,16400.00,N
Meridian Medical Center,Invoice,03/15/2026,INV-1048,04/14/2026,55000.00,55000.00,N
Meridian Medical Center,Invoice,04/20/2026,INV-1071,05/20/2026,29300.00,29300.00,N
Meridian Medical Center,Invoice,01/25/2026,INV-1009,02/24/2026,41800.00,41800.00,N
Meridian Medical Center,Invoice,05/05/2026,INV-1080,06/04/2026,18500.00,18500.00,N"""

lines = RAW.strip().split("\n")
company_name = lines[0].strip()

# Detect header row by content (not position)
MANDATORY = {"customer", "due date", "open balance"}
header_row_idx = None
for i, line in enumerate(lines):
    cols = [c.strip().lower() for c in line.split(",")]
    if all(any(m in c for c in cols) for m in MANDATORY):
        header_row_idx = i
        break

assert header_row_idx is not None, "Could not find header row"
log("REPORT_GENERATED", f"Header row detected at line {header_row_idx + 1}")

csv_body = "\n".join(lines[header_row_idx:])
df = pd.read_csv(StringIO(csv_body))

# Column mapping — canonical names
COL_MAP = {
    "customer": ["customer", "client", "customer name", "client name"],
    "due date": ["due date", "due", "payment due date", "payment date"],
    "open balance": ["open balance", "balance due", "outstanding balance", "balance"],
    "num": ["num", "invoice #", "invoice number", "number", "inv #"],
    "date": ["date", "invoice date", "transaction date"],
    "type": ["type", "transaction type"],
    "amount": ["amount", "invoice amount", "total", "gross amount"],
    "disputed": ["disputed", "dispute", "status", "in dispute"],
}

col_actual = {c.lower().strip(): c for c in df.columns}
resolved = {}
for canonical, variants in COL_MAP.items():
    for v in variants:
        if v in col_actual:
            actual = col_actual[v]
            if v != canonical:
                log("COLUMN_MAPPED", f"'{actual}' mapped to canonical '{canonical}'")
            resolved[canonical] = actual
            break
    if canonical not in resolved:
        if canonical in MANDATORY:
            raise ValueError(f"Mandatory column '{canonical}' not found. Accepted: {COL_MAP[canonical]}")
        else:
            log("COLUMN_ABSENT", f"Optional column '{canonical}' not found in input")

has_disputed = "disputed" in resolved

# Build clean dataframe
df["_customer"]  = df[resolved["customer"]]
df["_num"]       = df[resolved["num"]] if "num" in resolved else ""
df["_inv_date"]  = pd.to_datetime(df[resolved["date"]]) if "date" in resolved else None
df["_due_date"]  = pd.to_datetime(df[resolved["due date"]])
df["_amount"]    = df[resolved["amount"]].astype(float) if "amount" in resolved else 0.0
df["_open_bal"]  = df[resolved["open balance"]].astype(float)
df["_disputed"]  = df[resolved["disputed"]].str.strip().str.upper() if has_disputed else "N"

# ── STEP 2: CALCULATE AGING ───────────────────────────────────────────────────
as_of_ts = pd.Timestamp(AS_OF_DATE)
df["_days"] = (as_of_ts - df["_due_date"]).dt.days

def bucket(days, bal):
    if days <= 0:   return (bal, 0, 0, 0, 0, 0)
    if days <= 30:  return (0, bal, 0, 0, 0, 0)
    if days <= 60:  return (0, 0, bal, 0, 0, 0)
    if days <= 90:  return (0, 0, 0, bal, 0, 0)
    if days < 120:  return (0, 0, 0, 0, bal, 0)
    return              (0, 0, 0, 0, 0, bal)

buckets = df.apply(lambda r: bucket(r["_days"], r["_open_bal"]), axis=1, result_type="expand")
buckets.columns = ["_cur", "_30", "_60", "_90", "_120", "_120p"]
df = pd.concat([df, buckets], axis=1)

# Totals check
bucket_total = df[["_cur","_30","_60","_90","_120","_120p"]].sum().sum()
ob_total     = df["_open_bal"].sum()
variance     = round(bucket_total - ob_total, 2)
if variance != 0:
    log("VARIANCE_DETECTED", f"Bucket total ${bucket_total:,.2f} ≠ Open Balance sum ${ob_total:,.2f}. Variance: ${variance:,.2f}")

# ── BUILD WORKBOOK ─────────────────────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)

BUCKETS = ["Current", "1-30", "31-60", "61-90", "91-120", "120+"]

# ════════════════════════════════════════════════════════════════════
# TAB 1: Inputs
# ════════════════════════════════════════════════════════════════════
ws_in = wb.create_sheet("Inputs")
ws_in.sheet_properties.tabColor = "808080"

ws_in["A1"] = "Company:"
ws_in["B1"] = company_name
ws_in["B1"].font = Font(name="Arial", size=11, color=BLUE)

ws_in["A2"] = "As of Date:"
ws_in["B2"] = AS_OF_DATE
ws_in["B2"].font = Font(name="Arial", size=11, color=BLUE)
ws_in["B2"].number_format = DATE_FMT
# Named ranges dropped — use direct cell reference Inputs!$B$2 everywhere
# Avoids circular reference errors from openpyxl named range resolution

for cell in ["A1", "A2"]:
    ws_in[cell].font = hdr_font()

ws_in.append([])  # blank row

raw_headers = list(df.columns[:8])  # original QB columns
orig_cols = [resolved.get(k, k) for k in ["customer","num","date","due date","amount","open balance","disputed"]]

# Write raw data header
raw_header_row = 4
for col_i, h in enumerate(["Customer","Num","Invoice Date","Due Date","Amount","Open Balance","Disputed"], 1):
    c = ws_in.cell(row=raw_header_row, column=col_i, value=h)
    c.font = hdr_font()
    c.fill = fill(GREY)
    c.alignment = center()

for row_i, (_, row) in enumerate(df.iterrows(), raw_header_row + 1):
    ws_in.cell(row=row_i, column=1, value=str(row["_customer"])).font = data_font()
    ws_in.cell(row=row_i, column=2, value=str(row["_num"])).font = data_font()
    c = ws_in.cell(row=row_i, column=3, value=row["_inv_date"].date() if row["_inv_date"] else "")
    c.number_format = DATE_FMT; c.font = data_font()
    c = ws_in.cell(row=row_i, column=4, value=row["_due_date"].date())
    c.number_format = DATE_FMT; c.font = data_font()
    c = ws_in.cell(row=row_i, column=5, value=row["_amount"])
    c.number_format = ACCT_FMT; c.font = data_font()
    c = ws_in.cell(row=row_i, column=6, value=row["_open_bal"])
    c.number_format = ACCT_FMT; c.font = data_font()
    ws_in.cell(row=row_i, column=7, value=str(row["_disputed"])).font = data_font()

ws_in.column_dimensions["A"].width = 28
ws_in.column_dimensions["B"].width = 28
for col in ["C","D"]: ws_in.column_dimensions[col].width = 13
for col in ["E","F"]: ws_in.column_dimensions[col].width = 16
ws_in.column_dimensions["G"].width = 10

# ════════════════════════════════════════════════════════════════════
# TAB 2: Aging Detail
# ════════════════════════════════════════════════════════════════════
ws_ag = wb.create_sheet("Aging Detail")
ws_ag.sheet_properties.tabColor = "0000FF"

ag_headers = ["Customer","Num","Invoice Date","Due Date","Original Amount",
              "Open Balance","Days Past Due","Current","1-30","31-60","61-90","91-120","120+","Disputed"]
for col_i, h in enumerate(ag_headers, 1):
    c = ws_ag.cell(row=1, column=col_i, value=h)
    c.font = hdr_font(); c.fill = fill(GREY); c.alignment = center()

DATA_START = 2
for row_i, (_, row) in enumerate(df.iterrows(), DATA_START):
    r = row_i
    ws_ag.cell(r, 1, str(row["_customer"])).font = data_font()
    ws_ag.cell(r, 2, str(row["_num"])).font = data_font()
    c = ws_ag.cell(r, 3, row["_inv_date"].date() if row["_inv_date"] else "")
    c.number_format = DATE_FMT; c.font = data_font()
    c = ws_ag.cell(r, 4, row["_due_date"].date())
    c.number_format = DATE_FMT; c.font = data_font()
    c = ws_ag.cell(r, 5, row["_amount"])
    c.number_format = ACCT_FMT; c.font = data_font()
    c = ws_ag.cell(r, 6, row["_open_bal"])
    c.number_format = ACCT_FMT; c.font = data_font()
    # Days past due — formula referencing As_Of_Date named range
    c = ws_ag.cell(r, 7, f"=MAX(0,Inputs!$B$2-D{r})")
    c.font = data_font()
    # Bucket formulas
    for col_i, (bcol, lo, hi, strict_hi) in enumerate([
        (8,  None, 0,   False),   # Current:  days<=0
        (9,  1,    30,  False),   # 1-30
        (10, 31,   60,  False),   # 31-60
        (11, 61,   90,  False),   # 61-90
        (12, 91,   119, False),   # 91-120 (strict <120)
        (13, 120,  None,False),   # 120+
    ], 8):
        if col_i == 8:
            formula = f"=IF(G{r}<=0,F{r},0)"
        elif col_i == 13:
            formula = f"=IF(G{r}>=120,F{r},0)"
        elif col_i == 12:
            formula = f"=IF(AND(G{r}>=91,G{r}<120),F{r},0)"
        else:
            lo_val = [1,31,61][col_i-9]
            hi_val = [30,60,90][col_i-9]
            formula = f"=IF(AND(G{r}>={lo_val},G{r}<={hi_val}),F{r},0)"
        c = ws_ag.cell(r, col_i, formula)
        c.number_format = ACCT_FMT; c.font = data_font()
    ws_ag.cell(r, 14, str(row["_disputed"])).font = data_font()

last_data = DATA_START + len(df) - 1

# Conditional formatting — use FormulaRule so it's engine-driven not static
red_fill   = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")
orange_fill = PatternFill(start_color="FFFFD580", end_color="FFFFD580", fill_type="solid")

ag_range = f"A{DATA_START}:N{last_data}"
ws_ag.conditional_formatting.add(ag_range,
    FormulaRule(formula=[f"$G{DATA_START}>=120"], fill=red_fill))
ws_ag.conditional_formatting.add(ag_range,
    FormulaRule(formula=[f"AND($G{DATA_START}>=91,$G{DATA_START}<120)"], fill=orange_fill))

ws_ag.freeze_panes = "A2"
ws_ag.column_dimensions["A"].width = 28
ws_ag.column_dimensions["B"].width = 12
for col in ["C","D"]: ws_ag.column_dimensions[col].width = 13
for col in ["E","F"]: ws_ag.column_dimensions[col].width = 16
ws_ag.column_dimensions["G"].width = 14
for col in ["H","I","J","K","L","M"]: ws_ag.column_dimensions[col].width = 12
ws_ag.column_dimensions["N"].width = 10

# ════════════════════════════════════════════════════════════════════
# TAB 3: Summary
# ════════════════════════════════════════════════════════════════════
ws_sm = wb.create_sheet("Summary")
ws_sm.sheet_properties.tabColor = "008000"

# Title
ws_sm["A1"] = company_name
ws_sm["A1"].font = Font(name="Arial", size=13, bold=True, color=BLACK)
ws_sm["A2"] = "AR Aging Summary"
ws_sm["A2"].font = Font(name="Arial", size=11, bold=True, color=BLACK)
ws_sm["A3"] = f"=TEXT(Inputs!$B$2,\"As of MMMM DD, YYYY\")"
ws_sm["A3"].font = Font(name="Arial", size=10, color=BLACK)

sm_headers = ["Customer","Current","1-30","31-60","61-90","91-120","120+","Total AR"]
for col_i, h in enumerate(sm_headers, 1):
    c = ws_sm.cell(row=5, column=col_i, value=h)
    c.font = hdr_font(); c.fill = fill(GREY); c.alignment = center()

customers = df["_customer"].unique().tolist()
bucket_cols_ag = {"Current":8,"1-30":9,"31-60":10,"61-90":11,"91-120":12,"120+":13}

sm_row = 6
customer_rows = {}
for cust in customers:
    ws_sm.cell(sm_row, 1, cust).font = data_font(GREEN)
    for b_i, b in enumerate(BUCKETS, 2):
        ag_col = get_column_letter(bucket_cols_ag[b])
        formula = f"=SUMIF('Aging Detail'!A:{ag_col[0]}A,A{sm_row},'Aging Detail'!{ag_col}:{ag_col})"
        # Cleaner explicit SUMIF
        formula = f"=SUMIF('Aging Detail'!$A$2:$A${last_data},A{sm_row},'Aging Detail'!${get_column_letter(bucket_cols_ag[b])}$2:${get_column_letter(bucket_cols_ag[b])}${last_data})"
        c = ws_sm.cell(sm_row, b_i, formula)
        c.number_format = ACCT_FMT; c.font = data_font(GREEN)
    # Total AR = sum of buckets for this row
    c = ws_sm.cell(sm_row, 8, f"=SUM(B{sm_row}:G{sm_row})")
    c.number_format = ACCT_FMT; c.font = data_font(GREEN)
    customer_rows[cust] = sm_row
    sm_row += 1

# Grand total row
gt_row = sm_row
ws_sm.cell(gt_row, 1, "Grand Total").font = hdr_font()
for col_i in range(2, 9):
    col_l = get_column_letter(col_i)
    c = ws_sm.cell(gt_row, col_i, f"=SUM({col_l}6:{col_l}{gt_row-1})")
    c.number_format = ACCT_FMT; c.font = hdr_font()
sm_row += 2

# Disputed section — only render if there are actual disputed rows
disputed_df = df[df["_disputed"] == "Y"] if has_disputed else pd.DataFrame()
if has_disputed and len(disputed_df) == 0:
    log("COLUMN_ABSENT", "Disputed column present but 0 disputed invoices found — section omitted")

if has_disputed and len(disputed_df) > 0:
    ws_sm.cell(sm_row, 1, "Disputed Invoices").font = hdr_font()
    sm_row += 1
    disp_headers = ["Customer","Num","Due Date","Bucket","Open Balance"]
    for col_i, h in enumerate(disp_headers, 1):
        c = ws_sm.cell(sm_row, col_i, h)
        c.font = hdr_font(); c.fill = fill(GREY); c.alignment = center()
    sm_row += 1
    disp_start = sm_row
    for _, row in disputed_df.iterrows():
        days = row["_days"]
        if days <= 0:   b = "Current"
        elif days <= 30: b = "1-30"
        elif days <= 60: b = "31-60"
        elif days <= 90: b = "61-90"
        elif days < 120: b = "91-120"
        else:            b = "120+"
        ws_sm.cell(sm_row, 1, str(row["_customer"])).font = data_font()
        ws_sm.cell(sm_row, 2, str(row["_num"])).font = data_font()
        c = ws_sm.cell(sm_row, 3, row["_due_date"].date())
        c.number_format = DATE_FMT; c.font = data_font()
        ws_sm.cell(sm_row, 4, b).font = data_font()
        c = ws_sm.cell(sm_row, 5, row["_open_bal"])
        c.number_format = ACCT_FMT; c.font = data_font()
        sm_row += 1
    # Disputed subtotal
    disp_end = sm_row - 1
    ws_sm.cell(sm_row, 1, "Total Disputed").font = hdr_font()
    c = ws_sm.cell(sm_row, 5, f"=SUM(E{disp_start}:E{disp_end})")
    c.number_format = ACCT_FMT; c.font = hdr_font()
    sm_row += 2

# Variance row
var_row = sm_row
ws_sm.cell(var_row, 1, "Variance Check").font = hdr_font()
variance_formula = f"=H{gt_row}-SUM('Aging Detail'!$F$2:$F${last_data})"
c = ws_sm.cell(var_row, 2, variance_formula)
c.number_format = ACCT_FMT; c.font = hdr_font()

red_var_fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")
ws_sm.conditional_formatting.add(f"B{var_row}",
    FormulaRule(formula=[f"B{var_row}<>0"], fill=red_var_fill))

ws_sm.freeze_panes = "A6"
ws_sm.column_dimensions["A"].width = 28
for col in ["B","C","D","E","F","G","H"]: ws_sm.column_dimensions[col].width = 16

# ════════════════════════════════════════════════════════════════════
# TAB 4: Audit Log
# ════════════════════════════════════════════════════════════════════
log("REPORT_GENERATED",
    f"Company: {company_name} | As-Of: {AS_OF_DATE} | "
    f"Invoices processed: {len(df)} | Total AR: ${ob_total:,.2f}")

ws_al = wb.create_sheet("Audit Log")
ws_al.sheet_properties.tabColor = "FFFF00"

al_headers = ["Timestamp","Event Type","Detail"]
for col_i, h in enumerate(al_headers, 1):
    c = ws_al.cell(row=1, column=col_i, value=h)
    c.font = hdr_font(); c.fill = fill(GREY); c.alignment = center()

for row_i, (ts, ev, det) in enumerate(AUDIT_LOG, 2):
    ws_al.cell(row_i, 1, ts).font  = small_font()
    ws_al.cell(row_i, 2, ev).font  = small_font()
    ws_al.cell(row_i, 3, det).font = small_font()

ws_al.column_dimensions["A"].width = 22
ws_al.column_dimensions["B"].width = 22
ws_al.column_dimensions["C"].width = 80

# ── SAVE ──────────────────────────────────────────────────────────────────────
wb.save(OUTPUT_PATH)
print(f"\nAR aging report generated for {company_name}")
print(f"{len(df)} invoices processed | Total AR: ${ob_total:,.2f}")
print(f"\nTake a look at the Excel sheet here:\n{OUTPUT_PATH}")
if variance != 0:
    print(f"\n⚠ WARNING: Totals do not tie. Variance: ${variance:,.2f}. Check Summary tab.")
print(f"\nAudit Log entries: {len(AUDIT_LOG)}")
for ts, ev, det in AUDIT_LOG:
    print(f"  [{ev}] {det}")
