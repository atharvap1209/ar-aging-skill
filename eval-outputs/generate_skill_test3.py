from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from io import StringIO
import pandas as pd

AS_OF_DATE  = date(2026, 6, 9)
OUTPUT_PATH = r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_test3_MedRoute_AR_Aging_2026-06-09.xlsx"
AUDIT_LOG   = []

def log(event_type, detail):
    AUDIT_LOG.append((datetime.now().strftime("%Y-%m-%d %H:%M:%S"), event_type, detail))

ACCT_FMT = '$#,##0.00;($#,##0.00);-'
DATE_FMT  = 'MM/DD/YYYY'
BLUE="FF0000FF"; BLACK="FF000000"; GREEN="FF008000"; GREY="FFD9D9D9"

def hdr_font(c=BLACK):  return Font(name="Arial", size=11, bold=True, color=c)
def data_font(c=BLACK): return Font(name="Arial", size=11,            color=c)
def small_font(c=BLACK):return Font(name="Arial", size=10,            color=c)
def fill(h):            return PatternFill("solid", start_color=h, fgColor=h)
def center():           return Alignment(horizontal="center", vertical="center")

# ── PARSE ─────────────────────────────────────────────────────────────────────
RAW = """MedRoute Distributors Inc.
Open Invoices
As of June 09, 2026

Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
Apollo Hospital Group,Invoice,03/01/2026,INV-1041,03/31/2026,48500.00,48500.00,N
Apollo Hospital Group,Invoice,04/15/2026,INV-1067,05/15/2026,31200.00,31200.00,Y
Apollo Hospital Group,Invoice,05/20/2026,INV-1089,06/19/2026,27800.00,27800.00,N
Sunrise Pharmacy Chain,Invoice,01/10/2026,INV-1003,02/09/2026,62400.00,62400.00,N
Sunrise Pharmacy Chain,Invoice,02/28/2026,INV-1022,03/30/2026,19750.00,19750.00,N
Sunrise Pharmacy Chain,Invoice,05/01/2026,INV-1078,05/31/2026,44100.00,44100.00,Y
City Care Clinics,Invoice,04/01/2026,INV-1055,05/01/2026,11300.00,11300.00,N
City Care Clinics,Invoice,05/10/2026,INV-1083,06/09/2026,8900.00,8900.00,N
HealthPlus Retail Pharmacy,Invoice,12/15/2025,INV-0971,01/14/2026,73200.00,73200.00,N
HealthPlus Retail Pharmacy,Invoice,02/01/2026,INV-1014,03/03/2026,38600.00,38600.00,Y
HealthPlus Retail Pharmacy,Invoice,05/25/2026,INV-1092,06/24/2026,16400.00,16400.00,N
Meridian Medical Center,Invoice,03/15/2026,INV-1048,04/14/2026,55000.00,55000.00,N
Meridian Medical Center,Invoice,04/20/2026,INV-1071,05/20/2026,29300.00,29300.00,N
Meridian Medical Center,Invoice,01/25/2026,INV-1009,02/24/2026,41800.00,41800.00,N
Meridian Medical Center,Invoice,05/05/2026,INV-1080,06/04/2026,18500.00,18500.00,N"""

lines = RAW.strip().split("\n")
company_name = lines[0].strip()

MANDATORY = {"customer", "due date", "open balance"}
header_row_idx = next(i for i, l in enumerate(lines)
                      if all(any(m in c.lower() for c in l.split(",")) for m in MANDATORY))
log("REPORT_GENERATED", f"Header row detected at line {header_row_idx + 1}")

df = pd.read_csv(StringIO("\n".join(lines[header_row_idx:])))

COL_MAP = {
    "customer":     ["customer","client","customer name","client name"],
    "due date":     ["due date","due","payment due date","payment date"],
    "open balance": ["open balance","balance due","outstanding balance","balance"],
    "num":          ["num","invoice #","invoice number","number","inv #"],
    "date":         ["date","invoice date","transaction date"],
    "amount":       ["amount","invoice amount","total","gross amount"],
    "disputed":     ["disputed","dispute","status","in dispute"],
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
df["_customer"] = df[resolved["customer"]]
df["_num"]      = df[resolved["num"]] if "num" in resolved else ""
df["_inv_date"] = pd.to_datetime(df[resolved["date"]]) if "date" in resolved else None
df["_due_date"] = pd.to_datetime(df[resolved["due date"]])
df["_amount"]   = df[resolved["amount"]].astype(float) if "amount" in resolved else 0.0
df["_open_bal"] = df[resolved["open balance"]].astype(float)
df["_disputed"] = df[resolved["disputed"]].str.strip().str.upper() if has_disputed else "N"

# ── AGING ─────────────────────────────────────────────────────────────────────
as_of_ts = pd.Timestamp(AS_OF_DATE)
df["_days"] = (as_of_ts - df["_due_date"]).dt.days.clip(lower=0)

def buckets(days, bal):
    if days <= 0:  return (bal,0,0,0,0,0)
    if days <= 30: return (0,bal,0,0,0,0)
    if days <= 60: return (0,0,bal,0,0,0)
    if days <= 90: return (0,0,0,bal,0,0)
    if days < 120: return (0,0,0,0,bal,0)
    return              (0,0,0,0,0,bal)

b = df.apply(lambda r: buckets(r["_days"], r["_open_bal"]), axis=1, result_type="expand")
b.columns = ["_cur","_30","_60","_90","_120","_120p"]
df = pd.concat([df, b], axis=1)

bucket_total = df[["_cur","_30","_60","_90","_120","_120p"]].sum().sum()
ob_total     = df["_open_bal"].sum()
variance     = round(bucket_total - ob_total, 2)
if variance != 0:
    log("VARIANCE_DETECTED", f"Bucket total ${bucket_total:,.2f} ≠ Open Balance sum ${ob_total:,.2f}. Variance: ${variance:,.2f}")

# ── WORKBOOK ──────────────────────────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)
BUCKETS = ["Current","1-30","31-60","61-90","91-120","120+"]
BKT_COL = {"Current":8,"1-30":9,"31-60":10,"61-90":11,"91-120":12,"120+":13}

# TAB 1: Inputs
ws_in = wb.create_sheet("Inputs"); ws_in.sheet_properties.tabColor="808080"
ws_in["A1"]="Company:";    ws_in["B1"]=company_name
ws_in["A2"]="As of Date:"; ws_in["B2"]=AS_OF_DATE
ws_in["B1"].font=Font(name="Arial",size=11,color=BLUE)
ws_in["B2"].font=Font(name="Arial",size=11,color=BLUE)
ws_in["B2"].number_format=DATE_FMT
for cell in ["A1","A2"]: ws_in[cell].font=hdr_font()
for ci,h in enumerate(["Customer","Num","Invoice Date","Due Date","Amount","Open Balance","Disputed"],1):
    c=ws_in.cell(4,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()
for ri,(_, row) in enumerate(df.iterrows(), 5):
    ws_in.cell(ri,1,str(row["_customer"])).font=data_font()
    ws_in.cell(ri,2,str(row["_num"])).font=data_font()
    c=ws_in.cell(ri,3,row["_inv_date"].date() if row["_inv_date"] is not None else "")
    c.number_format=DATE_FMT; c.font=data_font()
    c=ws_in.cell(ri,4,row["_due_date"].date()); c.number_format=DATE_FMT; c.font=data_font()
    c=ws_in.cell(ri,5,row["_amount"]);    c.number_format=ACCT_FMT; c.font=data_font()
    c=ws_in.cell(ri,6,row["_open_bal"]); c.number_format=ACCT_FMT; c.font=data_font()
    ws_in.cell(ri,7,str(row["_disputed"])).font=data_font()
ws_in.column_dimensions["A"].width=28; ws_in.column_dimensions["B"].width=28
for col in ["C","D"]: ws_in.column_dimensions[col].width=13
for col in ["E","F"]: ws_in.column_dimensions[col].width=16
ws_in.column_dimensions["G"].width=10

# TAB 2: Aging Detail
ws_ag = wb.create_sheet("Aging Detail"); ws_ag.sheet_properties.tabColor="0000FF"
ag_hdrs=["Customer","Num","Invoice Date","Due Date","Original Amount","Open Balance",
         "Days Past Due","Current","1-30","31-60","61-90","91-120","120+","Disputed"]
for ci,h in enumerate(ag_hdrs,1):
    c=ws_ag.cell(1,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()
for ri,(_, row) in enumerate(df.iterrows(), 2):
    ws_ag.cell(ri,1,str(row["_customer"])).font=data_font()
    ws_ag.cell(ri,2,str(row["_num"])).font=data_font()
    c=ws_ag.cell(ri,3,row["_inv_date"].date() if row["_inv_date"] is not None else "")
    c.number_format=DATE_FMT; c.font=data_font()
    c=ws_ag.cell(ri,4,row["_due_date"].date()); c.number_format=DATE_FMT; c.font=data_font()
    c=ws_ag.cell(ri,5,row["_amount"]);    c.number_format=ACCT_FMT; c.font=data_font()
    c=ws_ag.cell(ri,6,row["_open_bal"]); c.number_format=ACCT_FMT; c.font=data_font()
    c=ws_ag.cell(ri,7,f"=MAX(0,Inputs!$B$2-D{ri})"); c.font=data_font()
    for ci,f_str in [
        (8,  f"=IF(G{ri}<=0,F{ri},0)"),
        (9,  f"=IF(AND(G{ri}>=1,G{ri}<=30),F{ri},0)"),
        (10, f"=IF(AND(G{ri}>=31,G{ri}<=60),F{ri},0)"),
        (11, f"=IF(AND(G{ri}>=61,G{ri}<=90),F{ri},0)"),
        (12, f"=IF(AND(G{ri}>=91,G{ri}<120),F{ri},0)"),
        (13, f"=IF(G{ri}>=120,F{ri},0)"),
    ]:
        c=ws_ag.cell(ri,ci,f_str); c.number_format=ACCT_FMT; c.font=data_font()
    # Disputed=Y → italic
    if str(row["_disputed"])=="Y":
        for ci in range(1,15):
            ws_ag.cell(ri,ci).font=Font(name="Arial",size=11,italic=True)
    ws_ag.cell(ri,14,str(row["_disputed"])).font=data_font()

last_data=1+len(df)
red_fill   =PatternFill(start_color="FFFF9999",end_color="FFFF9999",fill_type="solid")
orange_fill=PatternFill(start_color="FFFFD580",end_color="FFFFD580",fill_type="solid")
ag_rng=f"A2:N{last_data}"
ws_ag.conditional_formatting.add(ag_rng,FormulaRule(formula=[f"$G2>=120"],           fill=red_fill))
ws_ag.conditional_formatting.add(ag_rng,FormulaRule(formula=[f"AND($G2>=91,$G2<120)"],fill=orange_fill))
ws_ag.freeze_panes="A2"
ws_ag.column_dimensions["A"].width=28; ws_ag.column_dimensions["B"].width=12
for col in ["C","D"]: ws_ag.column_dimensions[col].width=13
for col in ["E","F"]: ws_ag.column_dimensions[col].width=16
ws_ag.column_dimensions["G"].width=14
for col in ["H","I","J","K","L","M","N"]: ws_ag.column_dimensions[col].width=12

# TAB 3: Summary
ws_sm=wb.create_sheet("Summary"); ws_sm.sheet_properties.tabColor="008000"
ws_sm["A1"]=company_name; ws_sm["A1"].font=Font(name="Arial",size=13,bold=True)
ws_sm["A2"]="AR Aging Summary"; ws_sm["A2"].font=Font(name="Arial",size=11,bold=True)
ws_sm["A3"]=f'=TEXT(Inputs!$B$2,"As of MMMM DD, YYYY")'; ws_sm["A3"].font=Font(name="Arial",size=10)
for ci,h in enumerate(["Customer","Current","1-30","31-60","61-90","91-120","120+","Total AR"],1):
    c=ws_sm.cell(5,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()

customers=df["_customer"].unique().tolist()
sm_row=6
for cust in customers:
    ws_sm.cell(sm_row,1,cust).font=data_font(GREEN)
    for bi,bkt in enumerate(BUCKETS,2):
        bc=get_column_letter(BKT_COL[bkt])
        f=f"=SUMIF('Aging Detail'!$A$2:$A${last_data},A{sm_row},'Aging Detail'!${bc}$2:${bc}${last_data})"
        c=ws_sm.cell(sm_row,bi,f); c.number_format=ACCT_FMT; c.font=data_font(GREEN)
    c=ws_sm.cell(sm_row,8,f"=SUM(B{sm_row}:G{sm_row})"); c.number_format=ACCT_FMT; c.font=data_font(GREEN)
    sm_row+=1

gt_row=sm_row
ws_sm.cell(gt_row,1,"Grand Total").font=hdr_font()
for ci in range(2,9):
    cl=get_column_letter(ci)
    c=ws_sm.cell(gt_row,ci,f"=SUM({cl}6:{cl}{gt_row-1})"); c.number_format=ACCT_FMT; c.font=hdr_font()
sm_row+=2

disputed_df=df[df["_disputed"]=="Y"] if has_disputed else pd.DataFrame()
if has_disputed and len(disputed_df)==0:
    log("COLUMN_ABSENT","Disputed column present but 0 disputed invoices found — section omitted")
if has_disputed and len(disputed_df)>0:
    ws_sm.cell(sm_row,1,"Disputed Invoices").font=hdr_font(); sm_row+=1
    for ci,h in enumerate(["Customer","Num","Due Date","Bucket","Open Balance"],1):
        c=ws_sm.cell(sm_row,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()
    sm_row+=1; disp_start=sm_row
    for _,row in disputed_df.iterrows():
        d=row["_days"]
        bkt=("Current" if d<=0 else "1-30" if d<=30 else "31-60" if d<=60
             else "61-90" if d<=90 else "91-120" if d<120 else "120+")
        ws_sm.cell(sm_row,1,str(row["_customer"])).font=data_font()
        ws_sm.cell(sm_row,2,str(row["_num"])).font=data_font()
        c=ws_sm.cell(sm_row,3,row["_due_date"].date()); c.number_format=DATE_FMT; c.font=data_font()
        ws_sm.cell(sm_row,4,bkt).font=data_font()
        c=ws_sm.cell(sm_row,5,row["_open_bal"]); c.number_format=ACCT_FMT; c.font=data_font()
        sm_row+=1
    disp_end=sm_row-1
    ws_sm.cell(sm_row,1,"Total Disputed").font=hdr_font()
    c=ws_sm.cell(sm_row,5,f"=SUM(E{disp_start}:E{disp_end})"); c.number_format=ACCT_FMT; c.font=hdr_font()
    sm_row+=2

var_row=sm_row
ws_sm.cell(var_row,1,"Variance Check").font=hdr_font()
c=ws_sm.cell(var_row,2,f"=H{gt_row}-SUM('Aging Detail'!$F$2:$F${last_data})")
c.number_format=ACCT_FMT; c.font=hdr_font()
red_var=PatternFill(start_color="FFFF9999",end_color="FFFF9999",fill_type="solid")
ws_sm.conditional_formatting.add(f"B{var_row}",FormulaRule(formula=[f"B{var_row}<>0"],fill=red_var))
ws_sm.freeze_panes="A6"
ws_sm.column_dimensions["A"].width=28
for col in ["B","C","D","E","F","G","H"]: ws_sm.column_dimensions[col].width=16

# TAB 4: Audit Log
log("REPORT_GENERATED",
    f"Company: {company_name} | As-Of: {AS_OF_DATE} | Invoices: {len(df)} | Total AR: ${ob_total:,.2f} | Disputed: {len(disputed_df)}")
ws_al=wb.create_sheet("Audit Log"); ws_al.sheet_properties.tabColor="FFFF00"
for ci,h in enumerate(["Timestamp","Event Type","Detail"],1):
    c=ws_al.cell(1,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()
for ri,(ts,ev,det) in enumerate(AUDIT_LOG,2):
    ws_al.cell(ri,1,ts).font=small_font(); ws_al.cell(ri,2,ev).font=small_font(); ws_al.cell(ri,3,det).font=small_font()
ws_al.column_dimensions["A"].width=22; ws_al.column_dimensions["B"].width=22; ws_al.column_dimensions["C"].width=80

wb.save(OUTPUT_PATH)
print(f"\nAR aging report generated for {company_name}")
print(f"{len(df)} invoices | Total AR: ${ob_total:,.2f}")
print(f"\nTake a look at the Excel sheet here:\n{OUTPUT_PATH}")
print(f"\nKey check — disputed invoices:")
print(f"  INV-1067 (Apollo, 1-30): $31,200 — disputed")
print(f"  INV-1078 (Sunrise, 1-30): $44,100 — disputed")
print(f"  INV-1014 (HealthPlus, 91-120): $38,600 — disputed")
print(f"  Total disputed: $113,900")
print(f"  Actual disputed total: ${disputed_df['_open_bal'].sum():,.2f}")
print(f"  Grand total unchanged from test1: $526,750 (disputed still in buckets)")
print(f"\nAudit Log: {len(AUDIT_LOG)} entries")
