"""
AR Aging Core — shared logic for all test runs.
Contains all 5 fixes from adversarial review:
  Fix 1: Numeric validation layer (expected values JSON)
  Fix 2: As-Of date validation
  Fix 3: Duplicate invoice detection
  Fix 4: Blank row cleaning
  Fix 5: Amount vs Open Balance delta logged in Audit Log
"""

import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from io import StringIO
import pandas as pd

ACCT_FMT = '$#,##0.00;($#,##0.00);-'
DATE_FMT  = 'MM/DD/YYYY'
BLUE="FF0000FF"; BLACK="FF000000"; GREEN="FF008000"; GREY="FFD9D9D9"

def hdr_font(c=BLACK):   return Font(name="Arial", size=11, bold=True, color=c)
def data_font(c=BLACK):  return Font(name="Arial", size=11,            color=c)
def small_font(c=BLACK): return Font(name="Arial", size=10,            color=c)
def fill(h):             return PatternFill("solid", start_color=h, fgColor=h)
def center():            return Alignment(horizontal="center", vertical="center")

COL_MAP = {
    "customer":     ["customer","client","customer name","client name"],
    "due date":     ["due date","due","payment due date","payment date"],
    "open balance": ["open balance","balance due","outstanding balance","balance"],
    "num":          ["num","invoice #","invoice number","number","inv #"],
    "date":         ["date","invoice date","transaction date"],
    "amount":       ["amount","invoice amount","total","gross amount"],
    "disputed":     ["disputed","dispute","status","in dispute"],
}
MANDATORY = {"customer", "due date", "open balance"}
BUCKETS   = ["Current","1-30","31-60","61-90","91-120","120+"]
BKT_COL   = {"Current":8,"1-30":9,"31-60":10,"61-90":11,"91-120":12,"120+":13}


def run(raw_input: str, as_of_date: date, output_path: str) -> dict:
    audit = []

    def log(event_type, detail):
        audit.append((datetime.now().strftime("%Y-%m-%d %H:%M:%S"), event_type, detail))

    # ── STEP 1: PARSE ────────────────────────────────────────────────────────
    lines = raw_input.strip().split("\n")
    company_name = lines[0].strip()

    header_row_idx = next(
        (i for i, l in enumerate(lines)
         if all(any(m in c.lower() for c in l.split(",")) for m in MANDATORY)),
        None
    )
    if header_row_idx is None:
        raise ValueError("Could not find header row. Mandatory columns missing: Customer, Due Date, Open Balance.")
    log("REPORT_GENERATED", f"Header row detected at line {header_row_idx + 1}")

    # Drop QB-generated subtotal rows before parsing
    data_lines = []
    for line in lines[header_row_idx + 1:]:
        first_cell = line.split(",")[0].strip().lower()
        if first_cell in ("total", "grand total", ""):
            if first_cell in ("total", "grand total"):
                log("QB_ROW_DROPPED", f"Detected and excluded QB-generated subtotal row: '{line[:60]}'")
            continue
        data_lines.append(line)

    df = pd.read_csv(StringIO(lines[header_row_idx] + "\n" + "\n".join(data_lines)))

    # FIX 4: Drop blank rows (missing any mandatory field)
    col_actual = {c.lower().strip(): c for c in df.columns}
    mandatory_actual = [col_actual.get(v, None) for vs in [COL_MAP[m] for m in MANDATORY] for v in vs if v in col_actual]
    before = len(df)
    df = df.dropna(how="all")
    # Drop rows where all mandatory-like columns are null
    mandatory_cols = [c for c in df.columns if c.lower().strip() in
                      [v for vs in [COL_MAP[m] for m in MANDATORY] for v in vs]]
    if mandatory_cols:
        df = df.dropna(subset=mandatory_cols[:3], how="all")
    after = len(df)
    if before != after:
        for _ in range(before - after):
            log("DROPPED_BLANK_ROW", "Row dropped — missing Customer, Due Date, or Open Balance data")

    # Column mapping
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
    df["_num"]      = df[resolved["num"]].astype(str) if "num" in resolved else ""
    df["_inv_date"] = pd.to_datetime(df[resolved["date"]], errors="coerce") if "date" in resolved else None
    df["_due_date"] = pd.to_datetime(df[resolved["due date"]], errors="coerce")
    df["_amount"]   = pd.to_numeric(df[resolved["amount"]], errors="coerce").fillna(0) if "amount" in resolved else 0.0
    df["_open_bal"] = pd.to_numeric(df[resolved["open balance"]], errors="coerce").fillna(0)
    df["_disputed"] = df[resolved["disputed"]].str.strip().str.upper() if has_disputed else "N"

    # FIX 3: Duplicate invoice detection
    if "num" in resolved:
        dup_mask = df["_num"].duplicated(keep=False)
        dups = df.loc[dup_mask, "_num"].unique()
        for dup in dups:
            count = int((df["_num"] == dup).sum())
            log("DUPLICATE_INVOICE",
                f"Invoice {dup} appears {count} times in input — verify source data before sending report")

    # FIX 5: Log Amount vs Open Balance delta
    if "amount" in resolved:
        total_amount  = df["_amount"].sum()
        total_open    = df["_open_bal"].sum()
        partial_total = total_amount - total_open
        if partial_total > 0.01:
            log("PARTIAL_PAYMENTS_APPLIED",
                f"Aging on Open Balance (not Amount). "
                f"Original AR: ${total_amount:,.2f} | Open AR: ${total_open:,.2f} | "
                f"Partial payments applied: ${partial_total:,.2f}")
        else:
            log("COLUMN_PRESENT",
                f"Amount column present. Open Balance = Amount for all invoices "
                f"(no partial payments detected). Aging on Open Balance.")

    # FIX 2: Validate As-Of date
    as_of_warnings = []
    if as_of_date > date.today():
        msg = f"As-Of date {as_of_date} is in the future — aging buckets may be misleading"
        as_of_warnings.append(msg)
        log("DATE_WARNING", msg)
    min_due = df["_due_date"].min()
    if pd.notna(min_due) and as_of_date < min_due.date():
        msg = f"As-Of date {as_of_date} is before earliest due date {min_due.date()} — all invoices will show as Current"
        as_of_warnings.append(msg)
        log("DATE_WARNING", msg)

    # ── STEP 2: AGING ─────────────────────────────────────────────────────────
    as_of_ts   = pd.Timestamp(as_of_date)
    df["_days"] = (as_of_ts - df["_due_date"]).dt.days.clip(lower=0)

    def get_buckets(days, bal):
        if days <= 0:  return (bal,0,0,0,0,0)
        if days <= 30: return (0,bal,0,0,0,0)
        if days <= 60: return (0,0,bal,0,0,0)
        if days <= 90: return (0,0,0,bal,0,0)
        if days < 120: return (0,0,0,0,bal,0)
        return              (0,0,0,0,0,bal)

    b = df.apply(lambda r: get_buckets(r["_days"], r["_open_bal"]), axis=1, result_type="expand")
    b.columns = ["_cur","_30","_60","_90","_120","_120p"]
    df = pd.concat([df, b], axis=1)

    ob_total     = df["_open_bal"].sum()
    bucket_total = df[["_cur","_30","_60","_90","_120","_120p"]].sum().sum()
    variance     = round(bucket_total - ob_total, 2)
    if variance != 0:
        log("VARIANCE_DETECTED",
            f"Bucket total ${bucket_total:,.2f} != Open Balance sum ${ob_total:,.2f}. Variance: ${variance:,.2f}")

    # FIX 1: Write expected values for numeric validation
    expected = {
        "grand_total": round(ob_total, 2),
        "bucket_totals": {b: round(float(df[c].sum()), 2) for b, c in
                          zip(BUCKETS, ["_cur","_30","_60","_90","_120","_120p"])},
        "customer_totals": {
            str(cust): round(float(df[df["_customer"] == cust]["_open_bal"].sum()), 2)
            for cust in df["_customer"].unique()
        },
        "invoice_buckets": {
            str(row["_num"]): {
                "open_balance": round(float(row["_open_bal"]), 2),
                "days_past_due": int(row["_days"]),
                "bucket": next(b for b, c in zip(BUCKETS, ["_cur","_30","_60","_90","_120","_120p"])
                               if row[c] > 0)
            }
            for _, row in df.iterrows()
        }
    }
    json_path = output_path.replace(".xlsx", "_expected.json")
    with open(json_path, "w") as f:
        json.dump(expected, f, indent=2)
    log("VALIDATION_WRITTEN",
        f"Expected values written to {json_path.split('\\')[-1]} for numeric verification")

    # ── STEP 3: BUILD WORKBOOK ────────────────────────────────────────────────
    wb = Workbook()
    wb.remove(wb.active)

    # TAB 1: Inputs
    ws_in = wb.create_sheet("Inputs"); ws_in.sheet_properties.tabColor="808080"
    ws_in["A1"]="Company:";    ws_in["B1"]=company_name
    ws_in["A2"]="As of Date:"; ws_in["B2"]=as_of_date
    ws_in["B1"].font=Font(name="Arial",size=11,color=BLUE)
    ws_in["B2"].font=Font(name="Arial",size=11,color=BLUE); ws_in["B2"].number_format=DATE_FMT
    for cell in ["A1","A2"]: ws_in[cell].font=hdr_font()
    for ci,h in enumerate(["Customer","Num","Invoice Date","Due Date","Amount","Open Balance","Disputed"],1):
        c=ws_in.cell(4,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()
    for ri,(_, row) in enumerate(df.iterrows(), 5):
        ws_in.cell(ri,1,str(row["_customer"])).font=data_font()
        ws_in.cell(ri,2,str(row["_num"])).font=data_font()
        c=ws_in.cell(ri,3,row["_inv_date"].date() if row["_inv_date"] is not None and pd.notna(row["_inv_date"]) else "")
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
        inv_d = row["_inv_date"]
        c=ws_ag.cell(ri,3,inv_d.date() if inv_d is not None and pd.notna(inv_d) else "")
        c.number_format=DATE_FMT; c.font=data_font()
        c=ws_ag.cell(ri,4,row["_due_date"].date()); c.number_format=DATE_FMT; c.font=data_font()
        c=ws_ag.cell(ri,5,row["_amount"]);    c.number_format=ACCT_FMT; c.font=data_font()
        c=ws_ag.cell(ri,6,row["_open_bal"]); c.number_format=ACCT_FMT; c.font=data_font()
        c=ws_ag.cell(ri,7,f"=MAX(0,Inputs!$B$2-D{ri})"); c.font=data_font()
        for ci_b,f_str in [
            (8,  f"=IF(G{ri}<=0,F{ri},0)"),
            (9,  f"=IF(AND(G{ri}>=1,G{ri}<=30),F{ri},0)"),
            (10, f"=IF(AND(G{ri}>=31,G{ri}<=60),F{ri},0)"),
            (11, f"=IF(AND(G{ri}>=61,G{ri}<=90),F{ri},0)"),
            (12, f"=IF(AND(G{ri}>=91,G{ri}<120),F{ri},0)"),
            (13, f"=IF(G{ri}>=120,F{ri},0)"),
        ]:
            c=ws_ag.cell(ri,ci_b,f_str); c.number_format=ACCT_FMT; c.font=data_font()
        if str(row["_disputed"])=="Y":
            for ci_d in range(1,15):
                ws_ag.cell(ri,ci_d).font=Font(name="Arial",size=11,italic=True)
        ws_ag.cell(ri,14,str(row["_disputed"])).font=data_font()

    last_data = 1 + len(df)
    red_f    = PatternFill(start_color="FFFF9999",end_color="FFFF9999",fill_type="solid")
    orange_f = PatternFill(start_color="FFFFD580",end_color="FFFFD580",fill_type="solid")
    ag_rng   = f"A2:N{last_data}"
    ws_ag.conditional_formatting.add(ag_rng, FormulaRule(formula=[f"$G2>=120"],            fill=red_f))
    ws_ag.conditional_formatting.add(ag_rng, FormulaRule(formula=[f"AND($G2>=91,$G2<120)"],fill=orange_f))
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

    customers = df["_customer"].unique().tolist()
    sm_row = 6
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

    disputed_df = df[df["_disputed"]=="Y"] if has_disputed else pd.DataFrame()
    if has_disputed and len(disputed_df)==0:
        log("COLUMN_ABSENT","Disputed column present but 0 disputed invoices found — section omitted")
    if has_disputed and len(disputed_df)>0:
        ws_sm.cell(sm_row,1,"Disputed Invoices").font=hdr_font(); sm_row+=1
        for ci,h in enumerate(["Customer","Num","Due Date","Bucket","Open Balance"],1):
            c=ws_sm.cell(sm_row,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()
        sm_row+=1; disp_start=sm_row
        for _,row in disputed_df.iterrows():
            d=int(row["_days"])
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
        f"Company: {company_name} | As-Of: {as_of_date} | "
        f"Invoices: {len(df)} | Total AR: ${ob_total:,.2f} | "
        f"Disputed: {len(disputed_df)}")
    ws_al=wb.create_sheet("Audit Log"); ws_al.sheet_properties.tabColor="FFFF00"
    for ci,h in enumerate(["Timestamp","Event Type","Detail"],1):
        c=ws_al.cell(1,ci,h); c.font=hdr_font(); c.fill=fill(GREY); c.alignment=center()
    for ri,(ts,ev,det) in enumerate(audit,2):
        ws_al.cell(ri,1,ts).font=small_font()
        ws_al.cell(ri,2,ev).font=small_font()
        ws_al.cell(ri,3,det).font=small_font()
    ws_al.column_dimensions["A"].width=22; ws_al.column_dimensions["B"].width=25
    ws_al.column_dimensions["C"].width=90

    wb.save(output_path)

    return {
        "company_name": company_name,
        "num_invoices": len(df),
        "num_customers": len(customers),
        "total_ar": ob_total,
        "num_disputed": len(disputed_df),
        "variance": variance,
        "as_of_warnings": as_of_warnings,
        "audit_log": audit,
        "expected": expected,
        "json_path": json_path,
        "output_path": output_path,
    }
