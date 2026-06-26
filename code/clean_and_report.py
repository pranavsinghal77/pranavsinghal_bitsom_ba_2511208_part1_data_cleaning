"""
============================================================================
Part 1 - Business Data Cleaning, Validation & Excel Reporting
Author : Pranav Singhal  |  Student ID: BA2511208  |  Code: bitsom_ba_2511208
Course : Certification in Business Analytics with Gen & Agentic AI
----------------------------------------------------------------------------
WHAT THIS SCRIPT DOES
  Reads the raw dataset (data/raw_orders.xlsx) and regenerates, from scratch,
  the three computed Excel deliverables for Part 1:
      data/cleaned_orders.xlsx        (cleaned data + LIVE Excel formulas)
      outputs/data_quality_report.xlsx
      outputs/pivot_summary.xlsx
  The raw file is never modified. The screenshots in screenshots/ are my own
  captures taken in Excel after running this, so the script does not touch them.

HOW TO RUN
  pip install -r code/requirements.txt
  python code/clean_and_report.py
============================================================================
"""
import os, re
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

AUTHOR = "Pranav Singhal"   # written into every workbook's document properties

# ---- paths (resolve relative to this file so it runs from anywhere) --------
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW  = os.path.join(BASE, "data", "raw_orders.xlsx")
CLEAN= os.path.join(BASE, "data", "cleaned_orders.xlsx")
DQ   = os.path.join(BASE, "outputs", "data_quality_report.xlsx")
PIV  = os.path.join(BASE, "outputs", "pivot_summary.xlsx")
SHOT = os.path.join(BASE, "screenshots")
AUTHOR_FOOT = "Prepared by Pranav Singhal | Student ID: BA2511208 | Certification in Business Analytics with Gen & Agentic AI"
ALLOWED_MAX_DISCOUNT = 0.80          # documented business assumption

# ---- shared styling helpers ------------------------------------------------
HDR=PatternFill("solid", fgColor="1F4E78"); HF=Font(bold=True, color="FFFFFF")
SUB=Font(bold=True, size=12, color="1F4E78"); TITLE=Font(bold=True, size=14, color="1F4E78")
THIN=Side(style="thin", color="CCCCCC"); BORD=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
def _hdr(ws,row,n):
    for c in range(1,n+1):
        x=ws.cell(row=row,column=c); x.fill=HDR; x.font=HF
        x.alignment=Alignment(horizontal="center"); x.border=BORD
def _autofit(ws):
    for col in ws.columns:
        ml=max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width=min(ml+3,42)
def _putdf(ws,d,start=1):
    for j,c in enumerate(d.columns): ws.cell(row=start,column=1+j,value=c)
    _hdr(ws,start,len(d.columns))
    for i,(_,r) in enumerate(d.iterrows()):
        for j,v in enumerate(r):
            ws.cell(row=start+1+i,column=1+j,value=(v.item() if hasattr(v,"item") else v)).border=BORD
    return start+1+len(d)
def _footer(ws):
    r=ws.max_row+2
    ws.cell(row=r,column=1,value=AUTHOR_FOOT).font=Font(italic=True,bold=True,color="1F4E78",size=9)

# ============================================================================
# 1. LOAD RAW
# ============================================================================
raw = pd.read_excel(RAW, sheet_name="raw_orders")
df  = raw.copy()

# ============================================================================
# 2. CLEAN TEXT FIELDS  (Excel equivalents: TRIM, SUBSTITUTE, PROPER)
# ============================================================================
TEXT=["customer_name","segment","region","state","city","category",
      "sub_category","ship_mode","payment_status","order_status"]
def clean_text(s):
    if pd.isna(s): return s
    s=re.sub(r"\s+"," ",str(s).strip())   # trim + collapse internal spaces
    return s
for c in TEXT:
    df[c]=df[c].apply(clean_text)
for c in ["segment","region","category","sub_category","ship_mode","payment_status","order_status"]:
    df[c]=df[c].apply(lambda x: x.title() if isinstance(x,str) else x)   # standardise case

# ============================================================================
# 3. MISSING region / ship_mode  ->  "Unknown" (business rule)
# ============================================================================
miss_region=int(df["region"].isna().sum()); miss_ship=int(df["ship_mode"].isna().sum())
df["region"]=df["region"].fillna("Unknown")
df["ship_mode"]=df["ship_mode"].fillna("Unknown")

# ============================================================================
# 4. CLEAN / VALIDATE DISCOUNT
# ============================================================================
def parse_disc(x):
    if pd.isna(x): return np.nan
    s=str(x).strip(); pct="%" in s; s=s.replace("%","")
    try: v=float(s)
    except ValueError: return np.nan
    return v/100 if pct else v
disc=df["discount"].apply(parse_disc)
disc_missing=disc.isna(); disc_neg=disc<0; disc_high=disc>ALLOWED_MAX_DISCOUNT
n_disc_missing=int(disc_missing.sum()); n_disc_neg=int(disc_neg.sum()); n_disc_high=int(disc_high.sum())
cleaned_disc=disc.copy(); cleaned_disc[disc_missing]=0.0      # impute missing -> 0
df["cleaned_discount"]=cleaned_disc

# ============================================================================
# 5. CLEAN / VALIDATE DATES  +  shipping_delay_days
# ============================================================================
def parse_date(s):
    if pd.isna(s): return pd.NaT
    s=str(s).strip()
    for fmt in ("%d %b %Y","%m/%d/%Y","%Y-%m-%d","%d-%m-%Y","%b %d %Y","%d/%m/%Y"):
        try: return pd.to_datetime(s,format=fmt)
        except ValueError: pass
    return pd.NaT
df["order_date"]=raw["order_date"].apply(parse_date)
df["ship_date"] =raw["ship_date"].apply(parse_date)
order_date_missing=int(df["order_date"].isna().sum()); ship_date_missing=int(df["ship_date"].isna().sum())
ship_before=(df["ship_date"].notna()&df["order_date"].notna()&(df["ship_date"]<df["order_date"]))
n_ship_before=int(ship_before.sum())

# ============================================================================
# 6. DUPLICATES
# ============================================================================
exact_dup=df.duplicated(keep="first"); n_exact_dup=int(exact_dup.sum())
conflict_ids={oid for oid,g in raw.groupby("order_id")
              if len(g)>1 and g.drop_duplicates().shape[0]>1}
df=df[~exact_dup].copy()                                     # drop exact copies only

# ============================================================================
# 7. RECOMPUTE FLAG INPUTS ON DE-DUPED FRAME
# ============================================================================
disc=disc.loc[df.index]
neg=disc<0; high=disc>ALLOWED_MAX_DISCOUNT; missd=disc.isna()
shipbo=ship_before.loc[df.index]
calc_sales=(df["quantity"]*df["unit_price"]*(1-df["cleaned_discount"])).round(2)
calc_profit=(calc_sales-df["cost"]).round(2)
sales_mismatch=((calc_sales-raw.loc[df.index,"sales"]).abs()>1)
profit_mismatch=((calc_profit-raw.loc[df.index,"profit"]).abs()>1)
region_unknown=df["region"].eq("Unknown"); ship_unknown=df["ship_mode"].eq("Unknown")
noncompleted=~df["order_status"].eq("Completed"); conflict=df["order_id"].isin(conflict_ids)

invalid=neg|high|shipbo|sales_mismatch|conflict
warning=(~invalid)&(region_unknown|ship_unknown|missd|noncompleted|profit_mismatch)
df["data_quality_flag"]=np.where(invalid,"invalid",np.where(warning,"warning","clean"))
def note(i):
    n=[]
    if neg.loc[i]: n.append("negative_discount")
    if high.loc[i]: n.append("discount_above_allowed")
    if missd.loc[i]: n.append("discount_missing_set0")
    if shipbo.loc[i]: n.append("ship_before_order")
    if sales_mismatch.loc[i]: n.append("sales_calc_mismatch")
    if profit_mismatch.loc[i]: n.append("profit_calc_mismatch")
    if conflict.loc[i]: n.append("conflicting_order_id")
    if region_unknown.loc[i]: n.append("region_unknown")
    if ship_unknown.loc[i]: n.append("ship_mode_unknown")
    if noncompleted.loc[i]: n.append("non_completed_status")
    return ";".join(n)
df["quality_issue_notes"]=[note(i) for i in df.index]

# ============================================================================
# 8. WRITE cleaned_orders.xlsx
#    I write the calculated columns as LIVE Excel formulas (clicking a cell in
#    Excel shows the formula). A 'Formula_Reference' sheet documents each one,
#    and the workbook recalculates on open so the values always display.
# ============================================================================
df["calculated_sales"]=calc_sales
df["calculated_profit"]=calc_profit
df["profit_margin"]=np.where(calc_sales!=0,(calc_profit/calc_sales).round(4),np.nan)
df["shipping_delay_days"]=(df["ship_date"]-df["order_date"]).dt.days
df["order_month"]=df["order_date"].dt.month
df["order_year"]=df["order_date"].dt.year
df["order_month_name"]=df["order_date"].dt.strftime("%Y-%m")

out_cols=list(raw.columns)+["cleaned_discount","calculated_sales","calculated_profit","profit_margin",
    "shipping_delay_days","order_month","order_year","order_month_name",
    "data_quality_flag","quality_issue_notes"]
cleaned=df[out_cols].copy()

ref=pd.DataFrame({
    "calculated_column":["calculated_sales","calculated_profit","profit_margin",
        "shipping_delay_days","order_month","order_year","order_month_name"],
    "excel_formula_used":["quantity * unit_price * (1 - cleaned_discount)","calculated_sales - cost",
        "calculated_profit / calculated_sales","ship_date - order_date","MONTH(order_date)",
        "YEAR(order_date)",'TEXT(order_date, "yyyy-mm")']})

with pd.ExcelWriter(CLEAN, engine="openpyxl") as xw:
    cleaned.to_excel(xw, sheet_name="cleaned_orders", index=False)
    ref.to_excel(xw, sheet_name="Formula_Reference", index=False)

# --- replace the calculated columns with live Excel formulas -----------------
wb=load_workbook(CLEAN); ws=wb["cleaned_orders"]
L={name:get_column_letter(out_cols.index(name)+1) for name in out_cols}
for r in range(2, len(cleaned)+2):
    ws[f"{L['calculated_sales']}{r}"]  = f"={L['quantity']}{r}*{L['unit_price']}{r}*(1-{L['cleaned_discount']}{r})"
    ws[f"{L['calculated_profit']}{r}"] = f"={L['calculated_sales']}{r}-{L['cost']}{r}"
    ws[f"{L['profit_margin']}{r}"]     = f'=IF({L["calculated_sales"]}{r}=0,"",{L["calculated_profit"]}{r}/{L["calculated_sales"]}{r})'
    c=ws[f"{L['shipping_delay_days']}{r}"]
    c.value = f'=IF(OR({L["order_date"]}{r}="",{L["ship_date"]}{r}=""),"",{L["ship_date"]}{r}-{L["order_date"]}{r})'; c.number_format="0"
    ws[f"{L['order_month']}{r}"] = f'=IF({L["order_date"]}{r}="","",MONTH({L["order_date"]}{r}))'
    ws[f"{L['order_year']}{r}"]  = f'=IF({L["order_date"]}{r}="","",YEAR({L["order_date"]}{r}))'
wb.calculation.fullCalcOnLoad=True
wb.properties.creator=AUTHOR; wb.properties.lastModifiedBy=AUTHOR
wb.save(CLEAN)

# ============================================================================
# 9. DATA QUALITY REPORT
# ============================================================================
wb=Workbook(); ws=wb.active; ws.title="Overview"
ws["A1"]="Part 1 - Data Quality Report"; ws["A1"].font=TITLE
ov=pd.DataFrame({"Metric":["Raw records","Exact duplicate rows removed","Records after de-duplication",
    "Conflicting order_id groups (flagged)","Clean records","Warning records","Invalid records"],
    "Value":[len(raw),n_exact_dup,len(df),len(conflict_ids),
    int((df.data_quality_flag=="clean").sum()),int((df.data_quality_flag=="warning").sum()),
    int((df.data_quality_flag=="invalid").sum())]})
_putdf(ws,ov,3); _footer(ws); _autofit(ws)
def sheet(name,title,d):
    w=wb.create_sheet(name); w["A1"]=title; w["A1"].font=SUB; _putdf(w,d,3); _autofit(w)
sheet("Missing_Values","Missing Value Summary",pd.DataFrame({
    "Field":["region","ship_mode","discount","order_date","ship_date"],
    "Missing":[miss_region,miss_ship,n_disc_missing,order_date_missing,ship_date_missing],
    "Handling":["Unknown + warning","Unknown + warning","Set 0 + warning","All parsed","All parsed"]}))
sheet("Duplicates","Duplicate Handling Summary",pd.DataFrame({
    "Item":["Exact duplicate rows found","Exact duplicate rows removed","Duplicate order_id values",
            "Conflicting order_id groups","Records flagged for review","Logic"],
    "Value":[n_exact_dup,n_exact_dup,int(raw.order_id.duplicated().sum()),len(conflict_ids),
             int(df.order_id.isin(conflict_ids).sum()),
             "Exact copies dropped (keep first); conflicting IDs flagged invalid, not deleted"]}))
sheet("Invalid_Discount","Invalid Discount Summary",pd.DataFrame({
    "Issue":["Negative discount","Above allowed max (0.80)","Missing (set 0)","Allowed range"],
    "Count":[n_disc_neg,n_disc_high,n_disc_missing,"0.00 - 0.80"],
    "Action":["Flagged invalid","Flagged invalid","Imputed 0 + warning","Documented assumption"]}))
sheet("Date_Issues","Date Issue Summary",pd.DataFrame({
    "Issue":["Unparseable order_date","Unparseable ship_date","Ship date before order date"],
    "Count":[order_date_missing,ship_date_missing,n_ship_before],
    "Action":["None","None","Flagged invalid; negative shipping_delay_days"]}))
osi=df.groupby("order_status").size().reset_index(name="count").sort_values("count",ascending=False)
sheet("Order_Status","Order Status Issue Summary",osi)
sheet("Calc_Mismatch","Sales / Profit Calculation Mismatch",pd.DataFrame({
    "Check":["Sales mismatch (>1)","Profit mismatch (>1)"],
    "Count":[int(sales_mismatch.sum()),int(profit_mismatch.sum())],
    "Note":["calc_sales = qty*price*(1-cleaned_discount)","calc_profit = calc_sales - cost"]}))
fc=df.groupby("data_quality_flag").size().reset_index(name="record_count")
fc["pct"]=(fc.record_count/len(df)*100).round(1)
sheet("Final_Counts","Final Clean vs Flagged Record Count",fc)
wb.properties.creator=AUTHOR; wb.properties.lastModifiedBy=AUTHOR
wb.save(DQ)

# ============================================================================
# 10. PIVOT SUMMARY  (6 pivots; >=2 sorted/filtered)
# ============================================================================
comp=df[(df.order_status=="Completed")&(df.data_quality_flag!="invalid")].copy()
wb=Workbook(); wb.remove(wb.active)
def pivot(name,title,d,note=None):
    w=wb.create_sheet(name); w["A1"]=title; w["A1"].font=SUB
    if note: w["A2"]=note; w["A2"].font=Font(italic=True,size=9,color="888888")
    _putdf(w,d,3); _autofit(w)
p1=comp.groupby("region").agg(sales=("calculated_sales","sum"),profit=("calculated_profit","sum"),
    orders=("order_id","count")).reset_index()
p1["profit_margin_%"]=(p1.profit/p1.sales*100).round(1)
p1=p1.sort_values("sales",ascending=False); p1[["sales","profit"]]=p1[["sales","profit"]].round(0)
pivot("Sales_Profit_by_Region","Sales & Profit by Region",p1,"SORTED: descending by sales")
p2=comp.groupby(["category","sub_category"]).agg(sales=("calculated_sales","sum"),
    profit=("calculated_profit","sum")).reset_index().sort_values(["category","sales"],ascending=[True,False])
p2[["sales","profit"]]=p2[["sales","profit"]].round(0)
pivot("Sales_Profit_by_Category","Sales & Profit by Category / Sub-Category",p2)
p3=comp.groupby("ship_mode").agg(orders=("order_id","count")).reset_index().sort_values("orders",ascending=False)
pivot("Orders_by_ShipMode","Order Count by Ship Mode",p3)
p4=comp.groupby("segment").agg(sales=("calculated_sales","sum"),profit=("calculated_profit","sum")).reset_index()
p4["profit_margin_%"]=(p4.profit/p4.sales*100).round(1); p4=p4.sort_values("profit_margin_%",ascending=False)
p4[["sales","profit"]]=p4[["sales","profit"]].round(0)
pivot("ProfitMargin_by_Segment","Profit Margin by Customer Segment",p4,"SORTED: descending by profit margin")
prob=df[(df.order_status.isin(["Cancelled","Returned"]))|(df.payment_status.isin(["Failed","Refunded"]))].copy()
prob["issue"]=np.where(prob.payment_status=="Refunded","Refunded",
    np.where(prob.payment_status=="Failed","Failed payment",prob.order_status))
p5=prob.groupby(["region","issue"]).size().reset_index(name="count").sort_values("count",ascending=False)
pivot("Problem_Orders_by_Region","Refunded / Cancelled / Failed Orders by Region",p5,
      "FILTERED: only cancelled, returned, failed or refunded orders")
p6=comp.groupby("order_month_name").agg(sales=("calculated_sales","sum"),
    profit=("calculated_profit","sum"),orders=("order_id","count")).reset_index().sort_values("order_month_name")
p6[["sales","profit"]]=p6[["sales","profit"]].round(0)
pivot("Monthly_Sales_Trend","Monthly Sales Trend",p6)
wb.properties.creator=AUTHOR; wb.properties.lastModifiedBy=AUTHOR
wb.save(PIV)

# NOTE: the four PNGs in screenshots/ are my own screen captures taken in Excel
# after opening the workbooks above, so this script deliberately does not
# generate or overwrite them.

print("Part 1 reproduced:",
      f"{len(raw)} raw -> {len(df)} cleaned | "
      f"{int((df.data_quality_flag=='clean').sum())} clean / "
      f"{int((df.data_quality_flag=='warning').sum())} warning / "
      f"{int((df.data_quality_flag=='invalid').sum())} invalid")
