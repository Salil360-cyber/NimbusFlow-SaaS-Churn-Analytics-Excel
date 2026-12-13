"""
Builds NimbusFlow_Churn_Analytics.xlsx from the raw workbook and data/cleaned_data.csv.
Raw_Data is copied untouched; Cleaned_Data holds the cleaned values plus live Excel formulas for the
calculated columns; every summary table, the cohort grid and the dashboard KPIs are formulas.

Run:  python scripts/clean_data.py && python scripts/build_workbook.py
"""
import json
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "NimbusFlow_Churn_Analytics.xlsx"
log = json.loads((ROOT / "data" / "cleaning_log.json").read_text())
clean = pd.read_csv(ROOT / "data" / "cleaned_data.csv", parse_dates=["SignupDate", "ChurnDate", "LastActiveDate"])
N = len(clean)
LAST = N + 1  # last data row on Cleaned_Data

NAVY, TEAL, LIGHT, GREY, RED = "1F3A4D", "0B7A75", "E8F1F2", "5B6B73", "C0392B"
FONT = "Arial"
f = lambda **k: Font(name=FONT, **k)
thin = Side(style="thin", color="C9D6DA")
box = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = load_workbook(ROOT / "data" / "nimbusflow_subscription_data.xlsx")  # keeps Raw_Data exactly as received
raw = wb["Raw_Data"]
RAW_LAST = raw.max_row

def rng(col):
    return f"Cleaned_Data!${col}$2:${col}${LAST}"

def header(ws, row, labels, start_col=1, fill=NAVY):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=t)
        c.font = f(bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box

# ============================ About (assumptions + definitions) ============================
ab = wb.create_sheet("About")
ab.sheet_view.showGridLines = False
ab.column_dimensions["A"].width = 3
ab.column_dimensions["B"].width = 30
ab.column_dimensions["C"].width = 16
ab.column_dimensions["D"].width = 95
ab["B2"] = "NimbusFlow: SaaS churn analytics"
ab["B2"].font = f(bold=True, size=16, color=NAVY)
ab["B3"] = "Simulated subscription data (2,870 raw rows, 2,800 unique customers). Not from a real company."
ab["B3"].font = f(italic=True, color=GREY)
ab["B5"] = "Inputs (blue = you can change)"
ab["B5"].font = f(bold=True, color=TEAL, size=12)
inputs = [
    ("SnapshotDate", pd.Timestamp("2025-12-31").to_pydatetime(), "dd-mmm-yyyy", "Date the data is treated as collected. Active and trial customers are measured up to this date."),
    ("HighLTV", 1000, "#,##0", "Revenue to date at or above this value = High Value."),
    ("MedLTV", 300, "#,##0", "Revenue to date at or above this value (and below High) = Medium Value; below it = Low Value."),
]
for i, (name, val, fmt, note) in enumerate(inputs):
    r = 6 + i
    ab.cell(row=r, column=2, value=name).font = f(bold=True)
    c = ab.cell(row=r, column=3, value=val)
    c.font = f(color="0000FF", bold=True)
    c.fill = PatternFill("solid", fgColor="FFF9DB")
    c.number_format = fmt
    c.border = box
    ab.cell(row=r, column=4, value=note).font = f(color=GREY)
    wb.defined_names[name] = DefinedName(name, attr_text=f"About!$C${r}")

ab["B10"] = "Metric definitions"
ab["B10"].font = f(bold=True, color=TEAL, size=12)
defs = [
    ("MRR", "Monthly recurring revenue: sum of MonthlyPrice for customers with Status = Active. Trials and churned customers add 0."),
    ("Churn rate", "Churned customers divided by (Active + Churned). Trial customers are left out because they have not converted yet."),
    ("ARPU", "MRR divided by active customers who pay more than 0. The 'Free Trial' plan can stay Active at price 0, so they are excluded."),
    ("TenureMonths", "Complete months from SignupDate to ChurnDate (churned) or to SnapshotDate (everyone else)."),
    ("LTV to date", "MonthlyPrice x TenureMonths: revenue earned so far. It is not a forecast of future value."),
    ("Cohort", "Customers grouped by signup month (YYYYMM). Retention at month N = share of the cohort with tenure of at least N months."),
    ("Cohort cells left blank", "A month-N cell is shown only when every customer in that cohort could have reached month N by SnapshotDate. This avoids counting recent customers as lost."),
    ("Currency", "The source data has no currency, so money is shown as plain numbers."),
]
for i, (k, v) in enumerate(defs):
    r = 11 + i
    ab.cell(row=r, column=2, value=k).font = f(bold=True)
    c = ab.cell(row=r, column=3, value=v)
    c.font = f()
    ab.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ab.row_dimensions[r].height = 30
ab["B20"] = "Sheets"
ab["B20"].font = f(bold=True, color=TEAL, size=12)
sheets_doc = [
    ("Dashboard", "KPI cards (with Plan and Country filters), insights and four charts."),
    ("Plan_Summary / Channel_Summary / Segment_Summary / Country_Industry", "Summary tables built with COUNTIFS, SUMIFS and AVERAGEIFS on Cleaned_Data."),
    ("Cohort_Retention", "Retention by signup month with a colour scale."),
    ("Data_Quality_Log", "Every data problem found, how many, and how it was fixed."),
    ("Cleaned_Data", "Cleaned values (columns A-Q) plus formula columns R-W."),
    ("Raw_Data", "The file exactly as received. Never edited."),
]
for i, (k, v) in enumerate(sheets_doc):
    ab.cell(row=21 + i, column=2, value=k).font = f(bold=True)
    c = ab.cell(row=21 + i, column=3, value=v); c.font = f()
    ab.merge_cells(start_row=21 + i, start_column=3, end_row=21 + i, end_column=4)

# ============================ Cleaned_Data ============================
cd = wb.create_sheet("Cleaned_Data")
cols = list(clean.columns) + ["CohortMonth", "TenureMonths", "ChurnFlag", "MRR_Contribution", "LTV_to_date", "ValueSegment"]
header(cd, 1, cols)
for j in range(len(clean.columns), len(cols)):
    cd.cell(row=1, column=j + 1).fill = PatternFill("solid", fgColor=TEAL)
for i, row in enumerate(clean.itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        if pd.isna(v):
            continue
        if isinstance(v, pd.Timestamp):
            v = v.to_pydatetime()
        elif hasattr(v, "item"):
            v = v.item()
        cd.cell(row=i, column=j, value=v)
    cd.cell(row=i, column=18, value=f"=YEAR(C{i})*100+MONTH(C{i})")
    cd.cell(row=i, column=19, value=f'=DATEDIF(C{i},IF(I{i}="Churned",J{i},SnapshotDate),"m")')
    cd.cell(row=i, column=20, value=f'=IF(I{i}="Churned",1,0)')
    cd.cell(row=i, column=21, value=f'=IF(I{i}="Active",E{i},0)')
    cd.cell(row=i, column=22, value=f"=E{i}*S{i}")
    cd.cell(row=i, column=23, value=f'=IF(V{i}>=HighLTV,"High Value",IF(V{i}>=MedLTV,"Medium Value","Low Value"))')
    for col in (3, 10, 11):
        cd.cell(row=i, column=col).number_format = "dd-mmm-yyyy"
    cd.cell(row=i, column=5).number_format = "#,##0.00"
    cd.cell(row=i, column=21).number_format = "#,##0.00"
    cd.cell(row=i, column=22).number_format = "#,##0.00"
widths = [13, 20, 13, 12, 12, 15, 17, 15, 10, 13, 13, 10, 10, 14, 18, 11, 11, 12, 12, 9, 13, 12, 14]
for i, w in enumerate(widths, start=1):
    cd.column_dimensions[cd.cell(row=1, column=i).column_letter].width = w
cd.row_dimensions[1].height = 32
cd.freeze_panes = "B2"
cd.auto_filter.ref = f"A1:W{LAST}"

# ============================ summary sheets ============================
def title(ws, text, sub=None):
    ws.sheet_view.showGridLines = False
    ws["A1"] = text
    ws["A1"].font = f(bold=True, size=14, color=NAVY)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = f(italic=True, color=GREY, size=9)

def body(c, fmt=None, bold=False, fill=None):
    c.font = f(bold=bold)
    c.border = box
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)

# ---- Plan_Summary
ps = wb.create_sheet("Plan_Summary")
title(ps, "Plan summary", "Churn rate = Churned / (Active + Churned). MRR counts Active customers only.")
header(ps, 4, ["Plan", "Customers", "Active", "Trial", "Churned", "Churn rate", "MRR", "Avg LTV to date"])
plans = ["Basic", "Pro", "Enterprise", "Free Trial"]
for i, p in enumerate(plans, start=5):
    ps.cell(row=i, column=1, value=p)
    ps.cell(row=i, column=2, value=f'=COUNTIFS({rng("D")},$A{i})')
    ps.cell(row=i, column=3, value=f'=COUNTIFS({rng("D")},$A{i},{rng("I")},"Active")')
    ps.cell(row=i, column=4, value=f'=COUNTIFS({rng("D")},$A{i},{rng("I")},"Trial")')
    ps.cell(row=i, column=5, value=f'=COUNTIFS({rng("D")},$A{i},{rng("I")},"Churned")')
    ps.cell(row=i, column=6, value=f"=IFERROR(E{i}/(C{i}+E{i}),0)")
    ps.cell(row=i, column=7, value=f'=SUMIFS({rng("U")},{rng("D")},$A{i})')
    ps.cell(row=i, column=8, value=f'=IFERROR(AVERAGEIFS({rng("V")},{rng("D")},$A{i}),0)')
ps.cell(row=9, column=1, value="Total")
for col in "BCDEG":
    ps[f"{col}9"] = f"=SUM({col}5:{col}8)"
ps["F9"] = "=IFERROR(E9/(C9+E9),0)"
ps["H9"] = f'=AVERAGE({rng("V")})'
for r in range(5, 10):
    for c in range(1, 9):
        body(ps.cell(row=r, column=c), bold=(r == 9), fill=(LIGHT if r == 9 else None))
    ps.cell(row=r, column=6).number_format = "0.0%"
    for c in (2, 3, 4, 5, 7):
        ps.cell(row=r, column=c).number_format = "#,##0"
    ps.cell(row=r, column=8).number_format = "#,##0.00"
for col, w in zip("ABCDEFGH", [16, 12, 10, 10, 10, 12, 12, 16]):
    ps.column_dimensions[col].width = w
ps["A11"] = "Free Trial plan customers can stay Active at price 0, so they add customers but no MRR."
ps["A11"].font = f(italic=True, color=GREY, size=9)

# ---- Channel_Summary
chs = wb.create_sheet("Channel_Summary")
title(chs, "Churn by acquisition channel", "Trial customers are excluded from the churn base. 'Unknown' = channel missing in the raw data.")
header(chs, 4, ["Channel", "Customers", "Active", "Churned", "Churn rate", "MRR"])
channels = sorted(clean["AcquisitionChannel"].unique(), key=lambda x: (x == "Unknown", x))
for i, ch in enumerate(channels, start=5):
    chs.cell(row=i, column=1, value=ch)
    chs.cell(row=i, column=2, value=f'=COUNTIFS({rng("G")},$A{i})')
    chs.cell(row=i, column=3, value=f'=COUNTIFS({rng("G")},$A{i},{rng("I")},"Active")')
    chs.cell(row=i, column=4, value=f'=COUNTIFS({rng("G")},$A{i},{rng("I")},"Churned")')
    chs.cell(row=i, column=5, value=f"=IFERROR(D{i}/(C{i}+D{i}),0)")
    chs.cell(row=i, column=6, value=f'=SUMIFS({rng("U")},{rng("G")},$A{i})')
CH_LAST = 4 + len(channels)
tr = CH_LAST + 1
chs.cell(row=tr, column=1, value="Total")
for col in "BCDF":
    chs[f"{col}{tr}"] = f"=SUM({col}5:{col}{CH_LAST})"
chs[f"E{tr}"] = f"=IFERROR(D{tr}/(C{tr}+D{tr}),0)"
for r in range(5, tr + 1):
    for c in range(1, 7):
        body(chs.cell(row=r, column=c), bold=(r == tr), fill=(LIGHT if r == tr else None))
    chs.cell(row=r, column=5).number_format = "0.0%"
    for c in (2, 3, 4, 6):
        chs.cell(row=r, column=c).number_format = "#,##0"
for col, w in zip("ABCDEF", [18, 12, 10, 10, 12, 12]):
    chs.column_dimensions[col].width = w

# ---- Segment_Summary
ss = wb.create_sheet("Segment_Summary")
title(ss, "Customer value segments", "Segment = LTV to date versus the thresholds on the About sheet.")
header(ss, 4, ["Segment", "Customers", "Avg LTV to date", "MRR", "% of customers", "% of MRR"])
segs = ["High Value", "Medium Value", "Low Value"]
for i, sg in enumerate(segs, start=5):
    ss.cell(row=i, column=1, value=sg)
    ss.cell(row=i, column=2, value=f'=COUNTIFS({rng("W")},$A{i})')
    ss.cell(row=i, column=3, value=f'=IFERROR(AVERAGEIFS({rng("V")},{rng("W")},$A{i}),0)')
    ss.cell(row=i, column=4, value=f'=SUMIFS({rng("U")},{rng("W")},$A{i})')
    ss.cell(row=i, column=5, value=f"=B{i}/$B$8")
    ss.cell(row=i, column=6, value=f"=IFERROR(D{i}/$D$8,0)")
ss["A8"] = "Total"
ss["B8"] = "=SUM(B5:B7)"; ss["D8"] = "=SUM(D5:D7)"; ss["C8"] = f'=AVERAGE({rng("V")})'
ss["E8"] = "=SUM(E5:E7)"; ss["F8"] = "=SUM(F5:F7)"
for r in range(5, 9):
    for c in range(1, 7):
        body(ss.cell(row=r, column=c), bold=(r == 8), fill=(LIGHT if r == 8 else None))
    for c in (2, 4):
        ss.cell(row=r, column=c).number_format = "#,##0"
    ss.cell(row=r, column=3).number_format = "#,##0.00"
    for c in (5, 6):
        ss.cell(row=r, column=c).number_format = "0.0%"
for col, w in zip("ABCDEF", [16, 12, 16, 12, 14, 12]):
    ss.column_dimensions[col].width = w

# ---- Country_Industry
ci = wb.create_sheet("Country_Industry")
title(ci, "Customers by country and industry", "Count of customers. 'Unknown' = industry missing in the raw data.")
countries = sorted(clean["Country"].unique())
inds = sorted(clean["Industry"].unique(), key=lambda x: (x == "Unknown", x))
header(ci, 4, ["Country"] + inds + ["Total"])
for i, co in enumerate(countries, start=5):
    ci.cell(row=i, column=1, value=co)
    for j, ind in enumerate(inds, start=2):
        colL = ci.cell(row=4, column=j).column_letter
        ci.cell(row=i, column=j, value=f'=COUNTIFS({rng("F")},$A{i},{rng("N")},{colL}$4)')
    tc = len(inds) + 2
    ci.cell(row=i, column=tc, value=f"=SUM(B{i}:{ci.cell(row=i, column=tc - 1).column_letter}{i})")
tr = 5 + len(countries)
ci.cell(row=tr, column=1, value="Total")
for j in range(2, len(inds) + 3):
    L = ci.cell(row=4, column=j).column_letter
    ci.cell(row=tr, column=j, value=f"=SUM({L}5:{L}{tr - 1})")
for r in range(5, tr + 1):
    for c in range(1, len(inds) + 3):
        body(ci.cell(row=r, column=c), fmt="#,##0" if c > 1 else None, bold=(r == tr or c == len(inds) + 2), fill=(LIGHT if r == tr or c == len(inds) + 2 else None))
ci.conditional_formatting.add(f"B5:{ci.cell(row=4, column=len(inds) + 1).column_letter}{tr - 1}",
                              ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="5FB3AE"))
ci.column_dimensions["A"].width = 18
for j in range(2, len(inds) + 3):
    ci.column_dimensions[ci.cell(row=4, column=j).column_letter].width = 13

# ---- Cohort_Retention
cr = wb.create_sheet("Cohort_Retention")
title(cr, "Cohort retention by signup month",
      "Share of each cohort still subscribed after N months (trials excluded). Blank = the cohort is too recent for that month to be measured.")
cohorts = sorted(int(v) for v in (clean["SignupDate"].dt.year * 100 + clean["SignupDate"].dt.month).unique())
header(cr, 4, ["CohortMonth (YYYYMM)", "Cohort start", "Customers"] + list(range(0, 13)))
for j in range(4, 17):
    cr.cell(row=4, column=j).number_format = '"Month "0'
first = 5
for i, ch_ in enumerate(cohorts, start=first):
    cr.cell(row=i, column=1, value=ch_).number_format = "0"
    cr.cell(row=i, column=2, value=f"=DATE(INT(A{i}/100),MOD(A{i},100),1)").number_format = "mmm-yyyy"
    cr.cell(row=i, column=3, value=f'=COUNTIFS({rng("R")},$A{i},{rng("I")},"<>Trial")')
    for j in range(4, 17):
        L = cr.cell(row=4, column=j).column_letter
        cr.cell(row=i, column=j, value=(
            f'=IF(EDATE(EOMONTH($B{i},0),{L}$4)>SnapshotDate,"",'
            f'COUNTIFS({rng("R")},$A{i},{rng("I")},"<>Trial",{rng("S")},">="&{L}$4)/$C{i})')).number_format = "0%"
lastc = first + len(cohorts) - 1
avg = lastc + 2
cr.cell(row=avg, column=1, value="Average across cohorts")
for j in range(4, 17):
    L = cr.cell(row=4, column=j).column_letter
    cr.cell(row=avg, column=j, value=f"=IFERROR(AVERAGE({L}{first}:{L}{lastc}),\"\")").number_format = "0.0%"
for r in range(first, lastc + 1):
    for c in range(1, 17):
        cell = cr.cell(row=r, column=c); cell.font = f(); cell.border = box
        cell.alignment = Alignment(horizontal="center")
for c in range(1, 17):
    cell = cr.cell(row=avg, column=c); cell.font = f(bold=True); cell.fill = PatternFill("solid", fgColor=LIGHT); cell.border = box
    cell.alignment = Alignment(horizontal="center")
cr.conditional_formatting.add(f"D{first}:P{lastc}", ColorScaleRule(
    start_type="num", start_value=0.5, start_color="F4A59A", mid_type="num", mid_value=0.8, mid_color="FFF2B3", end_type="num", end_value=1, end_color="7FCB9B"))
cr.column_dimensions["A"].width = 22; cr.column_dimensions["B"].width = 12; cr.column_dimensions["C"].width = 11
for j in range(4, 17):
    cr.column_dimensions[cr.cell(row=4, column=j).column_letter].width = 9
cr.row_dimensions[4].height = 30
cr.freeze_panes = "D5"

# ============================ Data_Quality_Log ============================
dq = wb.create_sheet("Data_Quality_Log")
title(dq, "Data quality log", "Counts in green are live formulas on Raw_Data. Counts in blue come from scripts/clean_data.py.")
header(dq, 4, ["#", "Issue found in Raw_Data", "Count", "How the count was made", "How it was fixed"])
RL = RAW_LAST
issues = [
    ("Same CustomerID appears twice", f"=ROWS(Raw_Data!A2:A{RL})-SUMPRODUCT(1/COUNTIF(Raw_Data!A2:A{RL},Raw_Data!A2:A{RL}))", "formula",
     "Rows matched by CustomerID. They are not exact copies (date formats and capital letters differ), so Excel's Remove Duplicates finds 0. Cleaned first, then kept one row per customer, filling blanks from the other row."),
    ("Text columns with mixed case or extra spaces (Plan, Country, Channel, Payment, Industry, Name)", log["rows_with_text_fixes"], "script",
     "Trimmed spaces and standardised capitalisation, so 'BASIC', 'basic' and ' Basic ' become 'Basic'."),
    ("SignupDate stored as text, in 3 different formats", f"=SUMPRODUCT(--ISTEXT(Raw_Data!C2:C{RL}))", "formula",
     "Converted to real dates. Dashed dates are dd-mm-yyyy; ISO dates are yyyy-mm-dd; slash dates use whichever part is above 12 as the day."),
    ("SignupDate in dd/mm or mm/dd where both readings are valid (day and month differ)", log["signup_ambiguous_rows_raw"], "script",
     f"Assumed dd/mm. {log['signup_ambiguous_resolved_by_other_dates']} were switched to mm/dd because dd/mm put signup after the customer's churn or last-active date. Column P marks the remaining ones with Y."),
    ("MonthlyPrice negative", f'=COUNTIF(Raw_Data!E2:E{RL},"<0")', "formula", "Made positive. Treated as a sign error."),
    ("MonthlyPrice blank", f"=COUNTBLANK(Raw_Data!E2:E{RL})", "formula", "Filled with the plan's standard price (Basic 15, Pro 45, Enterprise 120, Free Trial 0), or the price from the duplicate row if present."),
    ("MonthlyPrice differs from the plan's standard price (not negative)", log["price_off_standard_kept"], "script",
     "Kept as is (10-20% above or below standard, possibly discounts). Noted because MRR uses the actual price."),
    ("Status = Active but ChurnDate is filled", f'=COUNTIFS(Raw_Data!I2:I{RL},"Active",Raw_Data!J2:J{RL},"<>")', "formula",
     f"For {log['active_with_churn_date_but_active_later']} of them the customer was active after the churn date, so the churn date was removed and Status stayed Active. Others: churn date after the snapshot (1) stayed Active; {log['active_with_churn_date_set_to_churned']} with no later activity became Churned."),
    ("LoginsLast30Days = 9999 (impossible value)", f'=COUNTIF(Raw_Data!L2:L{RL},">100")', "formula",
     f"Replaced by the median of the other customers ({log['logins_replacement_median']}). Column Q marks them with Y."),
    ("AcquisitionChannel blank", f"=COUNTBLANK(Raw_Data!G2:G{RL})", "formula", "Set to 'Unknown'."),
    ("PaymentMethod blank", f"=COUNTBLANK(Raw_Data!H2:H{RL})", "formula", "Set to 'Unknown'."),
    ("Industry blank", f"=COUNTBLANK(Raw_Data!N2:N{RL})", "formula", "Set to 'Unknown'."),
    ("CompanySize blank", f"=COUNTBLANK(Raw_Data!O2:O{RL})", "formula", "Set to 'Unknown'."),
    ("LastActiveDate blank", f"=COUNTBLANK(Raw_Data!K2:K{RL})", "formula", "Left blank. Not used in any calculation."),
]
for i, (issue, cnt, how, fix) in enumerate(issues, start=1):
    r = 4 + i
    dq.cell(row=r, column=1, value=i)
    dq.cell(row=r, column=2, value=issue)
    c = dq.cell(row=r, column=3, value=cnt)
    c.font = f(bold=True, color=("006100" if how == "formula" else "0000FF"))
    c.number_format = "#,##0"
    dq.cell(row=r, column=4, value="Excel formula on Raw_Data" if how == "formula" else "scripts/clean_data.py")
    dq.cell(row=r, column=5, value=fix)
    for col in range(1, 6):
        cell = dq.cell(row=r, column=col)
        if col != 3:
            cell.font = f()
        cell.border = box
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center" if col in (1, 3) else "left")
    dq.row_dimensions[r].height = 62
r = 5 + len(issues) + 1
dq.cell(row=r, column=2, value="Result").font = f(bold=True, color=TEAL)
dq.cell(row=r, column=3, value=f"=COUNTA(Cleaned_Data!A2:A{LAST})").number_format = "#,##0"
dq.cell(row=r, column=4, value="unique customers kept in Cleaned_Data (raw file had 2,870 rows)").font = f(color=GREY)
dq.cell(row=r, column=3).font = f(bold=True)
for col, w in zip("ABCDE", [5, 44, 10, 24, 95]):
    dq.column_dimensions[col].width = w

# ============================ Dashboard ============================
db = wb.create_sheet("Dashboard")
db.sheet_view.showGridLines = False
db.column_dimensions["A"].width = 2
for c in "BCDEFGHIJKLM":
    db.column_dimensions[c].width = 13
db.column_dimensions["N"].width = 2
db.column_dimensions["P"].width = 18
for r in range(1, 60):
    for c in range(1, 15):
        db.cell(row=r, column=c).fill = PatternFill("solid", fgColor="F6F9FA")
db["B1"] = "NimbusFlow: subscription & churn dashboard"
db["B1"].font = f(bold=True, size=20, color=NAVY)
db.row_dimensions[1].height = 34
db["B2"] = '="Simulated data. Snapshot date: "&TEXT(SnapshotDate,"dd-mmm-yyyy")&". Cards respond to the two filters below; charts show all customers."'
db["B2"].font = f(italic=True, color=GREY, size=9)

db["B4"] = "Plan"; db["B4"].font = f(bold=True, color=NAVY)
db["E4"] = "Country"; db["E4"].font = f(bold=True, color=NAVY)
for ref, val in (("C4", "All"), ("F4", "All")):
    db[ref] = val
    db[ref].font = f(bold=True, color="0000FF")
    db[ref].fill = PatternFill("solid", fgColor="FFF9DB")
    db[ref].border = box
    db[ref].alignment = Alignment(horizontal="center")
db.merge_cells("C4:D4"); db.merge_cells("F4:G4")
db["H4"] = "Pick from the drop-down list (yellow cells)."
db["H4"].font = f(italic=True, color=GREY, size=9)
dv1 = DataValidation(type="list", formula1='"All,Basic,Pro,Enterprise,Free Trial"', allow_blank=False)
dv2 = DataValidation(type="list", formula1='"All,' + ",".join(countries) + '"', allow_blank=False)
db.add_data_validation(dv1); db.add_data_validation(dv2)
dv1.add("C4"); dv2.add("F4")
db["P3"] = "Filter helpers"; db["P3"].font = f(size=8, color="9AA7AD")
db["P4"] = '=IF($C$4="All","*",$C$4)'; db["P5"] = '=IF($F$4="All","*",$F$4)'
for ref in ("P4", "P5"):
    db[ref].font = f(size=8, color="9AA7AD")
PL, CO = "$P$4", "$P$5"
cards = [
    ("CUSTOMERS", f'=COUNTIFS({rng("D")},{PL},{rng("F")},{CO})', "#,##0", NAVY),
    ("ACTIVE CUSTOMERS", f'=COUNTIFS({rng("D")},{PL},{rng("F")},{CO},{rng("I")},"Active")', "#,##0", TEAL),
    ("MRR", f'=SUMIFS({rng("U")},{rng("D")},{PL},{rng("F")},{CO})', "#,##0", "2E6F95"),
    ("CHURN RATE", None, "0.0%", RED),
    ("ARPU (PAYING ACTIVE)", None, "#,##0.00", "8E6C1F"),
    ("AVG LTV TO DATE", f'=IFERROR(AVERAGEIFS({rng("V")},{rng("D")},{PL},{rng("F")},{CO}),0)', "#,##0.00", "5B4B8A"),
]
churned_f = f'COUNTIFS({rng("D")},{PL},{rng("F")},{CO},{rng("I")},"Churned")'
active_f = f'COUNTIFS({rng("D")},{PL},{rng("F")},{CO},{rng("I")},"Active")'
paying_f = f'COUNTIFS({rng("D")},{PL},{rng("F")},{CO},{rng("I")},"Active",{rng("E")},">0")'
for k, (label, formula, fmt, color) in enumerate(cards):
    c1 = 2 + 2 * k
    L1 = db.cell(row=6, column=c1).column_letter; L2 = db.cell(row=6, column=c1 + 1).column_letter
    for r in (6, 7, 8):
        db.merge_cells(f"{L1}{r}:{L2}{r}")
        for cc in (c1, c1 + 1):
            db.cell(row=r, column=cc).fill = PatternFill("solid", fgColor=color)
    db.cell(row=6, column=c1, value=label).font = f(bold=True, size=9, color="FFFFFF")
    if label == "CHURN RATE":
        formula = f"=IFERROR({churned_f}/({active_f}+{churned_f}),0)"
    if label.startswith("ARPU"):
        formula = f"=IFERROR(SUMIFS({rng('U')},{rng('D')},{PL},{rng('F')},{CO})/{paying_f},0)"
    v = db.cell(row=7, column=c1, value=formula)
    v.font = f(bold=True, size=22, color="FFFFFF"); v.number_format = fmt
    for r in (6, 7, 8):
        db.cell(row=r, column=c1).alignment = Alignment(horizontal="center", vertical="center")
subs = ["all statuses", "Status = Active", "active customers only", "Churned / (Active + Churned)", "MRR / paying active", "price x tenure months"]
for k, t in enumerate(subs):
    db.cell(row=8, column=2 + 2 * k, value=t).font = f(size=8, color="FFFFFF")
db.row_dimensions[6].height = 18; db.row_dimensions[7].height = 36; db.row_dimensions[8].height = 16

db["B10"] = "What the data says (updates with the data)"
db["B10"].font = f(bold=True, color=TEAL, size=11)
top_ch = f"INDEX(Channel_Summary!$A$5:$A${CH_LAST},MATCH(MAX(Channel_Summary!$E$5:$E${CH_LAST}),Channel_Summary!$E$5:$E${CH_LAST},0))"
ins = [
    f'="Highest churn channel: "&{top_ch}&" at "&TEXT(MAX(Channel_Summary!$E$5:$E${CH_LAST}),"0.0%")&" (overall "&TEXT(Channel_Summary!$E${CH_LAST + 1},"0.0%")&")."',
    '="Free Trial plan customers churn at "&TEXT(Plan_Summary!$F$8,"0.0%")&" versus "&TEXT(Plan_Summary!$F$6,"0.0%")&" for Pro and "&TEXT(Plan_Summary!$F$7,"0.0%")&" for Enterprise."',
    '="Enterprise brings "&TEXT(Plan_Summary!$G$7/Plan_Summary!$G$9,"0%")&" of MRR from "&TEXT(Plan_Summary!$C$7/Plan_Summary!$C$9,"0%")&" of active customers."',
    f'="Average retention across cohorts: "&TEXT(Cohort_Retention!$J${avg},"0%")&" at month 6 and "&TEXT(Cohort_Retention!$P${avg},"0%")&" at month 12."',
]
for i, t in enumerate(ins):
    c = db.cell(row=11 + i, column=2, value=t); c.font = f(size=10, color=NAVY)

def style_chart(ch, title_text, w=15.6, h=7.4):
    ch.title = title_text
    ch.width, ch.height = w, h
    ch.roundedCorners = False
    if ch.legend is not None:
        ch.legend.overlay = False

bc = BarChart(); bc.type = "col"
bc.add_data(Reference(ps, min_col=7, min_row=4, max_row=8), titles_from_data=True)
bc.set_categories(Reference(ps, min_col=1, min_row=5, max_row=8))
style_chart(bc, "MRR by plan"); bc.legend = None
bc.y_axis.title = "MRR"; bc.x_axis.delete = False; bc.y_axis.delete = False
bc.y_axis.numFmt = "#,##0"
bc.dataLabels = DataLabelList(); bc.dataLabels.showVal = True; bc.dataLabels.showSerName = False; bc.dataLabels.showCatName = False; bc.dataLabels.showLegendKey = False
bc.series[0].graphicalProperties.solidFill = "2E6F95"
db.add_chart(bc, "B16")

hb = BarChart(); hb.type = "bar"
hb.add_data(Reference(chs, min_col=5, min_row=4, max_row=CH_LAST), titles_from_data=True)
hb.set_categories(Reference(chs, min_col=1, min_row=5, max_row=CH_LAST))
style_chart(hb, "Churn rate by acquisition channel"); hb.legend = None
hb.x_axis.delete = False; hb.y_axis.delete = False; hb.y_axis.numFmt = "0%"
hb.dataLabels = DataLabelList(); hb.dataLabels.showVal = True; hb.dataLabels.showSerName = False; hb.dataLabels.showCatName = False; hb.dataLabels.showLegendKey = False; hb.dataLabels.numFmt = "0.0%"
hb.series[0].graphicalProperties.solidFill = RED
db.add_chart(hb, "H16")

dn = DoughnutChart(); dn.holeSize = 55
dn.add_data(Reference(ps, min_col=2, min_row=4, max_row=8), titles_from_data=True)
dn.set_categories(Reference(ps, min_col=1, min_row=5, max_row=8))
style_chart(dn, "Customers by plan")
dn.legend.position = "r"
dn.dataLabels = DataLabelList(); dn.dataLabels.showPercent = True; dn.dataLabels.showVal = False
dn.dataLabels.showCatName = False; dn.dataLabels.showLegendKey = False; dn.dataLabels.showSerName = False; dn.dataLabels.showLeaderLines = False
db.add_chart(dn, "B32")

lc = LineChart()
lc.add_data(Reference(cr, min_col=4, max_col=16, min_row=avg), from_rows=True, titles_from_data=False)
lc.set_categories(Reference(cr, min_col=4, max_col=16, min_row=4))
style_chart(lc, "Average cohort retention by month since signup"); lc.legend = None
lc.y_axis.numFmt = "0%"; lc.y_axis.scaling.min = 0.5; lc.y_axis.scaling.max = 1.0
lc.x_axis.title = "Months since signup"; lc.x_axis.delete = False; lc.y_axis.delete = False
lc.series[0].graphicalProperties.line.solidFill = TEAL; lc.series[0].graphicalProperties.line.width = 28000
lc.series[0].marker.symbol = "circle"
db.add_chart(lc, "H32")

db["B48"] = "Definitions are on the About sheet. Cleaning steps and counts are on Data_Quality_Log."
db["B48"].font = f(italic=True, color=GREY, size=9)
db.page_setup.orientation = "landscape"; db.page_setup.fitToWidth = 1; db.page_setup.fitToHeight = 1
db.sheet_properties.pageSetUpPr.fitToPage = True
db.print_area = "A1:N49"

# order and finish
order = ["Dashboard", "About", "Plan_Summary", "Channel_Summary", "Segment_Summary", "Country_Industry",
         "Cohort_Retention", "Data_Quality_Log", "Cleaned_Data", "Raw_Data"]
wb._sheets = [wb[n] for n in order]
wb.active = 0
for ws in wb.worksheets:
    ws.sheet_view.tabSelected = (ws.title == "Dashboard")
for name, color in [("Dashboard", NAVY), ("About", GREY), ("Cleaned_Data", TEAL), ("Raw_Data", "999999")]:
    wb[name].sheet_properties.tabColor = color
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
