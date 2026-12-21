#!/usr/bin/env python3
"""Builds SWYNEX-Task2-Sales-Margin-Analysis.xlsx from analysis-template.xlsx and retail-sales-clean.csv.
Every KPI in the workbook is a live formula over the Clean_Data sheet (nothing is pasted in as a result).
Usage: python build_workbook.py   (then recalculate / open in Excel or Google Sheets)"""
import csv, sys
from copy import copy
from datetime import datetime
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

TEMPLATE, CLEAN, OUT = "analysis-template.xlsx", "retail-sales-clean.csv", "SWYNEX-Task2-Sales-Margin-Analysis.xlsx"
FONT = "Carlito"                      # font used by the SWYNEX template
NAVY, BLUE = "101A2B", "2763CE"
hdr_font = Font(name=FONT, bold=True, color="FFFFFF"); hdr_fill = PatternFill("solid", fgColor=BLUE)
title_font = Font(name=FONT, bold=True, color="FFFFFF", size=12); title_fill = PatternFill("solid", fgColor=NAVY)
inp = Font(name=FONT, color="0000FF"); body = Font(name=FONT); bold = Font(name=FONT, bold=True)
thin = Side(style="thin", color="D4D4D4")
MONEY, MONEY2, PCT = "#,##0", "#,##0.00", "0.0%"

rows = list(csv.DictReader(open(CLEAN, newline="")))
n = len(rows); last = n + 1
wb = openpyxl.load_workbook(TEMPLATE)
an = wb["Template"]; an.title = "Analysis"

# ------------------------------------------------------------------ Clean_Data
cd = wb.create_sheet("Clean_Data")
heads = ["order_id", "date", "region", "category", "quantity", "unit_price", "unit_cost", "returned", "month", "net_sales_line", "cogs_line"]
for j, h in enumerate(heads, 1):
    c = cd.cell(row=1, column=j, value=h); c.font, c.fill = hdr_font, hdr_fill
for i, r in enumerate(rows, 2):
    vals = [r["order_id"], datetime.strptime(r["date"], "%Y-%m-%d").date(), r["region"], r["category"],
            int(r["quantity"]), float(r["unit_price"]), float(r["unit_cost"]), int(r["returned"])]
    for j, v in enumerate(vals, 1):
        c = cd.cell(row=i, column=j, value=v); c.font = inp
    cd.cell(row=i, column=2).number_format = "yyyy-mm-dd"
    cd.cell(row=i, column=6).number_format = MONEY2; cd.cell(row=i, column=7).number_format = MONEY2
    cd.cell(row=i, column=9, value=f'=TEXT(B{i},"yyyy-mm")').font = body
    c = cd.cell(row=i, column=10, value=f"=IF(H{i}=0,E{i}*F{i},0)"); c.font = body; c.number_format = MONEY2
    c = cd.cell(row=i, column=11, value=f"=IF(H{i}=0,E{i}*G{i},0)"); c.font = body; c.number_format = MONEY2
for j, w in enumerate([13, 12, 10, 14, 10, 12, 12, 10, 10, 15, 13], 1):
    cd.column_dimensions[get_column_letter(j)].width = w
cd.freeze_panes = "A2"

R = lambda col: f"Clean_Data!${col}$2:${col}${last}"
MONTH, REGION, CAT, RET, NSL, CGL = R("I"), R("C"), R("D"), R("H"), R("J"), R("K")

# ------------------------------------------------------------------ Analysis (template layout, headers in row 3)
an["A1"] = "SWYNEX TECHNOLOGIES | SALES AND MARGIN ANALYSIS (month x region x category)"
combos = sorted({(r["date"][:7], r["region"], r["category"]) for r in rows})
first = 4
for k, (m, rg, ct) in enumerate(combos):
    i = first + k
    for j, v in enumerate([m, rg, ct], 1):
        an.cell(row=i, column=j, value=v).font = body
    crit = f"{MONTH},$A{i},{REGION},$B{i},{CAT},$C{i}"
    an.cell(row=i, column=4, value=f"=SUMIFS({NSL},{crit})").number_format = MONEY2
    an.cell(row=i, column=5, value=f"=D{i}-SUMIFS({CGL},{crit})").number_format = MONEY2
    an.cell(row=i, column=6, value=f'=IF(D{i}=0,"N/A",E{i}/D{i})').number_format = PCT
    an.cell(row=i, column=7, value=f'=IF(COUNTIFS({crit})=0,"N/A",COUNTIFS({crit},{RET},1)/COUNTIFS({crit}))').number_format = PCT
    for j in range(4, 8):
        an.cell(row=i, column=j).font = body; an.cell(row=i, column=j).alignment = Alignment(horizontal="right")
end = first + len(combos) - 1; tot = end + 1
an.cell(row=tot, column=1, value="TOTAL").font = bold
an.cell(row=tot, column=4, value=f"=SUM(D{first}:D{end})").number_format = MONEY2
an.cell(row=tot, column=5, value=f"=SUM(E{first}:E{end})").number_format = MONEY2
an.cell(row=tot, column=6, value=f'=IF(D{tot}=0,"N/A",E{tot}/D{tot})').number_format = PCT
an.cell(row=tot, column=7, value=f'=IF(COUNTA({R("A")})=0,"N/A",COUNTIFS({RET},1)/COUNTA({R("A")}))').number_format = PCT
for j in range(1, 8):
    c = an.cell(row=tot, column=j); c.font = bold; c.border = Border(top=Side(style="medium", color=NAVY))
    if j >= 4: c.alignment = Alignment(horizontal="right")
an.cell(row=tot + 2, column=1, value="N/A = no net sales in that group (every transaction was returned), so margin is undefined. See Notes.").font = Font(name=FONT, italic=True)
an.freeze_panes = "A4"

# ------------------------------------------------------------------ Summary
sm = wb.create_sheet("Summary", 0)
sm.merge_cells("A1:F1"); sm["A1"] = "SWYNEX TECHNOLOGIES | RETAIL KPI SUMMARY (cleaned rows from Task 1)"
sm["A1"].font, sm["A1"].fill = title_font, title_fill
def hdr(row, labels):
    for j, h in enumerate(labels, 1):
        c = sm.cell(row=row, column=j, value=h); c.font, c.fill = hdr_font, hdr_fill
def put(row, col, v, fmt=None, font=body, align=None):
    c = sm.cell(row=row, column=col, value=v); c.font = font
    if fmt: c.number_format = fmt
    if align: c.alignment = Alignment(horizontal=align)
    return c
hdr(3, ["Headline KPI", "Value", "Definition"])
kp = [("Net sales", f"=SUM({NSL})", MONEY2, "sum(quantity x unit_price), valid non-returned rows"),
      ("Cost of goods", f"=SUM({CGL})", MONEY2, "sum(quantity x unit_cost), same rows"),
      ("Gross profit", "=B4-B5", MONEY2, "net sales - cost of goods"),
      ("Gross margin %", '=IF(B4=0,"N/A",B6/B4)', PCT, "gross profit / net sales (N/A if net sales is zero)"),
      ("Return rate", f'=IF(B11=0,"N/A",B13/B11)', PCT, "returned valid transactions / all valid transactions")]
for k, (lab, f, fmt, d) in enumerate(kp):
    put(4 + k, 1, lab, font=bold); put(4 + k, 2, f, fmt, align="right"); put(4 + k, 3, d)
hdr(9, ["Reconciliation", "Rows", "Note"])
rec = [("Raw rows (Task 1 input)", 525, "From Task 1 quality log", True),
       ("Exact duplicates removed in Task 1", 25, "From Task 1 quality log", True),
       ("Quarantined in Task 1 (invalid date / missing price)", 17, "From Task 1 quality log", True)]
put(10, 1, "Raw rows (Task 1 input)"); put(10, 2, 525, font=inp); put(10, 3, "Input from the Task 1 quality log")
put(11, 1, "Valid transactions analysed (rows in Clean_Data)", font=bold); put(11, 2, f"=COUNTA({R('A')})"); put(11, 3, "All cleaned rows passed the input checks, 0 excluded here")
put(12, 1, "Rows in net sales (not returned)"); put(12, 2, f"=COUNTIFS({RET},0)"); put(12, 3, "Used for net sales and gross profit")
put(13, 1, "Returned transactions (excluded from net sales)"); put(13, 2, f"=COUNTIFS({RET},1)"); put(13, 3, "Kept in the return-rate denominator")
put(14, 1, "Duplicates removed in Task 1"); put(14, 2, 25, font=inp); put(14, 3, "Input from the Task 1 quality log")
put(15, 1, "Quarantined in Task 1"); put(15, 2, 17, font=inp); put(15, 3, "Input from the Task 1 quality log")
put(16, 1, "Check: raw = duplicates + quarantined + valid", font=bold); put(16, 2, '=IF(B10=B14+B15+B11,"OK","CHECK")', align="right", font=bold)
put(17, 1, "Check: valid = not returned + returned", font=bold); put(17, 2, '=IF(B11=B12+B13,"OK","CHECK")', align="right", font=bold)
put(18, 1, "Check: Analysis tab net sales = Clean_Data net sales", font=bold); put(18, 2, f'=IF(ROUND(Analysis!D{tot}-B4,2)=0,"OK","CHECK")', align="right", font=bold)
put(19, 1, "Check: Analysis tab gross profit = Summary gross profit", font=bold); put(19, 2, f'=IF(ROUND(Analysis!E{tot}-B6,2)=0,"OK","CHECK")', align="right", font=bold)

def block(top, title, rng, keys):
    hdr(top, [title, "Net sales", "Gross profit", "Gross margin %", "Return rate", "Valid transactions"])
    for k, key in enumerate(keys):
        i = top + 1 + k
        put(i, 1, key)
        put(i, 2, f"=SUMIFS({NSL},{rng},$A{i})", MONEY2, align="right")
        put(i, 3, f"=B{i}-SUMIFS({CGL},{rng},$A{i})", MONEY2, align="right")
        put(i, 4, f'=IF(B{i}=0,"N/A",C{i}/B{i})', PCT, align="right")
        put(i, 5, f'=IF(F{i}=0,"N/A",COUNTIFS({rng},$A{i},{RET},1)/F{i})', PCT, align="right")
        put(i, 6, f"=COUNTIFS({rng},$A{i})", align="right")
    return top + len(keys) + 2
r0 = block(21, "Category", CAT, sorted({r["category"] for r in rows}))
r0 = block(r0, "Region", REGION, sorted({r["region"] for r in rows}))
r0 = block(r0, "Month", MONTH, sorted({r["date"][:7] for r in rows}))
for col, w in zip("ABCDEF", [52, 16, 16, 16, 16, 20]): sm.column_dimensions[col].width = w
sm.column_dimensions["C"].width = 18

# ------------------------------------------------------------------ Notes
nt = wb.create_sheet("Notes")
nt.merge_cells("A1:B1"); nt["A1"] = "SWYNEX TECHNOLOGIES | NOTES, ASSUMPTIONS AND LIMITATIONS"; nt["A1"].font, nt["A1"].fill = title_font, title_fill
lines = [("Source", "retail-sales-clean.csv: the 483 cleaned rows produced by Task 1 from retail-sales-raw.csv (525 rows). Synthetic practice data supplied by SWYNEX."),
 ("Net sales", "sum(quantity x unit_price) for valid non-returned rows (SWYNEX KPI reference sheet)."),
 ("Gross profit", "Net sales minus sum(quantity x unit_cost) for the same rows."),
 ("Gross margin %", "Gross profit / net sales. Shown as N/A when net sales is zero."),
 ("Return rate", "Returned valid transactions / all valid transactions. Returned rows are excluded from net sales and gross profit but counted here."),
 ("Month", "Taken from the order date (YYYY-MM). Data covers 2026-01 to 2026-05."),
 ("Exclusions", "0 rows were excluded in Task 2: every cleaned row passed the input checks. The 42 rows removed earlier (25 duplicates, 17 quarantined) are accounted for in Task 1 and on the Summary reconciliation."),
 ("N/A group", "2026-02 / East / Accessories has only returned transactions, so its net sales are 0 and margin is N/A (return rate 100%)."),
 ("Colour legend", "Blue text = input values (cleaned data and Task 1 counts). Black text = formulas."),
 ("Limitations", "Small groups (2 to 5 transactions) make monthly margin and return-rate figures volatile. Gross margin ignores operating costs, discounts and tax because the data has none."),
 ("Reproduce", "Run analyze_sales.py (KPI tables as CSV), then build_workbook.py (this workbook), then run_validation.py (tests).")]
for k, (a, b) in enumerate(lines, 3):
    nt.cell(row=k, column=1, value=a).font = bold
    c = nt.cell(row=k, column=2, value=b); c.font = body; c.alignment = Alignment(wrap_text=True, vertical="top")
    nt.cell(row=k, column=1).alignment = Alignment(vertical="top")
nt.column_dimensions["A"].width = 18; nt.column_dimensions["B"].width = 110
wb.save(OUT)
print("saved", OUT, "| analysis rows:", len(combos), "| clean rows:", n)
