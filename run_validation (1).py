#!/usr/bin/env python3
"""Validation cases for SWYNEX Task 2. Writes validation-log.csv (SWYNEX template columns).
Expected values for the real data are computed independently with pandas (analyze_sales.py uses Decimal + csv),
and the workbook's recalculated cells are compared with the script output, so separate implementations must agree.
Synthetic test inputs (synthetic_*.csv) are SYNTHETIC and created for these tests only.
Run: python run_validation.py   (build_workbook.py + recalculation must have been run first)"""
import csv, io, sys, tempfile
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
import openpyxl, pandas as pd

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import analyze_sales as az

CLEAN = ROOT / "retail-sales-clean.csv"
XLSX = ROOT / "SWYNEX-Task2-Sales-Margin-Analysis.xlsx"
HDR = "order_id,date,region,category,quantity,unit_price,unit_cost,returned,line_revenue"
results = []

def run(inp, out):
    e, o = io.StringIO(), io.StringIO()
    with redirect_stderr(e), redirect_stdout(o):
        code = az.main(["--input", str(inp), "--outdir", str(out)])
    return code, e.getvalue().strip()
def rd(p): return list(csv.DictReader(open(p, newline="")))
def kpis(out): return {r["metric"]: r["value"] for r in rd(Path(out) / "kpi_summary.csv")}
def rec(tid, case, exp, obs, ok, ev):
    results.append([tid, case, exp, obs, "PASS" if ok else "FAIL", ev])
    print(f"{tid} [{'PASS' if ok else 'FAIL'}] {case}\n   expected: {exp}\n   observed: {obs}\n   evidence: {ev}\n")
close = lambda a, b, t=1e-6: abs(float(a) - float(b)) <= t

# synthetic inputs
(ROOT / "synthetic_handcalc.csv").write_text("\n".join([HDR,
    "H1,2026-01-05,North,Home,2,100,60,0,200", "H2,2026-01-06,North,Home,1,100,60,1,",
    "H3,2026-01-07,North,Home,3,50,30,0,150", "H4,2026-01-08,South,Office,1,200,150,1,"]) + "\n")
(ROOT / "synthetic_constraint_violations.csv").write_text("\n".join([HDR,
    "V1,2026-01-05,North,Home,2,80,50,0,160", "V2,2026-01-05,North,Home,2,80,50,2,160",
    "V3,2026-01-05,North,Home,-3,80,50,0,", "V4,2026-02-30,North,Home,2,80,50,0,160",
    "V5,2026-01-05,North,Home,2,80,abc,0,160", "V6,2026-01-05,,Home,2,80,50,0,160",
    "V7,2026-01-05,North,Home,2.5,80,50,0,200", "V8,2026-01-05,North,Home,2,,50,0,"]) + "\n")
(ROOT / "synthetic_empty_header_only.csv").write_text(HDR + "\n")

# ---- T01 normal input, independent pandas expectation
df = pd.read_csv(CLEAN)
nr = df[df.returned == 0]
e_ns = float((nr.quantity * nr.unit_price).sum()); e_cg = float((nr.quantity * nr.unit_cost).sum())
exp = dict(net_sales=e_ns, gross_profit=e_ns - e_cg, gm=(e_ns - e_cg) / e_ns, rr=float(df.returned.mean()), valid=len(df), ret=int(df.returned.sum()))
tmp = Path(tempfile.mkdtemp()); code, _ = run(CLEAN, tmp); k = kpis(tmp)
ok = (code == 0 and close(k["net_sales"], exp["net_sales"], 0.005) and close(k["gross_profit"], exp["gross_profit"], 0.005)
      and close(k["gross_margin_pct"], exp["gm"]) and close(k["return_rate"], exp["rr"]) and int(k["valid_transactions"]) == exp["valid"]
      and int(k["returned_transactions"]) == exp["ret"] and k["rows_excluded_invalid"] == "0")
rec("T01", "Normal input",
    f"Net sales {exp['net_sales']:.2f}; gross profit {exp['gross_profit']:.2f}; gross margin {exp['gm']:.4f}; return rate {exp['rr']:.4f}; {exp['valid']} valid, {exp['ret']} returned, 0 excluded (pandas)",
    f"Net sales {k['net_sales']}; gross profit {k['gross_profit']}; gross margin {float(k['gross_margin_pct']):.4f}; return rate {float(k['return_rate']):.4f}; {k['valid_transactions']} valid, {k['returned_transactions']} returned, {k['rows_excluded_invalid']} excluded; exit {code}",
    ok, "kpi_summary.csv, analysis_by_month_region_category.csv, test_output.txt")

# ---- T02 missing / empty input
tmp = Path(tempfile.mkdtemp()); zero = tmp / "zero.csv"; zero.write_text("")
c1, e1 = run(tmp / "nope.csv", tmp / "o1"); c2, _ = run(zero, tmp / "o2"); c3, _ = run(ROOT / "synthetic_empty_header_only.csv", tmp / "o3")
k3 = kpis(tmp / "o3")
ok = (c1 == 2 and "not found" in e1 and not (tmp / "o1/kpi_summary.csv").exists() and c2 == 2 and c3 == 0
      and k3["rows_read"] == "0" and k3["net_sales"] == "0.00" and k3["gross_margin_pct"] == "N/A" and k3["return_rate"] == "N/A" and k3["reconciliation_ok"] == "1")
rec("T02", "Missing or empty input",
    "Missing file -> exit 2 + clear error, no output; zero-byte file -> exit 2; header-only file -> exit 0, 0 rows, net sales 0.00, margin N/A, return rate N/A (no divide-by-zero)",
    f"Missing: exit {c1}, '{e1}', output created={(tmp / 'o1/kpi_summary.csv').exists()}; zero-byte: exit {c2}; header-only: exit {c3}, rows_read={k3['rows_read']}, net_sales={k3['net_sales']}, margin={k3['gross_margin_pct']}, return_rate={k3['return_rate']}",
    ok, "synthetic_empty_header_only.csv (SYNTHETIC), test_output.txt")

# ---- T03 constraint violations
tmp = Path(tempfile.mkdtemp()); code, _ = run(ROOT / "synthetic_constraint_violations.csv", tmp)
ex = {int(r["input_line"]): r["reasons"] for r in rd(tmp / "analysis_exclusions.csv")}; k = kpis(tmp)
exp_ex = {3: "invalid_returned_flag", 4: "invalid_quantity", 5: "invalid_date", 6: "invalid_unit_cost", 7: "missing_region", 8: "invalid_quantity", 9: "invalid_unit_price"}
ok = code == 0 and ex == exp_ex and k["valid_transactions"] == "1" and k["net_sales"] == "160.00" and k["reconciliation_ok"] == "1"
rec("T03", "Constraint violation",
    "Only V1 analysed (net sales 160.00); lines 3-9 excluded and logged: returned=2, quantity -3, impossible date, non-numeric cost, blank region, quantity 2.5, blank price",
    f"Valid {k['valid_transactions']}, net sales {k['net_sales']}; excluded: " + ", ".join(f"{a}:{b}" for a, b in sorted(ex.items())),
    ok, "synthetic_constraint_violations.csv (SYNTHETIC), analysis_exclusions.csv format, test_output.txt")

# ---- T04 hand-calculated example
tmp = Path(tempfile.mkdtemp()); code, _ = run(ROOT / "synthetic_handcalc.csv", tmp)
g = {(r["region"], r["category"]): r for r in rd(tmp / "analysis_by_month_region_category.csv")}; k = kpis(tmp)
a, b = g[("North", "Home")], g[("South", "Office")]
ok = (code == 0 and close(a["net_sales"], 350) and close(a["gross_profit"], 140) and close(a["margin_pct"], 0.4) and close(a["return_rate"], 1 / 3)
      and b["net_sales"] == "0.00" and b["margin_pct"] == "N/A" and close(b["return_rate"], 1) and close(k["return_rate"], 0.5) and close(k["gross_profit"], 140))
rec("T04", "Hand-calculated example (returns and N/A margin)",
    "North/Home: net sales 350, gross profit 140, margin 40%, return rate 1/3. South/Office (only a returned order): net sales 0, margin N/A, return rate 100%. Overall return rate 2/4 = 50%",
    f"North/Home: {a['net_sales']}, {a['gross_profit']}, {float(a['margin_pct']):.4f}, {float(a['return_rate']):.4f}. South/Office: {b['net_sales']}, margin {b['margin_pct']}, return rate {b['return_rate']}. Overall return rate {k['return_rate']}",
    ok, "synthetic_handcalc.csv (SYNTHETIC), working shown in README, test_output.txt")

# ---- T05 reconciliation on real data
tmp = Path(tempfile.mkdtemp()); run(CLEAN, tmp); k = kpis(tmp)
grp = rd(tmp / "analysis_by_month_region_category.csv"); dim = rd(tmp / "kpi_by_dimension.csv")
sum_g = round(sum(float(r["net_sales"]) for r in grp), 2)
sums = {d: round(sum(float(r["net_sales"]) for r in dim if r["dimension"] == d), 2) for d in ("category", "region", "month")}
tot = float(k["net_sales"])
ok = (sum_g == tot and all(v == tot for v in sums.values()) and int(k["rows_read"]) == int(k["valid_transactions"]) + int(k["rows_excluded_invalid"])
      and int(k["valid_transactions"]) == int(k["rows_in_net_sales"]) + int(k["returned_transactions"]) and 525 == 25 + 17 + int(k["rows_read"]))
rec("T05", "Reconciliation of totals and exclusions",
    "Sum of 79 groups = sum by category = sum by region = sum by month = total net sales 699180.00; 483 rows read = 483 valid + 0 excluded; 483 = 444 not returned + 39 returned; Task 1: 525 = 25 + 17 + 483",
    f"Groups {sum_g}; category {sums['category']}; region {sums['region']}; month {sums['month']}; total {tot}; rows {k['rows_read']} = {k['valid_transactions']} valid + {k['rows_excluded_invalid']} excluded; {k['valid_transactions']} = {k['rows_in_net_sales']} + {k['returned_transactions']}",
    ok, "kpi_summary.csv, kpi_by_dimension.csv, Summary tab checks in the workbook")

# ---- T06 workbook vs script
wb = openpyxl.load_workbook(XLSX, data_only=True); ws = wb["Analysis"]; sm = wb["Summary"]
tmp = Path(tempfile.mkdtemp()); run(CLEAN, tmp); csvrows = rd(tmp / "analysis_by_month_region_category.csv")
bad = []
for i, r in enumerate(csvrows, start=4):
    vals = [ws.cell(row=i, column=c).value for c in range(1, 8)]
    if vals[:3] != [r["month"], r["region"], r["category"]]: bad.append((i, "key")); continue
    for col, name, t in ((4, "net_sales", 0.005), (5, "gross_profit", 0.005), (6, "margin_pct", 1e-5), (7, "return_rate", 1e-5)):
        v, s = vals[col - 1], r[name]
        if s == "N/A":
            if v != "N/A": bad.append((i, name))
        elif v == "N/A" or abs(float(v) - float(s)) > t: bad.append((i, name))
checks = [sm[f"B{r}"].value for r in (16, 17, 18, 19)]
errs = sum(1 for sh in wb for row in sh.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#"))
nform = sum(1 for sh in openpyxl.load_workbook(XLSX) for row in sh.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
ok = not bad and len(csvrows) == 79 and checks == ["OK"] * 4 and errs == 0 and nform > 0 and ws.cell(row=83, column=1).value == "TOTAL" and abs(ws.cell(row=83, column=4).value - 699180) < 0.005
rec("T06", "Workbook formulas match the script",
    "All 79 Analysis rows (4 measures each, incl. N/A) equal the script output; total net sales 699180; the 4 Summary check cells read OK; 0 formula errors on recalculation",
    f"{len(csvrows)} rows compared, {len(bad)} mismatches; Analysis total net sales {ws.cell(row=83, column=4).value}; Summary checks {checks}; {errs} formula errors in {nform:,} formulas",
    ok, "SWYNEX-Task2-Sales-Margin-Analysis.xlsx (Analysis and Summary tabs), analysis_by_month_region_category.csv")

with open(ROOT / "validation-log.csv", "w", newline="", encoding="utf-8") as fh:
    w = csv.writer(fh); w.writerow(["test_id", "test_case", "expected", "observed", "pass_fail", "evidence"]); w.writerows(results)
failed = [r[0] for r in results if r[4] != "PASS"]
print("SUMMARY:", f"{len(results) - len(failed)}/{len(results)} passed", f"FAILED: {failed}" if failed else "")
sys.exit(1 if failed else 0)
