#!/usr/bin/env python3
"""SWYNEX Task 2 - Analyse sales and margins (simulated Retail profitability project).

Reads the CLEANED rows from Task 1 (retail-sales-clean.csv) and computes the KPIs defined in the
SWYNEX 'Retail KPI definitions' reference sheet:

  Net sales      = sum(quantity x unit_price) for valid non-returned rows
  Gross profit   = net sales - sum(quantity x unit_cost) for the same rows
  Gross margin % = gross profit / net sales        ('N/A' if net sales is zero)
  Return rate    = returned valid transactions / all valid transactions

Usage:  python analyze_sales.py [--input retail-sales-clean.csv] [--outdir .]
Exit codes: 0 = success, 2 = input missing / empty / wrong header.
The input file is only ever read.
"""
import argparse, csv, re, sys
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

IN_COLUMNS = ["order_id", "date", "region", "category", "quantity", "unit_price", "unit_cost", "returned", "line_revenue"]
ISO = re.compile(r"^\d{4}-\d{2}-\d{2}$")
Q6 = Decimal("0.000001")
Q2 = Decimal("0.01")


def dec(text):
    try:
        v = Decimal(text.strip())
        return v if v.is_finite() else None
    except (InvalidOperation, AttributeError):
        return None


def check_row(r):
    """Return list of reasons a row cannot be analysed (empty list = valid)."""
    why = []
    if not r["order_id"].strip(): why.append("missing_order_id")
    d = r["date"].strip()
    ok = bool(ISO.match(d))
    if ok:
        try: datetime.strptime(d, "%Y-%m-%d")
        except ValueError: ok = False
    if not ok: why.append("invalid_date")
    if not r["region"].strip(): why.append("missing_region")
    if not r["category"].strip(): why.append("missing_category")
    q = dec(r["quantity"])
    if q is None or q <= 0 or q != q.to_integral_value(): why.append("invalid_quantity")
    p = dec(r["unit_price"])
    if p is None or p < 0: why.append("invalid_unit_price")
    c = dec(r["unit_cost"])
    if c is None or c < 0: why.append("invalid_unit_cost")
    if r["returned"].strip() not in ("0", "1"): why.append("invalid_returned_flag")
    return why


def pct(num, den):
    return "N/A" if den == 0 else str((num / den).quantize(Q6))


def money(x):
    return str(x.quantize(Q2))


def analyse(input_path, outdir):
    input_path, outdir = Path(input_path), Path(outdir)
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    with open(input_path, newline="", encoding="utf-8-sig") as fh:
        rd = csv.DictReader(fh)
        if rd.fieldnames is None:
            raise ValueError("Input file is empty (no header row).")
        missing = [c for c in IN_COLUMNS[:8] if c not in [f.strip() for f in rd.fieldnames]]
        if missing:
            raise ValueError(f"Missing required columns: {missing}")
        rows = [(i, r) for i, r in enumerate(rd, start=2)]

    outdir.mkdir(parents=True, exist_ok=True)
    groups, mcat, dims, excluded = {}, {}, {"category": {}, "region": {}, "month": {}}, []
    tot = dict(ns=Decimal(0), cogs=Decimal(0), valid=0, ret=0, sold=0)

    def add(bucket, key, ns, cogs, ret):
        b = bucket.setdefault(key, dict(ns=Decimal(0), cogs=Decimal(0), valid=0, ret=0))
        b["ns"] += ns; b["cogs"] += cogs; b["valid"] += 1; b["ret"] += ret

    for line, r in rows:
        why = check_row(r)
        if why:
            excluded.append([line, r.get("order_id", ""), ";".join(why)])
            continue
        qty, price, cost = dec(r["quantity"]), dec(r["unit_price"]), dec(r["unit_cost"])
        ret = 1 if r["returned"].strip() == "1" else 0
        ns = Decimal(0) if ret else qty * price
        cogs = Decimal(0) if ret else qty * cost
        month = r["date"].strip()[:7]
        add(groups, (month, r["region"].strip(), r["category"].strip().title()), ns, cogs, ret)
        add(dims["category"], r["category"].strip().title(), ns, cogs, ret)
        add(dims["region"], r["region"].strip(), ns, cogs, ret)
        add(dims["month"], month, ns, cogs, ret)
        add(mcat, (month, r["category"].strip().title()), ns, cogs, ret)
        tot["ns"] += ns; tot["cogs"] += cogs; tot["valid"] += 1; tot["ret"] += ret; tot["sold"] += 1 - ret

    def w(name, cols, data):
        with open(outdir / name, "w", newline="", encoding="utf-8") as fh:
            cw = csv.writer(fh); cw.writerow(cols); cw.writerows(data)

    w("analysis_by_month_region_category.csv",
      ["month", "region", "category", "net_sales", "gross_profit", "margin_pct", "return_rate"],
      [[m, rg, ct, money(b["ns"]), money(b["ns"] - b["cogs"]), pct(b["ns"] - b["cogs"], b["ns"]), pct(Decimal(b["ret"]), Decimal(b["valid"]))]
       for (m, rg, ct), b in sorted(groups.items())])
    w("analysis_by_month_category.csv",
      ["month", "category", "net_sales", "gross_profit", "margin_pct", "return_rate"],
      [[m, ct, money(b["ns"]), money(b["ns"] - b["cogs"]), pct(b["ns"] - b["cogs"], b["ns"]), pct(Decimal(b["ret"]), Decimal(b["valid"]))]
       for (m, ct), b in sorted(mcat.items())])
    w("kpi_by_dimension.csv", ["dimension", "value", "net_sales", "gross_profit", "margin_pct", "return_rate", "valid_transactions", "returned_transactions"],
      [[dn, k, money(b["ns"]), money(b["ns"] - b["cogs"]), pct(b["ns"] - b["cogs"], b["ns"]), pct(Decimal(b["ret"]), Decimal(b["valid"])), b["valid"], b["ret"]]
       for dn, d in dims.items() for k, b in sorted(d.items())])
    w("analysis_exclusions.csv", ["input_line", "order_id", "reasons"], excluded)

    gsum_ns = sum((b["ns"] for b in groups.values()), Decimal(0))
    gsum_valid = sum(b["valid"] for b in groups.values())
    recon = int(gsum_ns == tot["ns"] and sum((b["ns"] for b in mcat.values()), Decimal(0)) == tot["ns"] and gsum_valid == tot["valid"] and len(rows) == tot["valid"] + len(excluded)
                and tot["valid"] == tot["sold"] + tot["ret"])
    gp = tot["ns"] - tot["cogs"]
    summary = [
        ("rows_read", len(rows), "Data rows in the input file"),
        ("rows_excluded_invalid", len(excluded), "Rows that failed an input check (see analysis_exclusions.csv)"),
        ("valid_transactions", tot["valid"], "Rows analysed"),
        ("returned_transactions", tot["ret"], "Valid rows with returned = 1 (excluded from net sales, counted in return rate)"),
        ("rows_in_net_sales", tot["sold"], "Valid non-returned rows"),
        ("net_sales", money(tot["ns"]), "sum(quantity x unit_price), valid non-returned rows"),
        ("cost_of_goods", money(tot["cogs"]), "sum(quantity x unit_cost), same rows"),
        ("gross_profit", money(gp), "net sales - cost of goods"),
        ("gross_margin_pct", pct(gp, tot["ns"]), "gross profit / net sales (fraction)"),
        ("return_rate", pct(Decimal(tot["ret"]), Decimal(tot["valid"])), "returned valid / all valid transactions (fraction)"),
        ("groups_month_region_category", len(groups), "Rows in analysis_by_month_region_category.csv"),
        ("groups_month_category", len(mcat), "Rows in analysis_by_month_category.csv"),
        ("groups_with_zero_net_sales", sum(1 for b in groups.values() if b["ns"] == 0), "Groups whose margin is reported as N/A"),
        ("reconciliation_ok", recon, "1 if group totals = overall totals and rows read = analysed + excluded"),
    ]
    w("kpi_summary.csv", ["metric", "value", "note"], summary)
    return {m: v for m, v, _ in summary}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input", default="retail-sales-clean.csv")
    ap.add_argument("--outdir", default=".")
    a = ap.parse_args(argv)
    try:
        s = analyse(a.input, a.outdir)
    except (FileNotFoundError, ValueError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    for k, v in s.items():
        print(f"{k:32s} {v}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
