#!/usr/bin/env python3
"""Bake computed values into a viewable snapshot of a filled ISP workbook.

Excel recalculates formulas on open, but openpyxl writes formulas without cached
values and LibreOffice headless recalc is unreliable on some machines — so a
plain viewer shows blanks. This computes the workbook's (simple sum/product/
reference) formulas in Python and writes the results as static values into a
COPY, leaving the formula master untouched.

Exact for the common case (no equipment depreciation claimed). If the Asset
Listing has assets, the per-period depreciation uses a DATEDIF calc this script
does not replicate — it then skips baking depreciation and the totals that
depend on it, and says so (open in Excel to populate those).

Portable: plain openpyxl, no Claude dependencies.
"""
import argparse
import re
import shutil

import openpyxl


def norm(s):
    return re.sub(r"\s+", " ", str(s)).strip().lower().rstrip(":").strip()


def get_sheet(wb, contains):
    for ws in wb.worksheets:
        if contains.lower() in ws.title.lower():
            return ws
    raise KeyError(f"No sheet contains {contains!r}: {wb.sheetnames}")


def find_row(ws, label, cols=("B", "A"), exact=False):
    t = norm(label)
    for row in range(1, ws.max_row + 1):
        for col in cols:
            v = ws[f"{col}{row}"].value
            if v is None:
                continue
            nv = norm(v)
            if (nv == t) if exact else (t in nv):
                return row
    return None


def num(ws, coord):
    v = ws[coord].value
    return v if isinstance(v, (int, float)) else 0


def gval(ws, label, exact=True):
    r = find_row(ws, label, cols=("B",), exact=exact)
    return num(ws, f"G{r}") if r else 0


def main():
    ap = argparse.ArgumentParser(description="Bake ISP workbook totals into a snapshot.")
    ap.add_argument("--workbook", required=True, help="filled (formula) workbook .xlsx")
    ap.add_argument("--out", required=True, help="snapshot output .xlsx")
    args = ap.parse_args()

    shutil.copyfile(args.workbook, args.out)
    wb = openpyxl.load_workbook(args.out)

    # ---- Tab 3: Rate Schedule ----
    s3 = get_sheet(wb, "Rate Schedule")
    internal_income = ext_at_fed = ext_above = 0
    total_row = None
    for row in range(1, s3.max_row + 1):
        f = s3[f"F{row}"].value
        if isinstance(f, str) and f.replace(" ", "").startswith(f"=D{row}*E{row}"):
            d, e = num(s3, f"D{row}"), num(s3, f"E{row}")
            h, i = num(s3, f"H{row}"), num(s3, f"I{row}")
            m, n = num(s3, f"M{row}"), num(s3, f"N{row}")
            s3[f"F{row}"] = d * e
            s3[f"J{row}"] = i * d
            s3[f"K{row}"] = i * (h - d) if h else 0
            s3[f"O{row}"] = n * d
            s3[f"P{row}"] = n * (m - d) if m else 0
            internal_income += d * e
            ext_at_fed += i * d + n * d
            ext_above += (i * (h - d) if h else 0) + (n * (m - d) if m else 0)
        elif isinstance(f, str) and f.replace(" ", "").upper().startswith("=SUM(F"):
            total_row = row
    if total_row:
        s3[f"F{total_row}"] = internal_income
        s3[f"J{total_row}"] = sum_col(s3, "J", total_row)
        s3[f"K{total_row}"] = sum_col(s3, "K", total_row)
        s3[f"O{total_row}"] = sum_col(s3, "O", total_row)
        s3[f"P{total_row}"] = sum_col(s3, "P", total_row)

    # ---- Tab 2: depreciation total (exact only when no assets) ----
    has_assets = False
    dep_total = 0
    try:
        s2 = get_sheet(wb, "Asset Listing")
        for row in range(1, s2.max_row + 1):
            if isinstance(s2[f"A{row}"].value, int) and s2[f"H{row}"].value:
                has_assets = True
                break
    except KeyError:
        pass

    # ---- Tab 4: Projected Surplus-Deficit ----
    s4 = get_sheet(wb, "Surplus")
    salary = gval(s4, "Salary and Wages")
    fringe = gval(s4, "Fringe Benefits")
    materials = gval(s4, "Materials and Supplies")
    contracts = gval(s4, "Rental and Service Contracts")
    equipment = gval(s4, "Equipment")
    allocations = gval(s4, "Allocations/Prorations")
    # SC other-expense rows (fill_workbook rewrites B to e.g. "SC: cloud", so match prefix)
    other = sum(num(s4, f"G{r}") for r in range(1, s4.max_row + 1)
                if norm(s4[f"B{r}"].value or "").startswith("sc")
                and not isinstance(s4[f"G{r}"].value, str))
    direct = salary + fringe + materials + contracts + equipment + allocations + other

    other_income = gval(s4, "Other Income or Subsidies")
    total_rev = internal_income + ext_at_fed + other_income  # G13+G14+G15+G16

    # unallocable (negatives): -equipment, -allocations, + input rows
    unalloc = (-equipment) + (-allocations) \
        + gval(s4, "Unallocable Fringe Benefits") \
        + gval(s4, "Professional Service Costs") \
        + gval(s4, "Entertainment", exact=False) \
        + gval(s4, "Other Non-Allocable Expenses")
    building = gval(s4, "Building Depreciation")
    om = gval(s4, "Operations & Maintenance", exact=False)
    interest = gval(s4, "External Interest")
    prior = gval(s4, "Deficit from Prior", exact=False)

    allowed = direct + unalloc + dep_total + building + om + interest + prior
    over = total_rev - allowed
    wc = (direct + unalloc) / 365 * 60
    conclusion = "DEFICIT" if over < 0 else ("SURPLUS" if over > wc else "BREAKEVEN")

    def bake(label, value, exact=True):
        r = find_row(s4, label, cols=("B",), exact=exact)
        if r:
            s4[f"G{r}"] = value

    bake("External Customer Revenue", ext_at_fed + ext_above, exact=False)
    bake("Income from External Markup", -ext_above, exact=False)
    bake("Internal Service", internal_income, exact=False)
    bake("Total Revenue", total_rev, exact=False)
    bake("Total Direct Expenses", direct, exact=False)
    bake("Total Unallocable Expenses", unalloc, exact=False)
    bake("Capitalized Equipment", -equipment, exact=False)
    if not has_assets:
        bake("Equipment Depreciation", dep_total, exact=False)
        bake("Total Expenses Allowed", allowed, exact=False)
        bake("Over/(Under) Recovery", over, exact=False)
        bake("Working Capital Allowed", round(wc, 2), exact=False)
        bake("CONCLUSION", conclusion, exact=False)

    wb.save(args.out)
    print(f"Wrote {args.out}")
    print(f"  Internal income : ${internal_income:,.0f}")
    print(f"  Total revenue   : ${total_rev:,.0f}")
    print(f"  Direct expenses : ${direct:,.0f}")
    if has_assets:
        print("  Assets present -> depreciation & dependent totals NOT baked "
              "(open in Excel to populate).")
    else:
        print(f"  Total allowed   : ${allowed:,.0f}")
        print(f"  Over/(under)    : ${over:,.0f}  -> {conclusion}")
        print(f"  Working capital : ${wc:,.2f}")


def sum_col(ws, col, total_row):
    return sum(num(ws, f"{col}{r}") for r in range(1, total_row))


if __name__ == "__main__":
    main()
