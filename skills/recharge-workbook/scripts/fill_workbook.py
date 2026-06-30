#!/usr/bin/env python3
"""Fill the WashU ISP Research Compliance Workbook from a structured answers JSON.

Writes ONLY input cells, located by LABEL TEXT (not fixed row numbers) so it
tolerates WashU re-laying-out the template year to year. NEVER overwrites a
formula cell (guarded in setv()). Portable: plain openpyxl, no Claude/Claude-Code
dependencies — runs in ChatGPT Code Interpreter or any Python 3 env with openpyxl.

The "never invent numbers" rule is the INTERVIEW's job: the calling agent must
ask the user and pass only real values. This script is a dumb writer — it writes
exactly what the JSON contains. Omitted numeric fields are treated as a genuine
$0 line (e.g. salary funded off the recharge center), and the script PRINTS which
major fields were absent so the operator can confirm they are really zero. For a
required-but-unknown value, pass JSON null (currently supported for the
prior-year (surplus)/deficit) to get a flagged placeholder with a cell comment
instead of a silent guess.

Answers JSON schema — see assets/example_answers.json for a valid, pasteable
example. (The block below is ILLUSTRATIVE, not valid JSON: the `# ...` are
annotations.)

{
  "center": {"name": "...", "cost_center": "CC0000000", "administrator": "...",
             "fiscal_year": 2027, "location": "..."},
  "expenses": {
     "salary_wages": 0, "fringe": 0, "materials_supplies": 0,
     "rental_service_contracts": 0, "equipment_capital": 0, "allocations": 0,
     "other": [{"label": "SC: cloud", "amount": 0}]
  },
  "other_income_subsidy": 0,
  "prior_year_surplus_deficit": null,        # null -> flagged placeholder + comment
  "rate_lines": [
     {"description": "...", "unit": "day", "internal_rate": 600, "internal_qty": 15,
      "external_rate": 900, "external_qty": 0}
  ],
  "claim_depreciation": false,
  "assets": [                                # federal_amount > 0 -> skipped (ineligible)
     {"asset_id": "BAxxxxxxx", "description": "...", "location": "...",
      "date_acquired": "2024-09-01", "useful_life_months": 60,
      "cost": 45000, "federal_amount": 0, "usage_pct": 1.0}
  ]
}
"""
import argparse
import datetime as dt
import json
import re

import openpyxl
from openpyxl.comments import Comment

PLACEHOLDER_NOTE = ("PLACEHOLDER pending Cost Analysis statement. Enter the "
                    "cumulative prior-year (surplus)/deficit here when received.")
MAJOR_EXPENSE_KEYS = ("salary_wages", "fringe", "materials_supplies",
                      "rental_service_contracts", "equipment_capital", "allocations")


def norm(s):
    return re.sub(r"\s+", " ", str(s)).strip().lower().rstrip(":").strip()


def get_sheet(wb, contains):
    for ws in wb.worksheets:
        if contains.lower() in ws.title.lower():
            return ws
    raise KeyError(f"No sheet whose title contains {contains!r}: {wb.sheetnames}")


def find_row(ws, label, cols=("B", "A"), exact=False, start=1):
    target = norm(label)
    for row in range(start, ws.max_row + 1):
        for col in cols:
            v = ws[f"{col}{row}"].value
            if v is None:
                continue
            nv = norm(v)
            if (nv == target) if exact else (target in nv):
                return row
    return None


def is_formula(cell):
    return isinstance(cell.value, str) and cell.value.startswith("=")


def safe_text(v):
    # neutralize spreadsheet formula-injection from text assembled from docs/interview
    if isinstance(v, str) and v[:1] in ("=", "+", "-", "@"):
        return " " + v
    return v


def setv(ws, coord, value, comment=None, force=False):
    """Write an input cell. Refuses to clobber a formula cell unless force=True."""
    cell = ws[coord]
    if not force and is_formula(cell):
        print(f"  WARN: {ws.title}!{coord} is a formula — left untouched.")
        return
    cell.value = safe_text(value)
    if comment:
        cell.comment = Comment(comment, "recharge-workbook")


def fill_surplus_deficit(wb, ans):
    ws = get_sheet(wb, "Surplus")
    c = ans.get("center", {})
    for label, key in [("ISP Center Name", "name"), ("ISP Cost Center", "cost_center"),
                       ("Administrator", "administrator"), ("Fiscal Year", "fiscal_year"),
                       ("Location", "location")]:
        r = find_row(ws, label, cols=("B",))
        if r and c.get(key) is not None:
            setv(ws, f"E{r}", c[key])
    exp = ans.get("expenses", {})
    rows = {
        "Other Income or Subsidies": ans.get("other_income_subsidy", 0),
        "Salary and Wages": exp.get("salary_wages", 0),
        "Fringe Benefits": exp.get("fringe", 0),
        "Materials and Supplies": exp.get("materials_supplies", 0),
        "Rental and Service Contracts": exp.get("rental_service_contracts", 0),
        "Equipment": exp.get("equipment_capital", 0),         # exact -> item-8 row
        "Allocations/Prorations": exp.get("allocations", 0),  # exact -> expense row
    }
    for label, amt in rows.items():
        r = find_row(ws, label, cols=("B",), exact=True)
        if r:
            setv(ws, f"G{r}", amt)
    # "Other Expenses" SC breakout rows
    others = exp.get("other", [])
    sc_rows = [row for row in range(1, ws.max_row + 1)
               if norm(ws[f"B{row}"].value or "").startswith("sc") and not is_formula(ws[f"G{row}"])]
    if len(others) > len(sc_rows):
        print(f"  WARN: {len(others)} 'other' expenses but only {len(sc_rows)} SC rows — "
              f"{len(others) - len(sc_rows)} NOT written. Combine or extend the tab.")
    for item, row in zip(others, sc_rows):
        setv(ws, f"B{row}", item.get("label", "SC:"))
        setv(ws, f"G{row}", item.get("amount", 0))
    # prior-year (surplus)/deficit -> single carry cell
    r = find_row(ws, "Deficit from Prior", cols=("B",))
    if r:
        pv = ans.get("prior_year_surplus_deficit")
        setv(ws, f"G{r}", 0 if pv is None else pv,
             comment=PLACEHOLDER_NOTE if pv is None else None)


def _rate_schedule_first_row(ws):
    for row in range(1, ws.max_row + 1):
        v = ws[f"F{row}"].value
        if isinstance(v, str) and v.replace(" ", "").upper().startswith(f"=D{row}*E{row}".upper()):
            return row
    return None


def _rate_schedule_total_row(ws, first):
    for row in range(first, ws.max_row + 1):
        v = ws[f"F{row}"].value
        if isinstance(v, str) and v.replace(" ", "").upper().startswith("=SUM(F"):
            return row
    return ws.max_row + 1


def fill_rate_schedule(wb, ans):
    ws = get_sheet(wb, "Rate Schedule")
    first = _rate_schedule_first_row(ws)
    if first is None:
        raise RuntimeError("Could not locate Rate Schedule data rows (F=D*E). "
                           "Template may have changed — inspect the workbook.")
    total = _rate_schedule_total_row(ws, first)
    capacity = total - first
    lines = ans.get("rate_lines", [])
    if len(lines) > capacity:
        raise RuntimeError(f"{len(lines)} rate lines but only {capacity} data rows "
                           f"(rows {first}..{total - 1}). Consolidate lines or extend the tab.")
    for i, line in enumerate(lines):
        r = first + i
        ir, er = line.get("internal_rate", 0), line.get("external_rate")
        if er is not None and ir is not None and er < ir:
            print(f"  WARN: rate line {i + 1} external ${er} < internal ${ir} "
                  f"(policy: external >= internal).")
        setv(ws, f"A{r}", line.get("description", ""))
        setv(ws, f"B{r}", line.get("unit", ""))
        setv(ws, f"D{r}", ir)
        setv(ws, f"E{r}", line.get("internal_qty", 0))
        if er is not None:
            setv(ws, f"H{r}", er)
        if line.get("external_qty") is not None:
            setv(ws, f"I{r}", line["external_qty"])


def fill_asset_listing(wb, ans):
    if not ans.get("claim_depreciation"):
        return
    ws = get_sheet(wb, "Asset Listing")
    c = ans.get("center", {})
    for label, key in [("Recharge Center CC", "cost_center"),
                       ("Recharge Administrator", "administrator")]:
        r = find_row(ws, label, cols=("A", "B"))
        if r and c.get(key):
            setv(ws, f"C{r}", c[key])
    # drop federally-funded assets entirely (whole item ineligible for depreciation)
    eligible = []
    for a in ans.get("assets", []):
        if (a.get("federal_amount") or 0) > 0:
            print(f"  WARN: asset {a.get('asset_id', '?')} has federal funding "
                  f"(${a['federal_amount']:,}) — EXCLUDED (whole item ineligible).")
            continue
        eligible.append(a)
    idx_rows = [row for row in range(1, ws.max_row + 1)
                if isinstance(ws[f"A{row}"].value, int)]
    if len(eligible) > len(idx_rows):
        print(f"  WARN: {len(eligible)} assets but only {len(idx_rows)} rows — "
              f"{len(eligible) - len(idx_rows)} NOT written.")
    for asset, row in zip(eligible, idx_rows):
        setv(ws, f"B{row}", asset.get("asset_id", ""))
        setv(ws, f"C{row}", asset.get("description", ""))
        setv(ws, f"D{row}", asset.get("location", ""))
        da = asset.get("date_acquired")
        if da:
            setv(ws, f"E{row}", dt.datetime.fromisoformat(da))
        if asset.get("useful_life_months") is not None:
            setv(ws, f"F{row}", asset["useful_life_months"])
        setv(ws, f"H{row}", asset.get("cost", 0))
        setv(ws, f"I{row}", asset.get("federal_amount", 0))
        setv(ws, f"J{row}", asset.get("usage_pct", 1.0))


def fill_rate_determination(wb, ans):
    """Document the operating cost pool on tab 1 (per-unit derivation lives in the
    rate sheets / supporting doc; this just records the cost basis)."""
    try:
        ws = get_sheet(wb, "Rate Determination")
    except KeyError:
        return
    exp = ans.get("expenses", {})
    items = [("Salary & wages", exp.get("salary_wages", 0)),
             ("Fringe", exp.get("fringe", 0)),
             ("Materials & supplies", exp.get("materials_supplies", 0)),
             ("Service contracts / software", exp.get("rental_service_contracts", 0)),
             ("Allocations/prorations", exp.get("allocations", 0))]
    items = [(lbl, amt) for lbl, amt in items if amt]
    for i, (lbl, amt) in enumerate(items, start=1):
        r = find_row(ws, f"Fixed Costs {i}", cols=("B",))
        if r:
            setv(ws, f"B{r}", f"Fixed Costs {i}: {lbl}")
            setv(ws, f"D{r}", amt)


def main():
    ap = argparse.ArgumentParser(description="Fill the WashU ISP Compliance Workbook.")
    ap.add_argument("--workbook", required=True, help="blank/current ISP workbook .xlsx")
    ap.add_argument("--answers", required=True, help="answers JSON")
    ap.add_argument("--out", required=True, help="output .xlsx")
    args = ap.parse_args()

    ans = json.load(open(args.answers))
    wb = openpyxl.load_workbook(args.workbook)  # keep formulas
    fill_rate_determination(wb, ans)
    fill_asset_listing(wb, ans)
    fill_rate_schedule(wb, ans)
    fill_surplus_deficit(wb, ans)
    wb.save(args.out)

    # report absent major expense fields (defaulted to $0) so the operator confirms
    exp = ans.get("expenses", {})
    absent = [k for k in MAJOR_EXPENSE_KEYS if k not in exp]
    if absent:
        print(f"  NOTE: expense fields absent from JSON (written as $0 — confirm intended): "
              f"{', '.join(absent)}")

    # sanity echo (Excel recomputes the real totals on open)
    direct = sum(exp.get(k, 0) for k in MAJOR_EXPENSE_KEYS)
    direct += sum(o.get("amount", 0) for o in exp.get("other", []))
    rev = sum(l.get("internal_rate", 0) * l.get("internal_qty", 0)
              for l in ans.get("rate_lines", []))
    print(f"Wrote {args.out}")
    print(f"  Internal revenue (projected): ${rev:,.0f}")
    print(f"  Total direct expenses:        ${direct:,.0f}")
    print(f"  Over/(under) recovery:        ${rev - direct:,.0f}  "
          f"-> {'DEFICIT' if rev < direct else 'SURPLUS/BREAKEVEN'}")
    if ans.get("prior_year_surplus_deficit") is None:
        print("  NOTE: prior-year (surplus)/deficit left as flagged placeholder (=0).")


if __name__ == "__main__":
    main()
