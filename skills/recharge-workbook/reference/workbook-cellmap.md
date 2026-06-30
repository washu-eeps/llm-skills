# ISP Compliance Workbook — tab & cell map

Based on `ISP-Research-Compliance-Workbook_FINAL.xlsx` (FY27 version). WashU
revises the workbook; **the fill script locates cells by label text, not by fixed
row number**, so it tolerates row shifts. This doc is the human reference.

Gray cells = formulas (NEVER overwrite). Green/white cells = inputs.

## Tab 1 — "Rate Determination"
Per-service cost build (up to 2 services per tab, replicable). Fixed-cost line
items (annual $) in col **D** (rows ~9–16), variable cost-per-unit in col **C**
(rows ~22–29), projected volume in **D7**. Per-unit and totals (C17, D18, D33,
D35) are **formulas**. For a multi-service center this tab is optional —
document the operating cost pool here and rely on tabs 3–4 + a supporting doc.

## Tab 2 — "Asset Listing"  (only if claiming depreciation)
Header: Recharge Center CC (**C5**), Administrator (**C6**), FY (**C7**), period
month (**C8**). Asset rows start ~row 14:
- **B** Asset ID (Workday) · **C** Description · **D** Location · **E** Date
  Acquired · **F** Useful Life (periods) · **H** Asset Cost · **I** Federal
  Amount · **J** Usage % (1.0 = dedicated).
- **G** (# depreciable periods this FY) and **K** (YTD allowable depreciation)
  are **formulas**. **K39** total flows to tab 4.

## Tab 3 — "Rate Schedule (Price List)"
The price list + projected revenue. Data rows start ~row 12:
- **A** Description of charge · **B** Measurable unit · **D** Internal Rate ·
  **E** Internal Qty · **H** External Rate #1 · **I** External Qty ·
  **M/N** External Rate #2 (rarely used).
- **F** (= D×E), **J/K** (external income at fed rate / above fed rate), **O/P**,
  and the row-42 totals are **formulas**. **F42** (internal income) and
  **J42+K42+O42+P42** (external) flow to tab 4.

## Tab 4 — "Projected Surplus-Deficit"  (the required submission)
Header (label in col B → value in col **E**): ISP Center Name, ISP Cost Center,
Administrator(s), Fiscal Year, Location.

Revenue (col **G**): External Customer Revenue, Internal Service revenue, and
totals are **formulas** (pull from tab 3). **Other Income or Subsidies** is an
**input** (department subsidy goes here, or leave 0 to show the true deficit).

Expenses (col **G**, inputs): **Salary and Wages** (Ledger 5XXXX–56XXX),
**Fringe Benefits** (57XXX), **Materials and Supplies** (6XXXX), **Rental and
Service Contracts** (6XXXX — software lives here), **Equipment** (80XXX),
**Allocations/Prorations**, **Other Expenses** (SC breakout rows).

Unallocable (col **G**, mostly inputs, enter as negatives): capital equipment
(formula = −Equipment), allocations (formula), unallocable fringe, professional
service, entertainment, other non-allocable.

Adjustments: **Equipment Depreciation** (formula, = tab 2 K39), Building Dep /
O&M / External Interest (SSF only, from Cost Analysis), **(Surplus)/Deficit from
Prior FY** (input — the single cell that carries prior-year results; supplied by
Cost Analysis; flag as placeholder if unknown).

Totals — Total Direct Expenses, Total Unallocable, Total Allowed in Rates,
Over/(Under) Recovery, **Working Capital Allowed** (= (Total Allowed −
depreciation − building − O&M − interest − prior-year) / 365 × 60, i.e. direct +
unallocable spread over 60 days; the workbook formula is
`(G51 − SUM(G45:G49)) / 365 × 60`), and the CONCLUSION (DEFICIT / SURPLUS /
BREAKEVEN) — are all **formulas**.

## Tab 5 — "Resources"
Reference links only; nothing to fill.
