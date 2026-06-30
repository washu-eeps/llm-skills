---
name: recharge-workbook
version: 0.1.0
description: |
  Interview-driven assistant that fills out the WashU ISP Research
  Compliance Workbook for a recharge center, with embedded federal /
  WashU recharge-policy guidance. Ingests the center's cost & budget
  docs and the prior-year statement (no video, no lab-specific
  branding), interviews the user for what it can't read, offers
  rate-setting strategy (break-even vs subsidized-deficit reframe,
  depreciation include/exclude, external markup, surplus/deficit
  recovery windows), then writes the workbook's input cells while
  preserving every formula. Produces a formula master + a
  calculated-values snapshot, a rate-rationale supporting doc, and a
  submission checklist. Optionally generates a plain (unbranded)
  internal/external rate sheet. Never invents cost numbers — asks or
  ingests, and flags placeholders. Triggers: "set recharge rates",
  "fill the ISP workbook", "ISP compliance workbook", "recharge
  center rates", "recharge rate setting", "/isp-rates",
  "/recharge-workbook".
allowed-tools:
  - Read
  - Write
  - Edit
  - Bash
  - Glob
  - Grep
---

# recharge-workbook

Fills the **WashU ISP Research Compliance Workbook** (the spreadsheet recharge
centers and specialized service facilities submit annually to the Office of Cost
Analysis) for a given center, and walks the user through the rate-setting
decisions along the way. Cost-based, audit-ready, policy-grounded.

## When to use

- A WashU recharge center / SSF needs to set or update rates for an upcoming
  fiscal year and submit the ISP Compliance Workbook (due ~Aug 31).
- The user says "set recharge rates", "fill the ISP workbook", "recharge center
  rates", "/isp-rates", or hands over a blank workbook + cost docs.

Not for: non-WashU cost models; grant budgeting; anything requiring the center's
lab-specific letterhead/branding (this skill emits a *plain* rate sheet only).

## What it does NOT do

- **No video** transcription (that was a one-off).
- **No lab-specific branding** — the optional rate sheet is plain. Branded sheets
  are a separate, per-lab concern.
- **Does not submit** anything — it produces files for the user to review and
  submit themselves.
- **Never invents cost numbers.** This is enforced at the **interview** step —
  you (the agent) ask the user or read a document for every dollar figure; you do
  not pass guesses to the fill script. The script is a dumb writer: it writes only
  what the JSON contains, treats an omitted expense field as a genuine $0 line,
  and **prints which major expense fields were absent** so the operator confirms
  they're really zero. For a required-but-unknown value (e.g. the prior-year
  cumulative surplus/deficit, which only Cost Analysis can supply), pass JSON
  `null` → the script writes a **flagged placeholder with a cell comment**, never
  a guess.

## Inputs to gather first

Ask the user for, or locate in the working dir:

1. The **blank ISP Compliance Workbook** (`*.xlsx`). If absent, point them to the
   Financial Services ISP page to download the current one
   (`financialservices.wustl.edu` → Internal Service Providers → Recharge Centers
   & SSF → "submit an internal rate schedule" → ISP Compliance Workbook). Always
   use the current version — WashU revises it.
2. The center's **cost / budget docs** (salary + fringe, software/service
   contracts, materials, equipment maintenance, cloud/compute).
3. The **prior-year statement** from Cost Analysis (`rechargecenters@wustl.edu`) —
   for the cumulative (surplus)/deficit figure and as a volume baseline.
4. An **equipment list** with Workday asset IDs (only if claiming depreciation).
5. Any **existing/prior rate sheet**.

Read what you can from the docs before asking — only interview for gaps.

## Interview (ask only what the docs don't answer)

1. **New or existing** center? (Existing → project from prior-year actuals.)
2. **Recharge center (<$2M revenue) or SSF (≥$2M)?** SSFs additionally fold in
   building depreciation / O&M / external interest (figures from Cost Analysis);
   recharge centers do not.
3. **Cost basis** — annual amounts for: salary & wages, fringe (get the rate),
   materials/supplies, rental & service contracts (software lives here),
   equipment maintenance, cloud/compute. **Is staff salary charged ON the
   recharge cost center, or funded OFF it?** (Off-book salary collapses the
   allowable cost basis and shrinks the deficit — a major driver.)
4. **Equipment** — *were any units purchased with federal funds, even partially?*
   Federally-funded gear is **ineligible** for depreciation in rates (the whole
   item, not a fraction). For eligible gear: **claim depreciation or not?** (See
   strategy below.)
5. **Services/products** and their **billable units** (hour, day, per-sample,
   per-job, rental day/week).
6. **Projected volume** per service (from prior-year actuals, adjusted for known
   FY changes; exclude non-recurring one-offs).
7. **Internal vs external** customers; **external markup** policy; *does the
   school/dean's office assess a tax on external (non-sponsored) revenue?* (Only
   the school can answer — flag it.)
8. **Prior-year cumulative (surplus)/deficit** (from Cost Analysis).
9. **Department subsidy** available to cover a deficit?

## Strategy guidance (offer as you go)

Read `reference/policy-cheatsheet.md` and apply it:

- **Subsidized-deficit reframe (the key one).** If the center under-recovers and
  the department subsidizes the gap, its internal rates are *automatically* at or
  below cost recovery — so federal compliance is trivially satisfied, and
  rate-setting becomes a **pricing decision**: set rates to **minimize the
  subsidy while staying market-viable**, not a literal cost÷volume calc (which
  with low volume + high fixed cost yields absurd, demand-killing rates). Cost
  Analysis does not penalize deficits; it polices *overcharging the government*.
- **At-or-below recovery.** Internal rates may equal but not exceed direct cost
  (+ optional non-federal equipment depreciation). Uniform across internal users.
- **Depreciation include/exclude.** Includable only for non-federal gear.
  **Exclude it when including it would deepen a cumulative deficit** — WashU's
  F&A rate recovers the cost instead (a better deal). Include it if the center
  is near break-even and wants to build toward equipment replacement.
- **External markup is the profit lever.** External rate ≥ internal; markup is
  uncapped and **not clawed back** (unlike internal surplus). Margin typically
  routes to a separate fund (e.g. Fund 31). Push margin here rather than inflating
  internal rates.
- **Surplus/deficit windows.** Internal surplus must be worked off (lower rates)
  within **3 years**; deficits recoverable over **up to 5 years / equipment
  useful life**, and **department-subsidized deficits need not be recovered**.

## Workflow

1. **Gather + read** the inputs above; interview for gaps; talk through strategy.
2. **Build an answers JSON** (schema documented at the top of
   `scripts/fill_workbook.py`) from the docs + interview. Show the user the
   assembled numbers for confirmation before writing.
3. **Fill the workbook:**
   ```bash
   python3 {SKILL_DIR}/scripts/fill_workbook.py \
     --workbook <blank-or-current>.xlsx \
     --answers answers.json \
     --out <Center>_ISP_FY<YY>_DRAFT.xlsx
   ```
   Writes only input cells (located by **label text**, resilient to WashU
   re-laying-out rows); preserves every formula; comments the prior-year
   placeholder.
4. **Make a viewable snapshot** (Excel recalcs on open, but reviewers/viewers may
   not — and LibreOffice headless recalc is unreliable):
   ```bash
   python3 {SKILL_DIR}/scripts/make_snapshot.py \
     --workbook <Center>_ISP_FY<YY>_DRAFT.xlsx \
     --out <Center>_ISP_FY<YY>_DRAFT_calculated.xlsx
   ```
5. **Emit a rate-rationale supporting doc** (markdown) — documents the cost basis,
   strategy, and assumptions. WashU policy explicitly accepts self-created
   supporting docs; this doubles as the audit trail.
6. **Emit a submission checklist** — asset schedule due Aug 31, rate docs within
   60 days of FY start, 7-year retention, the 3 required elements (per-unit rate,
   at/below-recovery calc, prior-year surplus/deficit).
7. **Optional plain rate sheet** (off by default; ask first):
   `assets/rate-sheet-template.md` → fill internal + external columns. Plain only
   — no lab branding.

## Using outside Claude Code (ChatGPT / standalone)

The SKILL.md packaging is Claude-specific, but the **core is portable**:
`scripts/fill_workbook.py` and `make_snapshot.py` are plain `openpyxl` (no Claude
dependencies) and run in **ChatGPT Code Interpreter** or any Python env. To make a
ChatGPT **Custom GPT**: paste this SKILL.md body + `reference/policy-cheatsheet.md`
as the GPT instructions, upload the two scripts as Code Interpreter files, and the
GPT runs the same interview → JSON → fill flow.

## Reference

- `reference/policy-cheatsheet.md` — WashU recharge/ISP/SSF compliance rules + source URLs.
- `reference/workbook-cellmap.md` — the 5 tabs, which cells are inputs vs formulas, mapped by label.
