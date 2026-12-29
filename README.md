# Construction Foundation Quantity Takeoff (QTO) & BOQ Excel Template: Automated Rebar Bar Bending Schedule (BBS), Concrete Volume & Cost Estimator

<img width="1920" height="890" alt="Construction Foundation QTO & BOQ Excel Template Overview" src="https://github.com/user-attachments/assets/238de006-f70f-4fb5-9036-bb4138c9a3b1" />

[![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](#license)
[![Format](https://img.shields.io/badge/Format-Excel%20(.xlsx)%20%2B%20Browser%20Demo-green.svg)](#browser-demo-vs-free-core-vs-pro-edition-at-a-glance)
[![Tool Type](https://img.shields.io/badge/Tool-Substructure%20QTO%20%26%20BOQ-orange.svg)](#what-it-helps-you-track)
[![Editions](https://img.shields.io/badge/Editions-Free%20Core%20%2B%20Optional%20Pro-brightgreen.svg)](#browser-demo-vs-free-core-vs-pro-edition-at-a-glance)

**A structured construction foundation quantity takeoff (QTO), automated Bar Bending Schedule (BBS), and Bill of Quantities (BOQ) cost estimation Excel workbook (`.xlsx`)** built for small general contractors, quantity surveyors, junior estimators, site engineers, and concrete/rebar subcontractors.

Positioned immediately after drawing measurement (PlanSwift, Bluebeam Revu, AutoCAD, Cubicost, or PDF takeoffs), this workbook serves as a **unified calculation, audit, and commercial pricing hub**. Enter raw footing, pile, pile cap, ground beam, column, and trench excavation dimensions once to calculate traceable **concrete volumes ($\text{m}^3$), bulked earthwork volumes, contact formwork areas ($\text{m}^2$), diameter-grouped rebar tonnage ($\text{kg}$ / tonnes), and a priced BOQ**—powered by dynamic Excel formulas, zero VBA macros, and zero recurring software subscriptions.

> **Try the workflow:** [Open the Interactive Workflow Demo](https://hyvoid.github.io/Construction-Foundation-Quantity-Takeoff/). Explore a representative substructure takeoff and pricing flow in your browser. This browser trial demonstrates the problem-solving process; it does not include the full multi-sheet BBS engine, local project saving, pre-bid audit checks, or Pro commercial modules of the Excel workbook.
>
> **Use the Excel workbench:** [Compare & Get the Offline Excel Workbook (`.xlsx`) — Free Core (`$0`) or Optional Pro Edition](https://theseusworkshop.com/l/ncaol?utm_source=github&utm_medium=GitHub%20README). Choose the workbook edition that matches your estimating and commercial delivery workflow on the same product page.

---

## Browser Demo vs. Free Core vs. Pro Edition at a Glance

Both Excel editions share the exact same unlocked 6-sheet core calculation engine (`01_Parameters` through `06_Validation`) for foundation geometry, automated rebar BBS, direct-cost BOQ aggregation, reinforcement intensity ($\text{kg/m}^3$) diagnostics, and pre-bid error auditing. The optional **Pro Edition** extends that shared core downstream with five commercial and site-execution modules (`07`–`11`) for margin stress-testing, hidden substructure allowances, client PDF proposals, drawing revision (VO) deltas, and procurement bid leveling—without changing the underlying takeoff math.

The **Browser Demo** is a lightweight, limited trial experience intended to help you preview how the workflow operates before downloading an Excel workbook; it is a preview channel, not a third Excel edition or a replacement for either `.xlsx` file.

| Capability / Component | Browser Demo *(Trial Experience)* | Free Core (`.xlsx`) | Pro Edition (`.xlsx`) |
| :--- | :---: | :---: | :---: |
| **Best For** | Previewing a representative takeoff and pricing workflow in a browser | Completing real foundation QTO, rebar BBS & direct-cost BOQ estimates | Turning estimates into stressed bids, client PDFs, VO claims & site orders |
| **Privacy / Offline Use** | Runs in browser session preview (no login or file download required) | 100% local offline Excel workbook; project data stays on your device | 100% local offline Excel workbook; project data stays on your device |
| **Save & Reuse Work** | Limited to current browser session (no local `.xlsx` export) | Save, duplicate, and reuse locally across unlimited projects | Save, duplicate, and reuse locally across unlimited projects |
| **Shared Core Engine (`01`–`05`):** Geometry, Earthwork Bulking, Formwork, Automated Rebar BBS & Priced BOQ | Representative simplified workflow | Included (`01`–`05`) | Included (`01`–`05`) |
| **Reinforcement Intensity ($\text{kg/m}^3$) & Cost-Mix Dashboard (`05`)** | Basic preview | Included | Included |
| **Pre-Bid Error & Reconciliation Audit (`06_Validation`)** | — | Included (`PASS` / `FAIL` / `WARNING` checks) | Included (`PASS` / `FAIL` / `WARNING` checks) |
| **Margin & Price-Spike Stress-Test (`07_Bid_Pricing_Simulator`)** | — | — *(calculate markup manually from `04`)* | Included (overhead, contingency, net margin & steel/concrete stress-tests) |
| **Substructure Hidden-Cost Guard (`08_Hidden_Costs_Guard`)** | — | — *(add manual rows if needed)* | Included (`Yes/No` toggles for blinding, working space, pumps & ancillaries) |
| **Client-Ready PDF Quote (`09_Client_Proposal_PDF`)** | — | — *(export `04` into your own template)* | Included (print-ready layout, markup spreading switch & 10 scope exclusions) |
| **Drawing Revision / VO Tracker (`10_Revision_VO_Tracker`)** | — | — *(compare saved file copies manually)* | Included (Rev A vs. Rev B delta audit + printable 1-page VO claim sheet) |
| **Site Procurement & Bid Leveling (`11_Procurement_&_Bid_Leveling`)** | — | — *(convert BOQ totals manually)* | Included (mixer truckloads, 12 m bar counts, plywood sheets & 3-supplier matrix) |
| **Commercial Offer & Access** | Free online trial *(no purchase)* | Free (`$0` fixed) | Optional one-time purchase *(no subscription)* |
| **License / Usage Terms** | Open demo source (Apache 2.0) | Product page workbook terms | Product page workbook terms |

<p align="center">
  <img width="1920" height="890" alt="Core Takeoff and BOQ View" src="https://github.com/user-attachments/assets/3804afdf-52a1-436b-b30a-b7926833fc81" />
  <img width="1920" height="890" alt="Cost Dashboard and Diagnostics View" src="https://github.com/user-attachments/assets/9f95b6c3-8cef-4692-9848-e49748116995" />
  <img width="1920" height="890" alt="Pro Commercial Modules Preview" src="https://github.com/user-attachments/assets/7484ffd2-b6b4-47d6-8558-e49748116995" />
</p>

### Access Routes & Excel Compatibility

- **Preview Channel (Browser Trial):** Try the representative workflow online via the [Interactive Workflow Demo](https://hyvoid.github.io/Construction-Foundation-Quantity-Takeoff/).
- **Official Excel Workbook Download (Recommended):** Select either the **Free Core Edition (`$0`)** or the optional **Pro Edition** on one shared product page: [Access on Theseus Workshop](https://theseusworkshop.com/l/ncaol?utm_source=github&utm_medium=GitHub%20README).
- **Alternative Free Delivery Route (GitHub Request):** Prefer a Google Sheets copy? Leave your email address and this repository name in [GitHub Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions) to request a free download link *(delivery route only, not a separate edition)*.
- **Excel Compatibility Note:** Both `.xlsx` editions rely on modern dynamic-array functions (`LET` and auto-spilling ranges) and require **Microsoft Excel 365 or Excel 2021+**. Opening or editing the workbook directly in Google Sheets may trigger `#NAME?` or spill errors due to formula-engine differences; always download and open natively as `.xlsx` in desktop Excel.

---

## What It Helps You Track

This workbook bridges the gap between raw drawing measurements and defensible commercial figures—acting as your calculation, BBS, BOQ, and audit hub immediately after on-screen measurement in Bluebeam Revu, PlanSwift, AutoCAD, or Cubicost. *(Note: The full multi-sheet tracking, audit controls, and commercial outputs below run inside the Excel workbooks; the Browser Demo illustrates only a representative subset of the core calculation flow.)*

| Estimating Pain Point / Question | What the Workbook Handles | Decision or Deliverable Supported | Edition Scope |
| :--- | :--- | :--- | :---: |
| **Scattered substructure element math** | Centralizes circular bored piles, pile caps, pad footings, ground beams, short columns, and trench excavation in one structured input table (`02_Qty_Input`). | Unified, drawing-referenced quantity register without juggling separate calculators. | Free Core & Pro |
| **Disconnected geometry, volumes & shuttering** | Converts measured dimensions from Bluebeam, PlanSwift, AutoCAD, or PDFs into net concrete volume ($\text{m}^3$), category-specific contact formwork area ($\text{m}^2$), and bulked earthwork volume. | Accurate material quantities traceable back to each drawing ID. | Free Core & Pro |
| **Error-prone manual rebar detailing** | Auto-generates cutting lengths, total bar counts, linear metres, theoretical weight ($\text{kg}$ / tonnes), and cutting waste allowances grouped by diameter (`<16mm` vs. `>=16mm`) in `03_Reinforcement_Engine`. | Structured Bar Bending Schedule (BBS) and tonnage summary ready for pricing. | Free Core & Pro |
| **Copy-paste drift during tender pricing** | Links calculated earthwork, concrete, formwork, and rebar totals directly to central unit rates in `04_BOQ_Summary`. | Reconciled direct-cost Bill of Quantities (BOQ) that updates automatically on rate changes. | Free Core & Pro |
| **Bidding "blind" without sanity benchmarks** | Computes overall reinforcement intensity ($\text{kg/m}^3$) and division cost shares in `05_Cost_Dashboard`. | Fast diagnostic check against expected structural steel density ranges. | Free Core & Pro |
| **Silent input errors distorting bids** | Runs automated checks in `06_Validation` for missing depths, zero unit rates, unaligned rebar rows, and BOQ rounding discrepancies (`PASS` / `FAIL` / `WARNING`). | Pre-bid quality gate before numbers are used in a quote or purchase order. | Free Core & Pro |
| **Margin erosion, hidden site costs & revisions** | Adds margin/price-spike stress testing (`07`), underground ancillary checklists (`08`), formatted client PDFs (`09`), Rev A vs. Rev B VO deltas (`10`), and site order conversions + 3-supplier leveling (`11`). | Faster commercial bid packaging, variation claims, and jobsite procurement execution. | Pro Edition Only |

---

## Quick Start Workflow

Both Excel editions follow a sequential, numbered-tab Standard Operating Procedure (SOP) with zero manual formula dragging:

1. **Configure Local Rates & Site Allowances (`01_Parameters`):** Set your currency symbol, local unit rates for ready-mix concrete, excavation, formwork, and rebar (`<16mm` and `>=16mm`), plus your project's rebar waste percentage (default `3.0%`) and earthwork bulking factor.
2. **Enter Measured Drawing Dimensions (`02_Qty_Input`):** Paste or enter takeoff measurements from Bluebeam, PlanSwift, AutoCAD, or PDF drawings—including Element ID, Drawing Reference, Element Category (`Pile`, `Pile Cap`, `Beam`, `Column`, or `Earthwork`), dimensions, counts, and bar specifications.
3. **Review Auto-Generated BBS, BOQ & Diagnostics (`03`–`05`):** Dynamic array formulas automatically populate the Bar Bending Schedule (`03_Reinforcement_Engine`), Commercial BOQ (`04_BOQ_Summary`), and Cost & Rebar Intensity Dashboard (`05_Cost_Dashboard`).
4. **Verify Pre-Bid Integrity Checks (`06_Validation`):** Confirm that geometry completeness, rate checks, reinforcement alignment, and BOQ reconciliation all report `PASS`. At this point, your Free Core foundation estimate is complete and ready for commercial review.
5. ***(Optional — Pro Edition Only)* Price, Package, Track Revisions & Order (`07`–`11`):** Continue seamlessly into margin stress-testing (`07`), hidden-cost toggles (`08`), client-ready PDF proposal generation (`09`), Rev A/B Variation Order delta sheets (`10`), and mixer truckload / 12 m rebar / 3-supplier bid leveling (`11`).

> **Browser Demo vs. Workbook Note:** You can preview the representative dimension-to-quantity and pricing sequence (steps 1–3 in simplified form) right away in the [Interactive Workflow Demo](https://hyvoid.github.io/Construction-Foundation-Quantity-Takeoff/). Full multi-element BBS spilling, `06_Validation` audit flags, reusable local project files, and optional Pro tabs `07`–`11` require the Excel workbook (`.xlsx`).

---

## The Business Logic & Methodology

> **Core Principle:** A foundation bid is only as reliable as the traceability between drawing geometry, site consumption allowances, reinforcement weight, and commercial pricing. Mathematical validity in a spreadsheet does not automatically guarantee estimating validity.

### The Industry Logic Behind Foundation Estimates (and 4 Costly Blind Spots)

All four safeguards below are built directly into the **Free Core Edition (`01`–`06`)** and shared by the **Pro Edition**:

#### Blind Spot #1: Multi-File Drift (Treating Takeoff, Rebar, and Pricing as Separate Tasks)
- **What happens in practice:** Concrete volumes are calculated on one sheet, rebar weights are looked up in a second table, and totals are manually re-typed into a third quotation file.
- **Why the common approach fails:** When a drawing revision deepens a footing or a supplier updates the steel rate, manual links break or one table remains on an outdated assumption.
- **The consequence:** Small quantity or rate discrepancies compound across trades and can quietly erode contractor net margin before excavation begins.
- **How this workbook addresses it:** Enforces a single-source-of-truth pipeline:
  $$\text{Drawing Dimensions} \longrightarrow \text{Concrete / Formwork / Earthwork} \longrightarrow \text{Linked Rebar BBS} \longrightarrow \text{Priced BOQ} \longrightarrow \text{Automated Audit}$$
  Updating a dimension or rate once propagates automatically to every downstream tonnage table and BOQ total.

#### Blind Spot #2: Bottom-Line Tunnel Vision (Ignoring Rebar Intensity in $\text{kg/m}^3$)
- **What happens in practice:** An estimator reviews only the bottom-line dollar figure (for example, an illustrative `$85,400` total) to judge whether a tender feels reasonable.
- **Why the common approach fails:** A plausible total price can mask offsetting errors—such as an overlooked bar count or a millimeter-to-meter unit slip.
- **The consequence:** In an illustrative pad-footing and ground-beam package where typical steel density might sit near `80` to `130` $\text{kg/m}^3$ (depending on structural design), an unnoticed typo dropping intensity to `28` $\text{kg/m}^3$ creates a severe underbid, while spiking to `240` $\text{kg/m}^3$ prices the bid out of contention.
- **How this workbook addresses it:** `05_Cost_Dashboard` calculates overall **Reinforcement Intensity ($\text{kg/m}^3$)** automatically so you can sanity-check steel tonnage against structural concrete volume immediately.

#### Blind Spot #3: Quoting Net Geometry Instead of Site Consumption Reality
- **What happens in practice:** Suppliers are priced off raw net dimensions pulled straight from drawings without accounting for field execution losses or surface contact rules.
- **Why the common approach fails:** Net drawing geometry omits three operational realities: (1) rebar cutting off-cuts and laps (often configured between `3%` and `10%` depending on detailing), (2) soil bulking/swelling during excavation and haulage (commonly `15%` to `30%` above bank volume), and (3) element-specific shuttering geometry (bored piles require $0\text{ m}^2$ of standard formwork, caps and columns require perimeter area $2(L+W) \times H$, and beams require sides plus soffit).
- **The consequence:** Haulage truckloads, steel orders, and formwork labor are systematically understated compared to site consumption.
- **How this workbook addresses it:** `01_Parameters` centralizes configurable waste (pre-set at a `3.0%` baseline) and earthwork swelling factors, while category-driven `SWITCH` formulas apply the appropriate formwork geometry for each structural element.

#### Blind Spot #4: The "Silent Zero" Trap
- **What happens in practice:** Suppose an estimator enters `12` pile caps with lengths and widths, but accidentally leaves the depth cell blank—or omits the `<16mm` rebar rate.
- **Why the common approach fails:** Standard spreadsheet multiplication treats empty cells as zero without raising a formula error.
- **The consequence:** The workbook returns a clean, mathematically valid `$0` line item—making the tender look deceptively competitive (for example, quietly dropping `$18,000` of concrete and steel in an illustrative scenario) until materials are ordered on site.
- **How this workbook addresses it:** `06_Validation` actively scans for non-earthwork elements with positive counts and zero/missing depth, zero-value unit rates, misaligned reinforcement rows, and BOQ reconciliation mismatches before the estimate leaves your desk.

---

### Why Understanding Foundation Takeoff Logic Is Easy — But Applying It Yourself Breaks Down

Calculating one rectangular footing ($\text{Length} \times \text{Width} \times \text{Depth}$) takes seconds in any spreadsheet. Manual spreadsheets become fragile when dozens of mixed substructure elements, diameter-split steel tables, and commercial rates must remain synchronized across revisions:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Mixed Element Geometries** | Circular piles require $\pi (D/2)^2 H$ while rectangular caps, beams, and columns require $L \times W \times H$; mixing formulas in one column leads to accidental overwrites during drag-down. | A single dynamic `LET` formula in `02_Qty_Input` automatically branches between circular diameter geometry and rectangular dimensions per row. |
| **Category-Specific Formwork Rules** | Applying one shuttering formula across all concrete elements overstates pile/earthwork formwork or misses beam soffit areas. | Category-driven `SWITCH` logic assigns $0\text{ m}^2$ to piles and earthwork, perimeter shuttering $2(L+W) \times H$ to caps/columns, and $(2H+W) \times L$ to beams. |
| **Earthwork Bulking vs. Structural Concrete** | Mixing soil swelling factors into general volume columns corrupts structural concrete volumes or requires splitting earthwork into an unlinked tab. | `02_Qty_Input` applies the `01_Parameters` earthwork factor exclusively to `Earthwork`-categorized rows while preserving net volume for concrete. |
| **Diameter-Tiered Rebar Pricing (`<16mm` vs. `>=16mm`)** | Suppliers often price smaller stirrup/distribution bars differently from heavier main bars; manual filtering breaks whenever bar sizes change. | `03_Reinforcement_Engine` calculates cutting lengths, bar counts, theoretical weight ($D^2 \times \text{constant}$), and waste, while `04_BOQ_Summary` aggregates automatically via `SUMIFS` by diameter threshold. |
| **Row Additions & Dynamic Spill Ranges** | Inserting new foundation elements in a static sheet forces manual formula dragging and risks leaving new rows outside `SUM` ranges. | Pre-wired dynamic-array formulas auto-expand as rows are added to `02_Qty_Input`, keeping BBS, BOQ, and dashboard totals synchronized. |
| **Incomplete Input Auditing** | Missing heights, blank rates, or broken row alignments produce silent `$0` values that pass casual visual review. | `06_Validation` evaluates geometry, pricing, reinforcement row alignment, and BOQ rounding totals via automated `PASS` / `FAIL` / `WARNING` flags. |

---

### Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Common DIY / Manual Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Building a repeatable substructure takeoff** | Rebuilding or patching old project files, manually fixing broken `SUM` ranges and circular vs. rectangular formulas each tender. | Provides a standardized, zero-macro SOP (`01`–`06`) where raw measurements enter once and flow automatically through BBS and BOQ tables. |
| **Re-pricing after a drawing addendum or rate change** | Hunting across disconnected concrete, rebar, and pricing tabs to ensure every manual copy-paste was updated. | Updates all affected concrete, formwork, steel tonnage, and BOQ line amounts live from a single parameter or input edit *(with automated Rev A vs. Rev B delta tracking in Pro tab `10`)*. |
| **Sanity-checking an estimate before submission** | Spot-checking a few rows by hand and hoping no blank dimension or zero unit rate slipped into the bid total. | Combines automated `06_Validation` integrity checks with a live reinforcement intensity ($\text{kg/m}^3$) diagnostic in `05_Cost_Dashboard`. |
| **Moving from direct-cost BOQ to client quote & site orders** | Manually re-formatting BOQ rows into a client proposal, adding ad-hoc hidden allowances, and calculating truckloads/bar counts on scratch paper. | Keeps Free Core clean for manual commercial packaging—or automates margin stress-testing, hidden-cost toggles, print-ready PDFs, and supplier bid leveling in optional Pro tabs `07`–`11`. |

---

## Who Uses It & Supported Scenarios

### Intended Users

- **Small General Contractors & Local Builders:** Price residential and light-commercial footings, grade beams, pile caps, and concrete packages cleanly without enterprise estimating overhead.
- **Junior Quantity Surveyors (QS) & Entry-Level Estimators:** Follow a transparent, auditable BOQ & BBS structure that embeds practical commercial checks and simplifies senior review.
- **Concrete, Formwork & Rebar Subcontractors:** Convert structural drawing measurements into diameter-grouped steel tonnage summaries, shuttering areas, and trade quotes quickly.
- **Site Engineers & Project Managers:** Cross-check subcontractor proposals, verify steel and concrete requisitions, and flag anomalies using objective $\text{kg/m}^3$ benchmarks.
- **Civil Engineering Students, Interns & Freelance Estimators:** Practice connecting structural geometry to commercial tendering inside an unlocked, formula-transparent Excel model.

### Supported Project Scenarios

- **Substructure Tender Pricing *(Free Core & Pro)*:** Convert dimensions measured in PlanSwift, Bluebeam Revu, Cubicost, or AutoCAD into a priced substructure BOQ and BBS.
- **Rebar Procurement Aggregation *(Free Core & Pro)*:** Summarize total steel tonnage by bar-size tier (`<16mm` and `>=16mm`) with configurable cutting waste allowances.
- **Subcontractor Quote Benchmarking *(Free Core & Pro)*:** Evaluate third-party foundation bids by checking division cost shares and reinforcement intensity ($\text{kg/m}^3$).
- **Commercial Bid Packaging, Variations & Jobsite Ordering *(Pro Edition)*:** Stress-test steel/concrete price spikes (`07`), account for blinding/pumps/over-excavation (`08`), issue client PDF quotes (`09`), document Rev A/B Variation Order claims (`10`), and convert BOQ quantities into concrete mixer loads, 12 m rebar counts, and 3-supplier bid comparisons (`11`).

### Out-of-Scope Cases & Engineering Disclaimer

- **What This Workbook Does Not Replace (By Design):** It does **not** replace CAD, BIM, or on-screen measurement software (such as PlanSwift, Bluebeam Revu, AutoCAD, or Cubicost) for drawing markups, nor does it replace licensed structural engineering analysis software (ETABS, STAAD.Pro, SAFE) or multi-user enterprise ERP suites.
- **Adaptations Requiring Manual Review:** Non-standard geometries (such as battered retaining walls, stepped footings, or post-tensioned slabs) are not natively categorized in the default `SWITCH` rules and require manual breakdown or formula verification if adapted. Full-building MEP, finishes, and superstructure scopes are better handled by broader estimating workbooks (see [Companion Tools](#companion-tools)).
- **Engineering Verification:** This toolkit automates quantity takeoff math, BBS aggregation, and commercial BOQ pricing only. Always verify detailing rules, lap lengths, waste factors, formwork allowances, and unit rates against project-specific structural drawings, local building codes, and geotechnical conditions.

---

## Technical Details

<details>
<summary>Expand for workbook architecture, data flow, formula reference, worked example, validation rules & browser demo scope</summary>

### Workbook Architecture

The shared **Free Core Engine (`01`–`06`)** is structured as a controlled six-sheet calculation chain (identical in both Free Core and Pro editions):

| Sheet | Role | Primary Output |
| :--- | :--- | :--- |
| `01_Parameters` | Central parameter configuration | Currency, material unit rates, reinforcement weight constant (`0.006165`), waste allowance (`3.0%` default), earthwork factor |
| `02_Qty_Input` | Primary data-entry layer (`A:K` manual inputs; `L:P` calculated) | Element quantities, concrete volume, formwork area, reinforcement parameters |
| `03_Reinforcement_Engine` | Formula-driven BBS engine | Cutting length, bar counts, linear metres, theoretical net weight, total tonnes with waste |
| `04_BOQ_Summary` | Commercial aggregation | Six predefined BOQ items (earthwork, pile concrete, structural foundation concrete, formwork, rebar `>=16mm`, rebar `<16mm`), rates, and total cost |
| `05_Cost_Dashboard` | Management diagnostics | Total cost, material quantities, cost structure shares, reinforcement intensity ($\text{kg/m}^3$) |
| `06_Validation` | Integrity and error checking | Geometry completeness, rate validity, reinforcement row alignment, and BOQ reconciliation status |

In the optional **Pro Edition (`07`–`11`)**, five downstream modules connect to `02_Qty_Input`, `03_Reinforcement_Engine`, and `04_BOQ_Summary` without altering core takeoff formulas:

| Optional Pro Sheet | Role | Primary Output |
| :--- | :--- | :--- |
| `07_Bid_Pricing_Simulator` | Margin & stress-test engine | Overhead, contingency, net margin pricing, and steel/concrete price-spike break-even red line |
| `08_Hidden_Costs_Guard` | Substructure allowance guard | Blinding concrete, working-space excavation, cut-fill-disposal balance, pump & ancillary toggles |
| `09_Client_Proposal_PDF` | Client-facing commercial quote | Print-ready PDF proposal, hidden unit-rate markup spreading, and 10 selectable scope exclusions |
| `10_Revision_VO_Tracker` | Change-order audit engine | Rev A baseline snapshot vs. Rev B delta quantities, cost impact, and printable VO claim sheet |
| `11_Procurement_&_Bid_Leveling` | Site ordering & quote comparison | Concrete truckloads (with short-load alert), 12 m rebar bar counts, plywood sheets, and 3-supplier bid leveling |

#### Browser Demo Implementation Scope
The GitHub Pages [Interactive Workflow Demo](https://hyvoid.github.io/Construction-Foundation-Quantity-Takeoff/) is a static browser walkthrough built to demonstrate the representative geometry-to-cost flow on sample or user-typed inputs. It intentionally omits dynamic Excel workbook persistence, full multi-row `03_Reinforcement_Engine` BBS exports, `06_Validation` audit reconciliation, and Pro commercial modules `07`–`11`.

### Core Data Flow

```text
Measured Drawings / Takeoff Data
            |
            v
    02_Qty_Input
            |
      +-----+-----+
      v           v
03_Reinforcement  04_BOQ_Summary  ---> [Optional Pro: 07 to 11 Commercial Modules]
      |           |
      +-----+-----+
            v
    05_Cost_Dashboard
            |
            v
      06_Validation

01_Parameters
      |
      +------> shared assumptions and unit rates
```

### Formula-Level Controls for Key Estimating Traps

1. **Preventing stale BOQ rates (Blind Spot #1):** All unit rates live in `01_Parameters`, and `04_BOQ_Summary` computes line amounts dynamically (`=Quantity*Unit_Rate`, reconciled via `=SUM(F5:F10)`).
2. **Preventing disconnected steel tonnage (Blind Spot #1 & #3):** `03_Reinforcement_Engine` filters reinforced rows directly from `02_Qty_Input`, deriving linear metres and converting to metric tonnes with waste: `=(tot_m*(den*dia*dia)*(1+waste))/1000`.
3. **Catching "Silent Zero" missing dimensions (Blind Spot #4):** `06_Validation` flags non-earthwork rows where count `>0` and depth `<=0`:

```excel
=IF(
  COUNTIFS(
    '02_Qty_Input'!C:C,"<>Earthwork",
    '02_Qty_Input'!H:H,">0",
    '02_Qty_Input'!F:F,"<=0"
  )=0,
  "PASS",
  "FAIL"
)
```

### Illustrative Worked Example

Consider a foundation package containing piles, pile caps, ground beams, short columns, and excavation with sample inputs:

| Input | Example Value |
| :--- | ---: |
| Pile diameter | 0.60 m |
| Pile depth | 18.00 m |
| Pile quantity | 24 |
| Pile cap length | 2.40 m |
| Pile cap width | 2.40 m |
| Pile cap depth | 0.80 m |
| Pile cap quantity | 6 |
| Main reinforcement diameter | 20 mm |
| Main reinforcement quantity | 16 bars / element |

`02_Qty_Input` evaluates circular piles via diameter geometry and rectangular pile caps via $\text{Length} \times \text{Width} \times \text{Depth}$, while applying the earthwork factor strictly to excavation rows. `03_Reinforcement_Engine` filters reinforced elements, calculates cutting lengths and total linear metres, and converts weight to metric tonnes using the diameter constant and waste allowance. `04_BOQ_Summary` aggregates all six cost items and `05_Cost_Dashboard` reports total cost, concrete volume, steel tonnage, earthwork volume, and reinforcement intensity ($\text{kg/m}^3$).

### Core Formula Reference

<details>
<summary>Element Geometry</summary>

```excel
=LET(
    len, D5:INDEX(D:D, COUNTA(A:A)),
    wid, E5:INDEX(E:E, COUNTA(A:A)),
    hgt, F5:INDEX(F:F, COUNTA(A:A)),
    dia, G5:INDEX(G:G, COUNTA(A:A)),
    IF(dia>0, 3.1415926*(dia/2)^2*hgt, len*wid*hgt)
)
```

</details>

<details>
<summary>Earthwork Quantity</summary>

```excel
=LET(
    u_vol, L5#,
    qty, H5:INDEX(H:H, COUNTA(A:A)),
    cat, C5:INDEX(C:C, COUNTA(A:A)),
    IF(
        cat="Earthwork",
        u_vol*qty*'01_Parameters'!$B$13,
        u_vol*qty
    )
)
```

</details>

<details>
<summary>Formwork Calculation</summary>

```excel
=LET(
    cat, C5:INDEX(C:C, COUNTA(A:A)),
    len, D5:INDEX(D:D, COUNTA(A:A)),
    wid, E5:INDEX(E:E, COUNTA(A:A)),
    hgt, F5:INDEX(F:F, COUNTA(A:A)),
    qty, H5:INDEX(H:H, COUNTA(A:A)),
    SWITCH(
        cat,
        "Pile", 0,
        "Earthwork", 0,
        "Pile Cap", 2*(len+wid)*hgt*qty,
        "Beam", (2*hgt+wid)*len*qty,
        "Column", 2*(len+wid)*hgt*qty,
        0
    )
)
```

</details>

<details>
<summary>Reinforcement Weight</summary>

```excel
=LET(
    dia, C5#,
    tot_m, F5#,
    den, '01_Parameters'!$B$11,
    waste, '01_Parameters'!$B$12,
    (tot_m*(den*dia*dia)*(1+waste))/1000
)
```

Default `01_Parameters` settings define the theoretical-weight constant as `0.006165` and the baseline reinforcement waste allowance as `3.0%`.

</details>

<details>
<summary>BOQ Aggregation</summary>

```excel
=SUMIFS(
    '02_Qty_Input'!M:M,
    '02_Qty_Input'!C:C,
    "Earthwork"
)
```

```excel
=SUMIFS(
    '03_Reinforcement_Engine'!I:I,
    '03_Reinforcement_Engine'!C:C,
    ">=16"
)
```

```excel
=SUM(F5:F10)
```

</details>

<details>
<summary>Reinforcement Intensity Indicator (Dashboard)</summary>

```excel
=LET(
    conc_vol, '04_BOQ_Summary'!$D$7,
    rebar_ton, '04_BOQ_Summary'!$D$9+'04_BOQ_Summary'!$D$10,
    IF(conc_vol>0,(rebar_ton*1000)/conc_vol,0)
)
```

</details>

### Validation Rules (`06_Validation`)

| Field / Check | Rule | Error Behavior |
| :--- | :--- | :--- |
| Geometry completeness | Non-earthwork elements with a positive count must have a positive height/depth. | `FAIL` |
| Unit-rate validity | Configured concrete, excavation, formwork, and reinforcement rates must be greater than zero. | `WARNING` |
| Reinforcement alignment | Generated reinforcement rows must align with input elements containing reinforcement data. | `MISMATCH` |
| BOQ reconciliation | BOQ total must equal the sum of line-item quantity multiplied by unit-rate values after rounding. | `ERR` |
| Dynamic-array integrity | Formula spill ranges must remain unobstructed by manually entered values or merged cells. | `#SPILL!` requires clearing obstructing cells |

### Technical Assumptions & Limitations

- **Spreadsheet Engine Requirement:** Uses `LET`, `SWITCH`, and dynamic-array spill ranges (`#`), requiring **Microsoft Excel 365 or Excel 2021+**. Older desktop Excel versions and direct Google Sheets conversion are not supported.
- **Measurement Basis:** Core formulas assume metric dimensions ($\text{m}$ for element geometry, $\text{mm}$ for rebar diameter) and the standard steel unit-weight constant (`0.006165` $\text{kg/m}$ per $\text{mm}^2$ of $D^2$).
- **Single-Currency Workbook:** Each workbook instance prices all BOQ items in one configured currency symbol from `01_Parameters`.
- **Unobstructed Spill Ranges:** Manually typing below calculated columns (`L:P` on `02_Qty_Input` or spilled arrays on `03_Reinforcement_Engine`) will trigger `#SPILL!` until cleared.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback across both the Free Core and optional Pro editions. You can ask questions, suggest improvements, report issues, or follow updates through the links below:

- **Questions & workflow fit:** [Ask about footing, pile, beam, or column inputs, BOQ outputs, edition differences, or request a free download link](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest new structural elements, measurement rules, validation checks, or commercial reports](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the foundation QTO issue form](https://github.com/HyVoid/Construction-Foundation-Quantity-Takeoff/issues/new?template=bug-report.yml)
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*When reporting a bug, please include your edition (Free Core or Pro), element type, worksheet name, synthetic input dimensions, affected bar size or quantity, and expected versus actual result. Privacy reminder: Share anonymized or sample data only—do not upload confidential client drawings, live tender documents, proprietary structural design files, or real supplier quotes.*

---

## About Theseus Workshop

**Practical Tools for Clearer Business Decisions.**

Theseus Workshop turns recurring operational and industry logic into editable, unlocked Excel workbooks and operational guides. We build focused spreadsheet systems for teams and independent operators who need traceable calculations in familiar tools.

- **Get this workbook (Free Core & Pro Edition):** [View Construction Foundation QTO & Rebar BBS Calculator in the Workshop](https://theseusworkshop.com/l/ncaol?utm_source=github&utm_medium=GitHub%20README)
- **Explore all nine domains on GitHub:** [Business Decision Toolbox](https://github.com/HyVoid/business-decision-toolbox)
- **Publisher standards and background:** [About Theseus Workshop](https://github.com/HyVoid/HyVoid)

### Companion Tools

Explore adjacent Excel workbooks covering other stages of construction estimating, budgeting, and project cost control:

- **[construction-estimating](https://github.com/HyVoid/construction-estimating)** — Standardize full-scope tender estimating and turn completed estimates into reusable unit-cost libraries.
- **[Residential-Construction-Estimating](https://github.com/HyVoid/Residential-Construction-Estimating)** — Build residential BOQ estimates and track approved budgets against actual spending by division.
- **[AIA-Construction-Estimating](https://github.com/HyVoid/AIA-Construction-Estimating)** — Compare baseline estimates against tracked actual costs and progress billing using AIA-standard formats.
- **[construction-project-management](https://github.com/HyVoid/construction-project-management)** — Integrate budgets, approved change orders, actual costs, progress billing, and cash flow in one project control workbook.
- **[tunnel-cost-estimating](https://github.com/HyVoid/tunnel-cost-estimating)** — Estimate drill-and-blast tunnel excavation, support, equipment, and labor into a structured civil BOQ.

---

## License

The open documentation, methodology notes, and browser demo source assets in this repository are released under the **Apache License 2.0** (see [`LICENSE`](LICENSE) for complete terms).

Distributed Excel workbook editions (`.xlsx`, including the Free Core Edition and optional Pro Edition obtained via Theseus Workshop) are governed by their respective product access and usage terms on the product page.

---

## Keep Thinking with Theseus Workshop

Every repository in Theseus Workshop documents the logic behind a recurring operational decision. Pick up where it helps most:

1. **Put this method to work:** [View Construction Foundation QTO & Rebar BBS Calculator in the Workshop](https://theseusworkshop.com/l/ncaol?utm_source=github&utm_medium=GitHub%20README) to compare Free Core and Pro editions, inspect workbook previews, and download the editable Excel workbook.
2. **Read the logic behind the numbers:** [Explore Construction & Project Controls in the Journal](https://blog.theseusworkshop.com/solutions/construction-project-controls) for operational guides on scheduling rules, progress measurement, and construction cash curves.
3. **Look through other operational domains:** [Browse the Workshop](https://theseusworkshop.com/) to inspect editable workbooks and free starter sheets across nine domains. Buying is optional.
4. **Follow for the long term:** [Subscribe by email](https://theseusworkshop.com/subscribe) or follow the [RSS feed](https://blog.theseusworkshop.com/feed.xml) for quiet notes on new operational guides, free starter sheets, and domain workbooks.

---

**Theseus Workshop**  
*Stay Curious. Choose Thoughtfully. Deliver Reliably.*

Build the judgment everyday work rarely teaches.  
**Keep thinking with Theseus Workshop.**
