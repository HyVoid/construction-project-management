# Construction Project Management & Cash Flow Excel Template — Lightweight PMO Workbook for Budget, Progress Billing, Holdback, Change Orders & Invoicing

<img width="2880" height="1428" alt="Construction Project Management & Cash Flow Excel Template Dashboard Preview" src="https://github.com/user-attachments/assets/5c299a89-204b-4cde-a4a2-1851375b573c" />

[![License: Apache 2.0 (Docs & Demo)](https://img.shields.io/badge/License-Apache%202.0%20(Docs%20%26%20Demo)-blue.svg)](LICENSE)
![Format: Offline Excel Workbook](https://img.shields.io/badge/Format-Offline%20Excel%20(.xlsx)-1E3A8A.svg)
![Browser Trial: Interactive Workflow Demo](https://img.shields.io/badge/Browser%20Trial-Interactive%20Workflow%20Demo-217346.svg)
![Status: Actively Maintained](https://img.shields.io/badge/Status-Actively%20Maintained-0F766E.svg)

A reusable, offline **Microsoft Excel (`.xlsx`)** project control and cash flow workbook built for **Construction Management (CM) firms, small and mid-sized general contractors, independent builders, project managers, and owner's representatives**.

Designed as a lightweight PMO (Project Management Office) operating workbook across **14 linked worksheets**, it connects project setup, budget vs. committed and actual cost control, milestones, Schedule of Values (SOV) progress billing, holdback (retainage), change orders, contractor payment certifications, client receipts, auto-numbered invoices, a centralized document register, and rolling cash flow forecasts inside one unified data model. Enter each project record once in clean input tables, and review synchronized schedules, invoices, and executive KPIs without rebuilding spreadsheets from scratch on every new job.

> **Try the workflow:** [Open the interactive browser trial](https://hyvoid.github.io/construction-project-management/) — Explore a representative workflow showing how contract budgets, variations, holdbacks, and cash runway interact in your browser. This experience demonstrates the core decision logic; it does not include the full 14-module analysis, editable registers, or invoice generation capabilities of the Excel workbook.
>
> **Use the Excel workbook:** [View full walkthrough & get the Complete Offline Excel Workbook](https://www.theseusworkshop.com/l/ftbvja?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=construction-project-management) — One-time purchase for the unlocked `.xlsx` workbook, reusable across unlimited projects and backed by a 30-day money-back guarantee.

---

## Browser Demo vs. Complete Excel Workbook at a Glance

This product is offered as one **Complete Offline Excel Workbook (`.xlsx`)**, paired with a free **Browser Demo** on GitHub Pages. The Browser Demo is a limited trial experience designed to help you see how the commercial factors interact before purchasing; all full project tracking, registers, invoicing, and local project reuse take place in the Microsoft Excel workbook.

| Capability / Component | Browser Demo *(Trial Experience)* | Complete Excel Workbook (`.xlsx`) |
|---|---|---|
| **Best For** | Exploring a representative KPI and cross-factor cash flow walkthrough in ~60 seconds | Running active and future construction projects from contract award to closeout |
| **Access & Commercial Terms** | Free in browser (no signup required) | Small one-time purchase on [Theseus Workshop](https://www.theseusworkshop.com/l/ftbvja?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=construction-project-management) · instant download · 30-day money-back guarantee |
| **Offline Use & Data Handling** | Browser preview session *(do not enter confidential production data without independently reviewing current privacy terms)* | **100% local offline `.xlsx` file** for Microsoft Excel (Windows & Mac); project pricing, vendor rates, and margins stay on your device |
| **Save & Reuse Across Projects** | Preview session only; resets in browser | Save a master template with your company defaults and **reuse across unlimited projects** |
| **Core Financial & Cash Flow Logic** | Representative interactive preview of budget, VO, holdback, and cash runway linkages | Full unified 14-worksheet data model with unlocked formulas and validation guardrails |
| **Project Baseline & Cost Control** | — *(not editable as full registers)* | `Parameters`, `Project Setup`, `Budget` (CSI or custom trades), `Milestones`, and `Actual Costs` |
| **Commercial Registers (SOV, VOs, AP/AR & Holdback)** | — *(representative summary only)* | `Change Orders`, `Progress Billing`, `Holdback`, `Contractor Payments`, and `Client Receipts` |
| **Operational & Executive Outputs** | Interactive KPI & dashboard preview only | `Cash Flow` forecast, `Document Register`, print/PDF-ready auto-numbered `Invoice Template`, and `Executive Dashboard` |
| **License Scope** | Documentation & demo source code under Apache 2.0 | Commercial workbook license terms shown at checkout |

---

## What It Helps You Track

Construction projects rarely fail because a team forgot to track one number—they stall because contract values, committed costs, progress claims, holdbacks, and cash timing drift out of sync. The Excel workbook maps each recurring commercial question to structured inputs, automated links, and clear outputs:

| User Question / Operational Problem | What the Workbook Handles | Result or Decision Supported |
|---|---|---|
| **What is our real contract value after scope changes?** | Logs every scope change in `Change Orders` with formal approval status and financial impact; rolls only approved variations into the baseline. | Separates **Revised Contract Value** (`Original Contract + Approved VOs`) from quarantined pending requests so `% complete` and margin stay accurate. |
| **Are trades drifting over budget before invoices are paid?** | Tracks `Budget`, approved/committed costs, `Actual Costs`, and remaining budget side by side by CSI MasterFormat or plain-English trade categories. | Flags trade overruns early before you certify or commit the next contractor package. |
| **How much can we bill this period without double-counting?** | Calculates Schedule of Values (SOV) progress in `Progress Billing` (`Previous Certified + Current Period = Cumulative Billing`) against the revised contract. | Produces accurate current-period net billing and remaining contract value. |
| **How much earned money is actually locked in holdback (retainage)?** | Splits every certified claim in `Holdback` into certified value, accrued retainage, release dates, released amounts, and remaining balance. | Prevents treating locked retainage as spendable cash and tracks release milestones at closeout. |
| **How do we issue clean invoices without manual Word typos?** | Pulls verified progress billing, cumulative totals, holdback deductions, and sequential invoice IDs directly into `Invoice Template`. | Generates consistent, print/PDF-ready client invoices via standard Excel export with no complex macros. |
| **Will we hit a cash crunch over the next 30–60 days?** | Feeds contractor payment certifications (`Contractor Payments`), client invoice due dates and receipts (`Client Receipts`), and incurred costs into `Cash Flow`. | Shows opening cash, expected inflows, scheduled payables, and rolling projected liquidity weeks ahead. |
| **Is a job falling behind schedule as well as over budget?** | Links key delivery dates and monthly `% complete` in `Milestones` alongside progress billing and cost variance on `Executive Dashboard`. | Lets management compare schedule progress against billing pace and budget burn on one screen. |
| **Where is the latest drawing, variation, or payment certificate?** | Maintains a centralized `Document Register` indexing drawings, contracts, variations, certificates, and invoices with current status. | Provides fast auditability for owners, lenders, and internal reviews without digging through email threads. |

*Note: The Browser Demo illustrates how selected KPIs and cash flow outputs react to changing inputs; all 14 operational registers, validation checks, and print-ready invoice outputs require the Excel workbook.*

---

## Quick Start Workflow

The workbook separates one-time configuration from recurring weekly updates so you can reuse the exact same clean master file on every new build:

```text
  [1. Parameters & Setup]  ──▶  [2. Plan & Baseline]  ──▶  [3. Weekly Logs (Single Entry)]  ──▶  [4. Executive Outputs]
  Company info, tax,            Budget, Cost Codes,        Actual Costs, Change Orders,           Executive Dashboard,
  holdback % & invoice          Milestones &               Progress Billing, Holdback,            Auto-Numbered Invoice
  numbering rules               Document Register          Contractor & Client Payments           & Rolling Cash Flow
```

1. **Configure company defaults (`Parameters` & `Project Setup`):** Set your company details, tax rates, default holdback percentage, and sequential invoice numbering rules once to create a reusable master template. For each new job, enter client details, original contract sum, and key project dates.
2. **Establish the project baseline (`Budget`, `Milestones` & `Document Register`):** Enter your approved trade budget using CSI MasterFormat codes or your own plain-English trade categories, add key project milestones, and log initial baseline contracts and drawings.
3. **Log site activity once as it happens (Operational Logs):** Record incurred costs (`Actual Costs`), scope changes (`Change Orders`), certified progress draws (`Progress Billing` and `Holdback`), subcontractor payment claims (`Contractor Payments`), and client invoice dates and payments (`Client Receipts`). Dropdown validation keeps codes and vendor names consistent across tabs.
4. **Review live dashboards, cash runway & issue invoices (`Cash Flow`, `Invoice Template` & `Executive Dashboard`):** Check budget variances, overdue receivables, upcoming contractor payables, and projected cash runway before approving commitments, then print or **Save as PDF** directly from the auto-populated `Invoice Template`.

> **Browser Demo vs. Workbook Workflow:** In the [Browser Demo](https://hyvoid.github.io/construction-project-management/), you can test a guided preview of Step 4's cross-factor dashboard logic to see how changes in variations, holdbacks, and payment timing affect cash position. Full project setup, baseline entry, weekly operational logs, document indexing, and PDF invoicing (Steps 1–4) require the Complete Offline Excel Workbook.

---

## The Business Logic & Methodology

### The Industry Logic Behind Construction Cash & Cost Control (and 4 Costly Blind Spots)

> *In construction, paper profit, certified progress, actual cash, and contractual obligations do not move at the same speed.*

Basic bookkeeping tools and disconnected spreadsheets typically report fragments of what *already happened*—often after working capital or project margin has quietly eroded. This workbook embeds four standard construction commercial controls to address the blind spots that most frequently cause stress on active jobs:

#### 1. The "Static Contract" Blind Spot (Change Order Drift)
- **What happens in practice:** Teams continue measuring `% complete` and remaining billing against the original signed contract—or conversely, treat verbal, unapproved client extras as guaranteed revenue.
- **Why it fails:** On an illustrative **$400,000** contract with **$30,000** in approved variations and **$15,000** in unapproved site requests, working off a stale baseline distorts earned progress and margin while leaving unapproved scope creep unmonitored.
- **How the workbook handles it:** Every scope change is logged in `Change Orders` with an explicit approval status and financial impact. Only **approved** variations roll automatically into **Revised Contract Value** (`Original Contract + Approved VOs`); pending requests remain quarantined until signed.

#### 2. The "Invoice = Cash" Blind Spot (The Holdback / Retainage Trap)
- **What happens in practice:** A PM certifies an illustrative **$50,000** progress claim and treats the full $50,000 as spendable cash for next month's subcontractor bills, while tracking retainage release dates in scattered emails.
- **Why it fails:** Standard construction contracts withhold **Holdback (Retainage)**—commonly **5% to 10%** of every certified draw—until substantial completion or statutory release. On a $50,000 claim at 10%, **$5,000 remains locked**, creating an immediate working-capital gap and risking missed release claims at closeout.
- **How the workbook handles it:** Every progress claim automatically separates **Certified Value**, **Holdback Accrued / Released / Remaining**, and **Net Collectible Receivable** (`Certified Amount - Holdback - Prior Receipts`), with dedicated tracking for holdback percentages and release dates.

#### 3. The "Rearview Mirror" Blind Spot (Committed Cost vs. Paid Cost)
- **What happens in practice:** Teams evaluate budget health by summing contractor and supplier invoices they have *already paid*.
- **Why it fails:** Contractor invoices and payment certificates often lag **30 to 60 days** behind actual site commitments. Monitoring only paid bills can conceal an illustrative **$18,000** trade overrun until the firm is already legally committed to paying it.
- **How the workbook handles it:** Each cost category tracks **Budget**, **Approved / Committed Cost**, **Actual Cost**, and **Remaining Budget** side by side so variances surface before new packages are certified or committed.

#### 4. The "Paper Margin" Blind Spot (Cash Timing Mismatch)
- **What happens in practice:** Because overall gross margin looks healthy on paper, a team approves early material buyouts or optional contractor releases without checking exact client receipt timing.
- **Why it fails:** Subcontractors commonly expect payment in **15–30 days**, whereas client progress invoices may take **45–60 days** to clear. Even a profitable job can face a liquidity squeeze when payables peak two weeks before client cash arrives.
- **How the workbook handles it:** Incurred costs, contractor payment approvals, client invoice due dates, and actual receipts feed directly into `Cash Flow` (`Opening Cash + Expected Receipts - Scheduled Payments = Projected Cash Position`), exposing timing gaps weeks ahead.

---

### Why Understanding the Rules Is Easy — But Applying Them Manually Breaks Down

Each rule above is straightforward in isolation. In practice, construction control breaks down in homemade spreadsheets because **one site event triggers multiple downstream financial updates at once**. When a manager is juggling site coordination, bids, and billing, remembering to update every cross-linked tab without double-counting or breaking a `SUM` range becomes fragile:

| Interacting Site Event | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
|---|---|---|
| **Client approves a Change Order** | Trade budget is updated on one sheet, but the billing denominator remains fixed on the original contract—quietly distorting `% complete` and margin. | Approving a record in `Change Orders` automatically updates Revised Contract Value, SOV remaining billing, projected holdback, and `Executive Dashboard` KPIs. |
| **Certifying monthly Progress Billing (SOV)** | Prior claims get double-counted, holdback is calculated on the wrong base, or manual Word/PDF invoices receive duplicate or skipped invoice numbers. | `Progress Billing` separates cumulative and current-period claims, links holdback rates from `Parameters`, and feeds sequential invoice IDs directly into `Invoice Template`. |
| **Contractor submits a payment claim** | The claim is re-typed into separate budget and cash sheets—or omitted until paid—leaving management blind to upcoming 30-day cash commitments. | Single entry in `Contractor Payments` links certification status, cost-code remaining budget, and scheduled cash outflow in `Cash Flow`. |
| **Client delays payment by 2 weeks** | Today's bank balance still looks comfortable, prompting approval of an optional buyout that triggers a cash shortfall two weeks later. | Overdue invoice status in `Client Receipts` updates projected liquidity and reveals the real cash buffer in `Cash Flow`. |
| **Launching a new project** | Teams duplicate last year's folder, manually delete old rows, and risk leaving stray numbers or broken `#REF!` links behind. | Clean separation of `Parameters`, baseline tabs, and input logs lets you save one reusable master file and initialize new jobs consistently. |

---

### Cross-Factor Control in Action: An Illustrative Month-4 Buyout Decision

Consider an illustrative **7-month commercial fit-out** entering **Month 4**. A supplier offers a discount if you approve a **$22,000 optional early material buyout** today. Looking only at **$68,000 cash on hand**, **$170,000 remaining to bill**, and a **15% gross margin**, approving the purchase seems safe.

When the workbook interlocks all commercial factors on one screen, a different picture emerges:

| Decision Factor | Illustrative Project Snapshot | What a Casual Check Sees | What the Interlocked Workbook Reveals |
|---|---:|---|---|
| **Revised Contract (Base + Approved VOs)** | **$480,000** | $450K base + $30K approved VOs | True baseline locked (*$18K pending VO excluded until formally approved*). |
| **Budget vs. Approved / Committed Cost** | **$408K / $312K** | 76.5% committed; $245K paid so far | Trade costs remain within budget—no hidden cost-code overrun yet. |
| **Certified Progress Billing (SOV)** | **$310,000** | ~65% billed; $170K remaining | Billing pace aligns cleanly with project milestones. |
| **Holdback / Retainage Withheld (10%)** | **$31,000** | Often omitted in rough cash math | **$31K is earned on paper but locked until statutory/contractual release.** |
| **Client Cash Actually Received** | **$235,000** | — | Net collectible billed is $279K ($310K − $31K), leaving **$44K still unpaid**. |
| **Cash on Hand vs. 30-Day Payables** | **$68,000 / $56,000** | "$68K in the bank feels comfortable" | Only a **$12,000 safety buffer** remains if the client's $44K draw slips by 2 weeks. |

**Decision supported:** Approving the $22,000 buyout immediately would push near-term outflows to **$78,000** against **$68,000** in cash—creating a **-$10,000 shortfall** if the $44K client receipt clears slightly late. Instead of risking a cash crunch, the PM holds the optional buyout until the client payment lands.

---

### Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Common DIY / Manual Approach | How This Workbook Handles It |
|---|---|---|
| **Cross-tab consistency on recurring updates** | Budget, billing, holdback, and cash flow live in separate tabs or files updated manually, increasing copy-paste rework and reconciliation time. | Uses a unified 14-module single-entry data model where inputs flow automatically into schedules, cash forecasts, and KPI dashboards. |
| **Client progress invoicing** | Re-typing cumulative claims, retainage deductions, and invoice numbers into separate Word or spreadsheet templates each month. | Auto-populates a print/PDF-ready `Invoice Template` with sequential numbering directly from verified `Progress Billing` and `Holdback` records. |
| **Reusing standards across multiple projects** | Stripping out old numbers from a prior job's file, often leaving inconsistent layouts, ad-hoc formulas, or missing checks across projects. | Stores company settings in `Parameters` so one master workbook can be duplicated cleanly for every new build. |
| **Document & audit readiness** | Searching through email threads and local folders when an owner, lender, or partner asks for variation or certificate status. | Provides a built-in `Document Register` linked to project workflows for quick status lookup. |
| **Software overhead vs. enterprise ERP** | Enterprise platforms (e.g., Procore, CMiC) require recurring annual subscriptions, IT onboarding, and per-seat fees that exceed small-team needs; DIY sheets cost time in ongoing maintenance. | Delivers a structured, offline Excel control system for a one-time purchase with no subscription lock-in, while keeping final approvals and file governance under your team's direct control. |

---

## Who Uses It & Supported Scenarios

### Intended Users
- **Construction Management (CM) Firms & Independent CMs:** Review contractor progress claims, track certification and approval statuses (including client-direct contractor payments), monitor holdback accruals and releases, maintain project document logs, and issue clean progress or management invoices.
- **Small & Mid-Sized General Contractors / Independent Builders:** Monitor whether upcoming cash covers next month's trade draws, catch cost-code overruns early, and standardize controls across projects from **$50K remodels to $5M+ builds**.
- **Project Managers (PMs):** Step into a repeatable commercial reporting framework for owner meetings, lender reviews, and leadership check-ins.
- **Owner's Representatives & Quantity Surveyors (QS):** Maintain an independent verification workbook to cross-check contractor SOV claims, approved VO totals, holdback balances, and milestone progress before authorizing payment.
- **Specialty Subcontractors:** Track progress claims, withheld holdbacks, overdue client invoices, and upcoming supplier payouts on major prime contracts.

### Scope & Honest Tool Boundaries

This workbook focuses on the recurring project control and cash flow tasks where Excel is fast, transparent, and cost-effective, and leaves enterprise multi-user IT workflows intentionally out of scope:

| Capability / Business Need | Fit Level | How It Works in Practice |
|---|---|---|
| **Budget vs. Actual, Progress Billing, Holdback, Change Orders, Cash Flow, Contractor & Client Payment Registers, Auto-Numbered Invoice Template, Document Register, Executive Dashboard & Reusable Project Template** | **Solved Cleanly by This Workbook** | Pre-wired unified data model—single entry updates calculations, dashboards, and print-ready invoice templates automatically. |
| **Multi-User Coordination & Approval Workflows** | **Handled With Simple Team Rules** | Assign one primary file owner (or use standard OneDrive/SharePoint check-in) and log finalized approval statuses once signed off by email or meeting. |
| **Live Corporate ERP Sync, Automated Cloud Document Versioning & Legal E-Signatures** | **Intentionally Out of Scope** | Keep signed PDFs in your normal cloud folder (indexed via `Document Register`) and use dedicated e-sign tools. Teams needing 30+ concurrent field users with live ERP sync should choose a full SaaS platform. |

### Practical Questions Before You Start
- **Excel skill level:** Input sheets are cleanly separated from calculation logic and dashboards. If you can enter numbers into tables and select from dropdown menus, you can operate the workbook without an accounting background.
- **Invoicing & PDF export:** `Invoice Template` auto-populates sequential invoice numbers, billing totals, and holdback deductions for printing or **Save as PDF** via standard Microsoft Excel features (no complex macros that trigger security blocks).
- **Cost code flexibility:** Works with standard CSI MasterFormat codes or your own plain-English trade categories (e.g., Demolition, Concrete, Framing, MEP, Finishes).
- **Platform compatibility:** Standard unlocked `.xlsx` workbook for **Microsoft Excel** on Windows and Mac.

---

## Technical Details

<details>
<summary><strong>Expand Technical Reference: 14-Worksheet Architecture, Core Formula Reference, Built-In Validation Guardrails & Browser Demo Scope</strong></summary>

### Complete 14-Worksheet Architecture (Unified Data Model)

The Excel workbook enforces a strict **Configuration → Baseline & Plan → Operational Logs (Single Entry) → Financial Synthesis & Executive Outputs** separation so every data point is entered once and flows cleanly across reports.

| Layer | Worksheet Module | Core Responsibility |
|---|---|---|
| **System Configuration** | `Parameters` | Company profile, tax rates, default holdback %, invoice numbering rules, and reusable standard settings. |
| **Project Baseline** | `Project Setup` | Project metadata, client details, original contract sum, key dates, and reporting controls. |
| **Cost & Schedule Plan** | `Budget` | Standardized project budget and trade/cost code baseline. |
| **Cost & Schedule Plan** | `Milestones` | Key project milestones, target dates, and monthly completion tracking. |
| **Operational Inputs** | `Actual Costs` | Day-to-day incurred project cost logging linked to cost codes. |
| **Operational Inputs** | `Change Orders` | Scope change register, formal approval status, and automated budget/contract impact. |
| **Operational Inputs** | `Progress Billing` | Schedule of Values (SOV) progress measurement, current period billing, cumulative totals, and remaining billing. |
| **Operational Inputs** | `Contractor Payments` | Contractor invoice log, certification tracking, and payment approval status. |
| **Operational Inputs** | `Client Receipts` | Client invoicing, due dates, payment dates, and overdue receivable monitoring. |
| **Operational Inputs** | `Holdback` | Holdback (retainage) accruals, release dates, released amounts, and outstanding balances. |
| **Document Control** | `Document Register` | Centralized status index for drawings, contracts, variations, certificates, and invoices. |
| **Financial Synthesis** | `Cash Flow` | Automated cash inflows/outflows summary, net cash position, and rolling liquidity forecast. |
| **Standardized Output** | `Invoice Template` | Auto-numbered, print/PDF-ready client invoice populated directly from verified billing data. |
| **Executive Reporting** | `Executive Dashboard` | Live KPI cards, budget variance alerts, payment status, cash runway, and overall project health visuals. |

---

### Core Formula Reference

#### Project Setup & Contract Management
| Formula / Logic | Purpose |
|---|---|
| Structured References | Maintain dynamic project tables without manual range updates as rows expand. |
| `XLOOKUP` | Retrieve client, vendor, cost code, and contract parameters cleanly across worksheets. |
| `IF` / `IFERROR` | Handle incomplete project records gracefully without breaking downstream summaries. |
| `SUMIFS` | Aggregate values dynamically by cost code, billing period, contractor, or status. |
| Dynamic Named Ranges | Support scalable, reusable reporting across projects of varying sizes. |

#### Budget, Milestones & Cost Control
| Formula / Logic | Purpose |
|---|---|
| Budget Variance | Automatically compare approved/revised budget against actual and committed costs. |
| Remaining Budget | Calculate available trade funding by cost category in real time. |
| Cost Code Aggregation | Consolidate transactions by standardized CSI or custom plain-English trade categories. |
| Percentage Complete | Link schedule milestones and certified work against contract and budget baselines. |
| Conditional Formatting | Highlight budget overruns, overdue invoices, and exceptions automatically. |

#### Progress Billing, Holdback & Auto-Invoicing
| Formula / Logic | Purpose |
|---|---|
| Revised Contract Value | `Original Contract + Approved Change Orders` |
| Cumulative Billing | `Previous Certified Billings + Current Period Certified Amount` |
| Holdback / Retainage | `Certified Amount * Holdback Percentage` (tracked through release date & remaining balance) |
| Outstanding Receivable | `Certified Amount - Holdback - Cash Received` |
| Auto Invoice Numbering | Structured sequential invoice ID generation feeding directly into `Invoice Template`. |

#### Cash Flow & Executive Dashboard
| Formula / Logic | Purpose |
|---|---|
| Monthly Cash Movement | `Opening Cash + Client Receipts - Contractor & Cost Payments` |
| Rolling Cash Forecast | Project upcoming liquidity based on scheduled receipts, due dates, and approved payables. |
| AP / AR Summaries | Consolidate contractor payment statuses and client overdue balances automatically. |
| Dynamic Charts & KPI Cards | Present contract value, budget health, holdbacks, receivables, and cash runway on one screen. |

---

### Built-In Validation Guardrails

| Field | Validation Rule | Error Behavior |
|---|---|---|
| Project ID / Invoice No. | Required and unique. | Duplicate IDs trigger validation warnings to prevent billing conflicts. |
| Cost Code | Must exist in the master `Budget` / Cost Code table. | Invalid codes are blocked from corrupting downstream summaries. |
| Contract Value | Must be greater than zero. | Financial summaries remain guarded until valid baseline data is entered. |
| Budget Amount | Cannot be negative. | Negative entries are highlighted immediately for review. |
| Change Order Status | Only formally approved variations adjust revised contract value. | Pending variations are quarantined automatically. |
| Billing Amount | Cannot exceed remaining contract value without warning. | Overbilling triggers exception highlighting. |
| Holdback Percentage | Must remain within configured project parameters. | Invalid rates trigger validation alerts. |
| Payment / Due Date | Must be a valid project reporting date. | Invalid dates are excluded from cash flow forecasts. |
| Contractor / Vendor | Must match registered master data. | Lookup mismatches are prevented at entry via dropdown validation. |
| Client Receipt | Cannot exceed outstanding receivable balance. | Over-collections are flagged immediately for reconciliation. |

---

### Browser Demo Scope & Technical Boundary

The [GitHub Pages Browser Demo](https://hyvoid.github.io/construction-project-management/) is a lightweight, self-contained interactive walkthrough designed to illustrate the workbook's cross-factor financial logic (contract revisions, holdbacks, receivables, and cash runway). It intentionally omits the full 14-worksheet relational tables, persistent project saving, custom cost-code registers, document register, and print-ready auto-numbered invoice output contained in the offline `.xlsx` workbook.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This workbook is maintained and refined through real-world construction project use and user feedback. You can ask workflow questions, suggest improvements, report technical issues, or follow updates through the channels below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the product issue form](https://github.com/HyVoid/construction-project-management-excel/issues/new?template=bug-report.yml) *(include the affected workflow, Excel version/OS, and steps to reproduce)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & safe examples reminder: Share anonymized or synthetic sample data only. Do not publish client, contractor, supplier, property-owner, employee, contract, payment, or other confidential business information in public GitHub Issues or Discussions, and do not attach unredacted accounting exports, bank statements, invoices, contracts, or complete operational datasets. Column names, fabricated sample rows, exact error messages, and expected-versus-actual results are usually sufficient to reproduce a problem. For the free browser demo, do not enter confidential production data unless you have independently reviewed its current privacy and data-handling information; this README does not claim that browser data is processed only on your device or is never transmitted or retained.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/ftbvja?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=construction-project-management)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

These related construction toolkits cover adjacent stages of the project lifecycle—from pre-construction estimating to month-end commercial profit audits:

- **[Construction Monthly CVR & Accruals Excel Template (Free · $0+ PWYW)](https://github.com/HyVoid/construction-cvr-accruals-excel-template)** — Complements weekly PMO execution with a dedicated month-end Cost Value Reconciliation (CVR) audit for unbilled site accruals, risk-weighted variations, and Estimate at Completion (EAC) profit forecasts.
- **[AIA Construction Cost Tracker Excel](https://github.com/HyVoid/aia-construction-cost-tracker-excel)** — Compares construction estimates against actual costs throughout delivery using AIA-standard cost-tracking formats.
- **[Construction Estimating Workbook](https://github.com/HyVoid/construction-estimating)** — Standardizes pre-construction tender estimating and turns completed bids into reusable cost libraries before project award.
- **[Residential BOQ & Budget Template](https://github.com/HyVoid/residential-boq-template)** — Estimates residential builds from BOQ takeoffs and rates to establish the initial trade budget baseline.
- **[Foundation Quantity Takeoff, BBS & BOQ Cost Toolkit](https://github.com/HyVoid/Foundation-Quantity-Takeoff-BBS-BOQ-Cost-Estimation-Excel-Toolkit)** — Calculates foundation concrete volumes, formwork, earthwork, bar bending schedules (BBS), and BOQ bid values from structural dimensions.

---

## License

The documentation and browser demo source code in this repository are licensed under the **Apache License 2.0** (see the accompanying [LICENSE](LICENSE) file for full terms).

The complete commercial offline `.xlsx` workbook available through Theseus Workshop is governed by separate commercial license terms presented on the product page at checkout.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your project planning clearer, smoother, and more rewarding.
