# Supply Chain Unit Economics & Margin Optimization Model

An end-to-end **Operations & Financial Analytics** project auditing `100` beauty/personal-care SKUs across `5` Indian supply chain hubs (**Kolkata, Mumbai, Chennai, Bangalore, Delhi**).

Combining **SQLite operational diagnostics** with a **100% formula-driven 5-tab Excel financial simulator**, this project exposes a `-$1.71M` ERP revenue reconciliation gap, isolates supplier and logistics margin leaks, and models a **+$211.6K combined profit & logistics turnaround**.

---

## Executive Snapshot & Turnaround Summary

| Portfolio KPI | Baseline | Post-Optimization (What-If) | Operational Insight |
| :--- | ---: | ---: | :--- |
| **Reported Ledger Revenue** | $577,605 | $577,605 | 100 SKUs across Skincare, Haircare & Cosmetics (`46,099` units) |
| **Implied Gross Revenue (`Price × Units`)** | $2,285,556 | $2,377,143 | `-$1.71M` ERP recon gap (`0/100` match, `r = 0.069`) flagged for audit |
| **Implied Unit Contribution Profit** | -$182,563 | **+$24,170** | `49/100` SKUs lose money per unit (`44` before shipping) |
| **Route Logistics Spend (Ledger)** | $52,925 | **$48,098** | `9.16%` of reported revenue; Air & Route B drive major inefficiency |
| **Total Combined Value Unlocked** | — | **+$211,559** | Swings net position to **+$28,997** (+36.6% of reported revenue) |

### What-If Optimization Levers (Live in `WhatIf_Simulator`)
1. **Loss-Maker Repricing (+15% Price Floor on 49 SKUs):** Unlocks **+$91,587** across underpriced Skincare & Haircare lines.
2. **Supplier 4 Manufacturing Cost Reset (-25%):** Unlocks **+$115,146**, bringing Supplier 4 (`$62.71` avg mfg cost) in line with peers (`$41.62–$45.25`).
3. **Air & Route B Logistics Re-routing (-15%):** Saves **+$4,827** by shifting non-urgent volume to Road/Sea and Route A.

---

## Key Operational Findings

* **Supplier 4 Risk Outlier vs. Supplier 1 Benchmark:** Supplier 4 carries the highest manufacturing cost (`$62.71`), worst unit margin (`-$22.14`), and a **66.7% QC Fail rate** (`12/18` SKUs). Conversely, **Supplier 1** is the only positive-margin vendor (`+$8.46` unit CM) with the fastest lead time (`14.8` days) and lowest defect rate (`1.80%`).
* **Air vs. Road Cost-Speed Paradox:** **Road** (`4.72` days, `$553.39` avg route cost) outperforms **Air** (`5.12` days, `$561.71`) on *both* speed and cost. **Sea** (`$417.82`) cuts route spend by **25.6%** vs. Air.
* **Route B Cost Leak:** **Route B** averages `$595.66`/SKU (**+22.7%** costlier than Route A at `$485.48` and slower than Route C at `5.25` days).
* **ABC Class A Exposure:** Top `49` Class A SKUs drive **69.8%** of revenue (`$403.2K`), yet **17** face critical stockout risk (`<20` units), **15** failed QC inspection, and **19** have negative unit margins.

---

## Live 5-Tab Excel Financial Model

Open [`excel_model/Supply_Chain_Unit_Economics_Model.xlsx`](excel_model/Supply_Chain_Unit_Economics_Model.xlsx) to explore zero-hardcoded formulas (`SUMIFS`, `AVERAGEIF`, `COUNTIFS`, `SUMPRODUCT`, `IF`, Conditional Formatting):

1. **`Executive_Summary`** — Boardroom KPI strip, live Category P&L rollup, ERP reconciliation alert, and prioritized action plan.
2. **`WhatIf_Simulator`** — Interactive blue assumption cells (`C5:C8`) dynamically recalculating all 100 SKUs, Pro-Forma P&L, and a **2-Way Sensitivity Matrix** (Supplier 4 Cost Cut × Loss-Maker Price Uplift).
3. **`SKU_Unit_Economics`** — 100-SKU ledger with live Contribution Margin, ERP Recon Gap, Safety-Stock Reorder Points (`ROP`), and automated Loss-Maker / Stockout alerts.
4. **`Supplier_Scorecard`** — Live vendor cost, lead-time, and QC risk tiering (`CRITICAL - RENEGOTIATE` / `WATCH` / `BENCHMARK`).
5. **`Logistics_ABC_Matrix`** — Dynamic Mode, Route, and ABC Pareto exposure tables.

---

## Visual Walkthrough

### 1. Supplier Cost vs. Quality Risk Matrix
![Supplier Risk Matrix](deck/charts/01_supplier_risk_matrix.png)

### 2. Category Unit Economics & Logistics Efficiency
![Category Unit Economics](deck/charts/02_category_unit_economics.png)
![Logistics Cost vs Speed](deck/charts/03_logistics_cost_vs_speed.png)

### 3. What-If Margin & Logistics Recovery Bridge
![Margin Recovery Bridge](deck/charts/04_whatif_margin_recovery_bridge.png)

---

## Repository Structure

```text
supply-chain-unit-economics/
├── data/
│   ├── raw/supply_chain_data.csv                    # Raw 100-SKU Indian supply chain dataset
│   └── processed/exports/                           # 5 clean SQLite diagnostic view exports
├── sql/
│   └── supply_chain_views.sql                       # Modular SQL views (Unit Econ, ABC Pareto, Suppliers, Routes)
├── scripts/
│   ├── 01_supply_chain_audit.py                     # Schema hygiene & $1.71M revenue reconciliation audit
│   ├── 02_build_supply_chain_db.py                  # SQLite ETL & operational diagnostic summaries
│   └── 03_build_excel_model_and_charts.py           # Live openpyxl 5-tab model builder & chart suite
├── excel_model/
│   └── Supply_Chain_Unit_Economics_Model.xlsx       # Interactive formula-driven Excel workbook
├── outputs/
│   ├── 01_supply_chain_audit.md                     # Phase 1 raw audit & accounting variance report
│   └── 02_executive_ops_report.md                   # Phase 3 quantified turnaround report
└── deck/charts/                                     # High-DPI consulting charts
```

## How to Reproduce

```bash
python3 scripts/01_supply_chain_audit.py
python3 scripts/02_build_supply_chain_db.py
python3 scripts/03_build_excel_model_and_charts.py
```