# Phase 3: Executive Supply Chain Unit Economics & What-If Recovery Report

## 1. Portfolio Snapshot & ERP Governance Finding
- **Reported Ledger Revenue:** `$577,604.86` across 100 SKUs (`46,099` units sold)
- **Implied Gross Revenue (`Price × Units`):** `$2,285,555.53` (`-$1.71M` ERP reconciliation gap; `0/100` exact match, `r = 0.069`)
- **Route Logistics Spend:** `$52,924.57` (`9.16%` of reported revenue)
- **Unit-Level Margin Leaks:** `49 / 100` SKUs have negative contribution margin (`44` lose money before shipping)

## 2. Default What-If Scenario Model Results (Live in `excel_model/Supply_Chain_Unit_Economics_Model.xlsx`)
| Optimization Lever | Default Assumption | Value Unlocked ($) | Strategic Mechanism |
| :--- | :---: | ---: | :--- |
| **Baseline Implied Unit Profit** | Current State | **$-182,563** | 49 loss-making SKUs drag portfolio underwater |
| **Lever 1: Loss-Maker Repricing** | +15% price floor on 49 SKUs | **+$91,587** | Closes unit-level underpricing in Skincare & Haircare |
| **Lever 2: Supplier 4 Cost Reset** | -25% mfg cost cut on S4 | **+$115,146** | Brings S4 (`$62.71`) near peer benchmark (`$44–$47`) |
| **Lever 3: Air & Route B Shift** | -15% logistics cut on Air/Route B | **+$4,827** | Shifts non-urgent volume to Road/Sea & Route A |
| **Total Combined Value Unlocked** | All 3 Levers Active | **+$211,559** | **Swings net position to +$28,997** |

## 3. Generated Deliverables
- Live Formula-Driven Excel Model: `excel_model/Supply_Chain_Unit_Economics_Model.xlsx` (5 tabs, zero hardcoded outputs)
- Charts: `deck/charts/01_supplier_risk_matrix.png` .. `04_whatif_margin_recovery_bridge.png`