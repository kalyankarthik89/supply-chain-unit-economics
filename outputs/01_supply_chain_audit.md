# Phase 1: Supply Chain Raw Data & Unit Economics Audit

## 1. Dataset Structure & Hygiene
- **Shape:** 100 rows × 24 columns
- **Exact Duplicate Rows:** 0
- **Unique SKUs:** 100 / 100 rows
- **Missing Values:** None (0 nulls across all columns)
- **Exact Columns:** ['Product type', 'SKU', 'Price', 'Availability', 'Number of products sold', 'Revenue generated', 'Customer demographics', 'Stock levels', 'Lead times', 'Order quantities', 'Shipping times', 'Shipping carriers', 'Shipping costs', 'Supplier name', 'Location', 'Lead time', 'Production volumes', 'Manufacturing lead time', 'Manufacturing costs', 'Inspection results', 'Defect rates', 'Transportation modes', 'Routes', 'Costs']

## 2. Schema Ambiguity & Scale Check
- **Time/Lead Columns Found:** ['Lead times', 'Shipping times', 'Lead time', 'Manufacturing lead time']
- **Financial Columns Found:** ['Price', 'Revenue generated', 'Shipping costs', 'Manufacturing costs', 'Costs']

| Column | Min | Median | Mean | Max | Total Sum |
| :--- | ---: | ---: | ---: | ---: | ---: |
| Price | 1.70 | 51.24 | 49.46 | 99.17 | 4,946.25 |
| Number of products sold | 8.00 | 392.50 | 460.99 | 996.00 | 46,099.00 |
| Revenue generated | 1,061.62 | 6,006.35 | 5,776.05 | 9,866.47 | 577,604.82 |
| Manufacturing costs | 1.09 | 45.91 | 47.27 | 99.47 | 4,726.67 |
| Shipping costs | 1.01 | 5.32 | 5.55 | 9.93 | 554.81 |
| Costs | 103.92 | 520.43 | 529.25 | 997.41 | 52,924.58 |
| Stock levels | 0.00 | 47.50 | 47.77 | 100.00 | 4,777.00 |
| Order quantities | 1.00 | 52.00 | 49.22 | 96.00 | 4,922.00 |
| Production volumes | 104.00 | 568.50 | 567.84 | 985.00 | 56,784.00 |
| Defect rates | 0.02 | 2.14 | 2.28 | 4.94 | 227.72 |

## 3. Critical Revenue Reconciliation Check (`Revenue generated` vs `Price × Units Sold`)
- **Reported `Revenue generated` Sum:** $577,604.82
- **Implied `Price × Units Sold` Sum:** $2,285,549.96
- **Gap (Reported - Implied):** $-1,707,945.15 (-74.7%)
- **SKUs matching within $1:** 0 / 100
- **Correlation (`Revenue generated` vs `Price × Units Sold`):** 0.0688
- **Sample 5 SKUs:**
  - `SKU0` (haircare): Price=$69.81 × Sold=802 = Implied $55,986.02 | Reported Revenue=$8,662.00
  - `SKU1` (skincare): Price=$14.84 × Sold=736 = Implied $10,924.83 | Reported Revenue=$7,460.90
  - `SKU2` (haircare): Price=$11.32 × Sold=8 = Implied $90.56 | Reported Revenue=$9,577.75
  - `SKU3` (skincare): Price=$61.16 × Sold=83 = Implied $5,076.56 | Reported Revenue=$7,766.84
  - `SKU4` (skincare): Price=$4.81 × Sold=871 = Implied $4,185.59 | Reported Revenue=$2,686.51

## 4. Categorical Dimensions & Quality Snapshot
- **Product type:** {'skincare': 40, 'haircare': 34, 'cosmetics': 26}
- **Supplier name:** {'Supplier 1': 27, 'Supplier 2': 22, 'Supplier 5': 18, 'Supplier 4': 18, 'Supplier 3': 15}
- **Location:** {'Kolkata': 25, 'Mumbai': 22, 'Chennai': 20, 'Bangalore': 18, 'Delhi': 15}
- **Shipping carriers:** {'Carrier B': 43, 'Carrier C': 29, 'Carrier A': 28}
- **Transportation modes:** {'Road': 29, 'Rail': 28, 'Air': 26, 'Sea': 17}
- **Routes:** {'Route A': 43, 'Route B': 37, 'Route C': 20}
- **Inspection results:** {'Pending': 41, 'Fail': 36, 'Pass': 23}

## 5. Early Operational Risk Signals
- **SKUs with `Manufacturing costs > Price` (Unit-level Negative Margin if per-unit):** 44 / 100
- **Low Stock SKUs (`Stock levels < 20`):** 27 / 100
- **Failed Quality Inspections:** 36 / 100 (Pending: 41)
- **High Defect Rate SKUs (`> 3.0%`):** 32 / 100