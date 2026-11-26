import os
import warnings
import pandas as pd
import numpy as np

warnings.filterwarnings("ignore")

RAW_PATH = "data/raw/supply_chain_data.csv"
os.makedirs("outputs", exist_ok=True)


def main():
    df = pd.read_csv(RAW_PATH)
    lines = ["# Phase 1: Supply Chain Raw Data & Unit Economics Audit\n"]

    # 1. Structure & Data Hygiene
    lines.append("## 1. Dataset Structure & Hygiene")
    lines.append(f"- **Shape:** {df.shape[0]} rows × {df.shape[1]} columns")
    lines.append(f"- **Exact Duplicate Rows:** {int(df.duplicated().sum())}")
    lines.append(f"- **Unique SKUs:** {df['SKU'].nunique()} / {len(df)} rows")
    nulls = df.isnull().sum()
    null_cols = nulls[nulls > 0]
    lines.append(
        "- **Missing Values:** None (0 nulls across all columns)"
        if len(null_cols) == 0
        else f"- **Missing Values:** {null_cols.to_dict()}"
    )
    lines.append(f"- **Exact Columns:** {list(df.columns)}\n")

    # 2. Ambiguous / Overlapping Columns Check
    lead_cols = [c for c in df.columns if "lead" in c.lower() or "time" in c.lower()]
    cost_cols = [c for c in df.columns if "cost" in c.lower() or "price" in c.lower() or "revenue" in c.lower()]
    lines.append("## 2. Schema Ambiguity & Scale Check")
    lines.append(f"- **Time/Lead Columns Found:** {lead_cols}")
    lines.append(f"- **Financial Columns Found:** {cost_cols}\n")

    # Summary stats for key numeric fields to verify per-unit vs total scale
    num_check = [
        "Price", "Number of products sold", "Revenue generated",
        "Manufacturing costs", "Shipping costs", "Costs",
        "Stock levels", "Order quantities", "Production volumes", "Defect rates"
    ]
    num_check = [c for c in num_check if c in df.columns]
    lines.append("| Column | Min | Median | Mean | Max | Total Sum |")
    lines.append("| :--- | ---: | ---: | ---: | ---: | ---: |")
    for col in num_check:
        s = df[col]
        lines.append(f"| {col} | {s.min():,.2f} | {s.median():,.2f} | {s.mean():,.2f} | {s.max():,.2f} | {s.sum():,.2f} |")

    # 3. Critical Accounting Reconciliation: Revenue vs (Price x Units Sold)
    lines.append("\n## 3. Critical Revenue Reconciliation Check (`Revenue generated` vs `Price × Units Sold`)")
    df["calc_gross_revenue"] = df["Price"] * df["Number of products sold"]
    df["rev_gap"] = df["Revenue generated"] - df["calc_gross_revenue"]
    df["rev_gap_pct"] = (df["rev_gap"] / df["calc_gross_revenue"].replace(0, np.nan)) * 100

    reported_rev = df["Revenue generated"].sum()
    calc_rev = df["calc_gross_revenue"].sum()
    exact_match_cnt = int((df["rev_gap"].abs() < 1.0).sum())

    lines.append(f"- **Reported `Revenue generated` Sum:** ${reported_rev:,.2f}")
    lines.append(f"- **Implied `Price × Units Sold` Sum:** ${calc_rev:,.2f}")
    lines.append(f"- **Gap (Reported - Implied):** ${reported_rev - calc_rev:,.2f} ({(reported_rev - calc_rev)/calc_rev*100:+.1f}%)")
    lines.append(f"- **SKUs matching within $1:** {exact_match_cnt} / {len(df)}")
    lines.append(f"- **Correlation (`Revenue generated` vs `Price × Units Sold`):** {df['Revenue generated'].corr(df['calc_gross_revenue']):.4f}")
    lines.append(f"- **Sample 5 SKUs:**")
    sample = df[["SKU", "Product type", "Price", "Number of products sold", "calc_gross_revenue", "Revenue generated"]].head(5)
    for _, r in sample.iterrows():
        lines.append(
            f"  - `{r['SKU']}` ({r['Product type']}): Price=${r['Price']:.2f} × Sold={int(r['Number of products sold'])} "
            f"= Implied ${r['calc_gross_revenue']:,.2f} | Reported Revenue=${r['Revenue generated']:,.2f}"
        )

    # 4. Operational Dimensions Snapshot
    lines.append("\n## 4. Categorical Dimensions & Quality Snapshot")
    for col in ["Product type", "Supplier name", "Location", "Shipping carriers", "Transportation modes", "Routes", "Inspection results"]:
        if col in df.columns:
            vc = df[col].value_counts().to_dict()
            lines.append(f"- **{col}:** {vc}")

    # 5. Operational Risk Flags
    low_stock = int((df["Stock levels"] < 20).sum())
    fail_insp = int((df["Inspection results"].str.lower() == "fail").sum())
    pending_insp = int((df["Inspection results"].str.lower() == "pending").sum())
    high_defect = int((df["Defect rates"] > 3.0).sum())
    mfg_gt_price = int((df["Manufacturing costs"] > df["Price"]).sum())

    lines.append("\n## 5. Early Operational Risk Signals")
    lines.append(f"- **SKUs with `Manufacturing costs > Price` (Unit-level Negative Margin if per-unit):** {mfg_gt_price} / {len(df)}")
    lines.append(f"- **Low Stock SKUs (`Stock levels < 20`):** {low_stock} / {len(df)}")
    lines.append(f"- **Failed Quality Inspections:** {fail_insp} / {len(df)} (Pending: {pending_insp})")
    lines.append(f"- **High Defect Rate SKUs (`> 3.0%`):** {high_defect} / {len(df)}")

    report = "\n".join(lines)
    with open("outputs/01_supply_chain_audit.md", "w") as f:
        f.write(report)

    print(report)
    print("\nSaved audit report -> outputs/01_supply_chain_audit.md")


if __name__ == "__main__":
    main()