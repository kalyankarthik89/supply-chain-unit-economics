import os
import sqlite3
import warnings
import pandas as pd

warnings.filterwarnings("ignore")

RAW_PATH = "data/raw/supply_chain_data.csv"
DB_PATH = "data/processed/supply_chain.db"
SQL_PATH = "sql/supply_chain_views.sql"
EXPORT_DIR = "data/processed/exports"

os.makedirs("data/processed", exist_ok=True)
os.makedirs(EXPORT_DIR, exist_ok=True)

COLUMN_MAP = {
    "Product type": "product_type",
    "SKU": "sku",
    "Price": "unit_price",
    "Availability": "availability",
    "Number of products sold": "units_sold",
    "Revenue generated": "reported_revenue",
    "Customer demographics": "customer_segment",
    "Stock levels": "stock_level",
    "Lead times": "order_lead_time_days",
    "Order quantities": "order_qty",
    "Shipping times": "shipping_time_days",
    "Shipping carriers": "shipping_carrier",
    "Shipping costs": "unit_shipping_cost",
    "Supplier name": "supplier_name",
    "Location": "hub_location",
    "Lead time": "supplier_lead_time_days",
    "Production volumes": "production_volume",
    "Manufacturing lead time": "mfg_lead_time_days",
    "Manufacturing costs": "unit_mfg_cost",
    "Inspection results": "inspection_result",
    "Defect rates": "defect_rate_pct",
    "Transportation modes": "transport_mode",
    "Routes": "route_name",
    "Costs": "route_logistics_cost",
}


def main():
    df = pd.read_csv(RAW_PATH).rename(columns=COLUMN_MAP)

    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)

    conn = sqlite3.connect(DB_PATH)
    df.to_sql("raw_supply_chain", conn, index=False, if_exists="replace")

    with open(SQL_PATH, "r") as f:
        conn.executescript(f.read())

    # Validation & Executive Diagnostic Prints
    sku_df = pd.read_sql("SELECT * FROM vw_sku_unit_economics", conn)
    abc_df = pd.read_sql("SELECT * FROM vw_abc_inventory_pareto", conn)
    sup_df = pd.read_sql("SELECT * FROM vw_supplier_scorecard", conn)
    car_df = pd.read_sql("SELECT * FROM vw_carrier_route_efficiency", conn)
    hub_df = pd.read_sql("SELECT * FROM vw_hub_category_summary", conn)

    print("=== Phase 2: SQL Validation & Portfolio KPIs ===")
    print(f"Total SKUs Loaded: {len(sku_df)}")
    print(f"Total Reported Revenue: ${sku_df['reported_revenue'].sum():,.2f}")
    print(f"Total Route Logistics Cost: ${sku_df['route_logistics_cost'].sum():,.2f} "
          f"({sku_df['route_logistics_cost'].sum() / sku_df['reported_revenue'].sum() * 100:.2f}% of Reported Rev)")
    print(f"Unit-Level Negative Contrib Margin SKUs (Price < Mfg + Ship): "
          f"{int(sku_df['flag_neg_contrib_margin'].sum())} / {len(sku_df)}")
    print(f"Unit-Level Mfg-Only Loss Makers (Price < Mfg): "
          f"{int(sku_df['flag_mfg_loss_maker'].sum())} / {len(sku_df)}")

    # ABC Summary
    abc_summary = abc_df.groupby("abc_class").agg(
        skus=("sku", "count"),
        revenue=("reported_revenue", "sum"),
        low_stock=("flag_low_stock", "sum"),
        qc_fails=("flag_qc_fail", "sum"),
        neg_margin=("flag_neg_contrib_margin", "sum"),
    ).reset_index()
    abc_summary["rev_pct"] = (abc_summary["revenue"] / abc_summary["revenue"].sum() * 100).round(1)
    print("\n=== ABC Inventory Pareto Breakdown ===")
    print(abc_summary.to_string(index=False))

    print("\n=== Supplier Performance & Risk Scorecard ===")
    print(sup_df.to_string(index=False))

    # Mode & Route quick rollups
    mode_df = pd.read_sql("""
        SELECT transport_mode, COUNT(*) AS skus,
               ROUND(AVG(shipping_time_days), 2) AS avg_ship_days,
               ROUND(AVG(unit_shipping_cost), 2) AS avg_unit_ship_cost,
               ROUND(AVG(route_logistics_cost), 2) AS avg_route_cost,
               ROUND(SUM(route_logistics_cost), 2) AS total_route_cost
        FROM vw_sku_unit_economics GROUP BY transport_mode ORDER BY avg_route_cost DESC
    """, conn)
    print("\n=== Transport Mode Cost vs Speed ===")
    print(mode_df.to_string(index=False))

    route_df = pd.read_sql("""
        SELECT route_name, COUNT(*) AS skus,
               ROUND(AVG(shipping_time_days), 2) AS avg_ship_days,
               ROUND(AVG(route_logistics_cost), 2) AS avg_route_cost,
               ROUND(SUM(route_logistics_cost), 2) AS total_route_cost
        FROM vw_sku_unit_economics GROUP BY route_name ORDER BY avg_route_cost DESC
    """, conn)
    print("\n=== Route Cost vs Speed ===")
    print(route_df.to_string(index=False))

    cat_df = pd.read_sql("""
        SELECT product_type, COUNT(*) AS skus,
               ROUND(SUM(reported_revenue), 2) AS reported_rev,
               ROUND(AVG(unit_price), 2) AS avg_price,
               ROUND(AVG(unit_mfg_cost), 2) AS avg_mfg,
               ROUND(AVG(unit_contrib_margin), 2) AS avg_unit_cm,
               SUM(flag_neg_contrib_margin) AS neg_margin_skus,
               ROUND(AVG(defect_rate_pct), 2) AS avg_defect_pct
        FROM vw_sku_unit_economics GROUP BY product_type ORDER BY reported_rev DESC
    """, conn)
    print("\n=== Product Category Unit Economics ===")
    print(cat_df.to_string(index=False))

    # Export all 5 views
    for name, frame in [
        ("vw_sku_unit_economics", sku_df),
        ("vw_abc_inventory_pareto", abc_df),
        ("vw_supplier_scorecard", sup_df),
        ("vw_carrier_route_efficiency", car_df),
        ("vw_hub_category_summary", hub_df),
    ]:
        frame.to_csv(os.path.join(EXPORT_DIR, f"{name}.csv"), index=False)

    conn.close()
    print(f"\nExported 5 clean SQL views -> {EXPORT_DIR}/")


if __name__ == "__main__":
    main()