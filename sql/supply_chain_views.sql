-- ============================================================================
-- Supply Chain Unit Economics & Ops Diagnostics — Modular SQL Views (SQLite)
-- ============================================================================

-- 1. SKU-Level Unit Economics, Margin Leaks & Operational Risk Flags
DROP VIEW IF EXISTS vw_sku_unit_economics;
CREATE VIEW vw_sku_unit_economics AS
SELECT
    sku,
    product_type,
    supplier_name,
    hub_location,
    shipping_carrier,
    transport_mode,
    route_name,
    inspection_result,
    -- Core Pricing & Unit Costs
    ROUND(unit_price, 2) AS unit_price,
    ROUND(unit_mfg_cost, 2) AS unit_mfg_cost,
    ROUND(unit_shipping_cost, 2) AS unit_shipping_cost,
    ROUND(unit_price - unit_mfg_cost, 2) AS unit_gross_margin,
    ROUND(unit_price - unit_mfg_cost - unit_shipping_cost, 2) AS unit_contrib_margin,
    ROUND((unit_price - unit_mfg_cost - unit_shipping_cost) * 100.0 / NULLIF(unit_price, 0), 2) AS unit_contrib_margin_pct,
    -- Volumes & Reconciled Revenue Lenses
    units_sold,
    stock_level,
    order_qty,
    production_volume,
    ROUND(reported_revenue, 2) AS reported_revenue,
    ROUND(unit_price * units_sold, 2) AS implied_gross_revenue,
    ROUND(reported_revenue - (unit_price * units_sold), 2) AS revenue_recon_gap,
    ROUND(route_logistics_cost, 2) AS route_logistics_cost,
    ROUND(route_logistics_cost * 100.0 / NULLIF(reported_revenue, 0), 2) AS logistics_to_rev_pct,
    -- Lead Times & Inventory Risk Metrics (Assuming 30-day sales cycle proxy)
    order_lead_time_days,
    supplier_lead_time_days,
    mfg_lead_time_days,
    shipping_time_days,
    (supplier_lead_time_days + shipping_time_days) AS replenishment_lead_days,
    ROUND(units_sold / 30.0, 2) AS est_daily_demand,
    ROUND(stock_level / NULLIF(units_sold / 30.0, 0), 1) AS days_of_inventory_supply,
    ROUND(defect_rate_pct, 2) AS defect_rate_pct,
    -- Actionable Risk Flags
    CASE WHEN unit_mfg_cost > unit_price THEN 1 ELSE 0 END AS flag_mfg_loss_maker,
    CASE WHEN (unit_price - unit_mfg_cost - unit_shipping_cost) < 0 THEN 1 ELSE 0 END AS flag_neg_contrib_margin,
    CASE WHEN stock_level < 20 THEN 1 ELSE 0 END AS flag_low_stock,
    CASE WHEN LOWER(inspection_result) = 'fail' THEN 1 ELSE 0 END AS flag_qc_fail,
    CASE WHEN defect_rate_pct > 3.0 THEN 1 ELSE 0 END AS flag_high_defect
FROM raw_supply_chain;


-- 2. ABC Inventory Pareto Classification (SQL Window Functions)
DROP VIEW IF EXISTS vw_abc_inventory_pareto;
CREATE VIEW vw_abc_inventory_pareto AS
WITH ranked AS (
    SELECT
        sku,
        product_type,
        supplier_name,
        hub_location,
        reported_revenue,
        units_sold,
        stock_level,
        unit_contrib_margin,
        defect_rate_pct,
        inspection_result,
        flag_neg_contrib_margin,
        flag_low_stock,
        flag_qc_fail,
        SUM(reported_revenue) OVER () AS total_portfolio_revenue,
        SUM(reported_revenue) OVER (
            ORDER BY reported_revenue DESC, sku ASC
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) AS cumulative_revenue
    FROM vw_sku_unit_economics
)
SELECT
    sku,
    product_type,
    supplier_name,
    hub_location,
    reported_revenue,
    ROUND(reported_revenue * 100.0 / total_portfolio_revenue, 2) AS rev_share_pct,
    ROUND(cumulative_revenue * 100.0 / total_portfolio_revenue, 2) AS cum_rev_share_pct,
    CASE
        WHEN (cumulative_revenue * 100.0 / total_portfolio_revenue) <= 70.0 THEN 'Class A (Core)'
        WHEN (cumulative_revenue * 100.0 / total_portfolio_revenue) <= 90.0 THEN 'Class B (Mid)'
        ELSE 'Class C (Tail)'
    END AS abc_class,
    stock_level,
    unit_contrib_margin,
    defect_rate_pct,
    inspection_result,
    flag_neg_contrib_margin,
    flag_low_stock,
    flag_qc_fail
FROM ranked
ORDER BY reported_revenue DESC;


-- 3. Supplier Performance & Quality Risk Scorecard
DROP VIEW IF EXISTS vw_supplier_scorecard;
CREATE VIEW vw_supplier_scorecard AS
SELECT
    supplier_name,
    COUNT(*) AS sku_count,
    ROUND(SUM(reported_revenue), 2) AS total_reported_revenue,
    SUM(units_sold) AS total_units_sold,
    ROUND(AVG(unit_mfg_cost), 2) AS avg_unit_mfg_cost,
    ROUND(AVG(unit_contrib_margin), 2) AS avg_unit_contrib_margin,
    ROUND(AVG(supplier_lead_time_days), 1) AS avg_supplier_lead_days,
    ROUND(AVG(defect_rate_pct), 2) AS avg_defect_rate_pct,
    SUM(flag_qc_fail) AS qc_fail_skus,
    ROUND(SUM(flag_qc_fail) * 100.0 / COUNT(*), 1) AS qc_fail_rate_pct,
    SUM(flag_neg_contrib_margin) AS neg_margin_skus,
    ROUND(SUM(route_logistics_cost), 2) AS total_logistics_cost
FROM vw_sku_unit_economics
GROUP BY supplier_name
ORDER BY avg_defect_rate_pct DESC;


-- 4. Carrier, Transport Mode & Route Efficiency
DROP VIEW IF EXISTS vw_carrier_route_efficiency;
CREATE VIEW vw_carrier_route_efficiency AS
SELECT
    shipping_carrier,
    transport_mode,
    COUNT(*) AS shipments_skus,
    SUM(units_sold) AS total_units_moved,
    ROUND(SUM(reported_revenue), 2) AS total_reported_revenue,
    ROUND(AVG(shipping_time_days), 2) AS avg_shipping_days,
    ROUND(AVG(unit_shipping_cost), 2) AS avg_unit_shipping_cost,
    ROUND(SUM(route_logistics_cost), 2) AS total_route_cost,
    ROUND(AVG(route_logistics_cost), 2) AS avg_route_cost_per_sku,
    ROUND(SUM(route_logistics_cost) * 100.0 / NULLIF(SUM(reported_revenue), 0), 2) AS logistics_to_rev_pct
FROM vw_sku_unit_economics
GROUP BY shipping_carrier, transport_mode
ORDER BY avg_route_cost_per_sku DESC;


-- 5. Indian Hub & Product Category Executive Summary
DROP VIEW IF EXISTS vw_hub_category_summary;
CREATE VIEW vw_hub_category_summary AS
SELECT
    product_type,
    hub_location,
    COUNT(*) AS sku_count,
    ROUND(SUM(reported_revenue), 2) AS total_reported_revenue,
    SUM(units_sold) AS total_units_sold,
    ROUND(AVG(unit_price), 2) AS avg_unit_price,
    ROUND(AVG(unit_mfg_cost), 2) AS avg_unit_mfg_cost,
    ROUND(AVG(unit_contrib_margin), 2) AS avg_unit_contrib_margin,
    SUM(flag_neg_contrib_margin) AS loss_making_skus,
    SUM(flag_low_stock) AS low_stock_skus,
    ROUND(AVG(defect_rate_pct), 2) AS avg_defect_rate_pct
FROM vw_sku_unit_economics
GROUP BY product_type, hub_location
ORDER BY product_type, total_reported_revenue DESC;