-- =============================================================================
-- 04_mart_fact_and_views.sql
-- Partition-isolated Delete-Insert into mart.fact_export_line for $report_month,
-- followed by refresh of pre-aggregated Mart tables and Case Study view.
-- =============================================================================

-- 1. Delete-Insert Fact partition for $report_month (Idempotent)
DELETE FROM mart.fact_export_line
WHERE report_month = $report_month;

INSERT INTO mart.fact_export_line
SELECT
    s.export_line_sk,
    s.date_sk,
    COALESCE(dc.customer_sk, -1) AS customer_sk,
    COALESCE(de.exporter_sk, -1) AS exporter_sk,
    COALESCE(dm.market_sk, -1)   AS market_sk,
    COALESCE(dp.product_sk, -1)  AS product_sk,
    s.report_month,
    s.declaration_no,
    s.declaration_full,
    s.contract_date,
    s.export_type,
    s.customs_office,
    s.incoterms,
    s.transport_mode,
    s.payment_method,
    s.currency_code,
    s.origin_country,
    s.product_description,
    s.raw_uom,
    s.raw_quantity,
    s.std_weight_kg,
    s.is_weight_convertible,
    s.is_mislabeled_barrel_flag,
    s.unit_price_orig,
    s.unit_price_usd,
    s.reported_usd_value,
    s.implied_orig_usd_value,
    s.dq_price_mismatch_flag,
    s.dq_severe_price_anomaly_flag,
    s.dq_invalid_contract_date_flag,
    s.dq_mst_padded_flag,
    s.is_analytical_valid
FROM staging.stg_export_lines s
LEFT JOIN mart.dim_customer dc ON s.customer_norm_key    = dc.customer_norm_key
LEFT JOIN mart.dim_exporter de ON s.exporter_tax_id_hash = de.exporter_tax_id_hash
LEFT JOIN mart.dim_market   dm ON s.market_name_std      = dm.market_name_std
LEFT JOIN mart.dim_product  dp ON s.hs_code_8            = dp.hs_code_8
WHERE s.report_month = $report_month;

-- 2. Refresh pre-aggregated mart.mart_market_monthly (partition-isolated by report_month)
DELETE FROM mart.mart_market_monthly
WHERE report_month = $report_month;

INSERT INTO mart.mart_market_monthly
SELECT
    f.report_month,
    f.market_sk,
    dm.market_name_std,
    dm.market_scope,
    dm.region_group,
    f.product_sk,
    dp.hs_code_8,
    dp.hs_code_4,
    dp.hs4_group_name_vi,
    dp.is_juice_hs2009,
    f.is_analytical_valid,
    COUNT(*) AS line_count,
    COUNT(DISTINCT f.declaration_no) AS declaration_count,
    SUM(f.reported_usd_value) AS reported_usd_value,
    SUM(CASE WHEN f.is_analytical_valid THEN f.reported_usd_value ELSE 0.0 END) AS clean_usd_value,
    COALESCE(SUM(f.std_weight_kg), 0.0) AS std_weight_kg
FROM mart.fact_export_line f
JOIN mart.dim_market  dm ON f.market_sk  = dm.market_sk
JOIN mart.dim_product dp ON f.product_sk = dp.product_sk
WHERE f.report_month = $report_month
GROUP BY 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11;

-- 3. Refresh mart.mart_customer_summary (cross-month customer roll-up)
DELETE FROM mart.mart_customer_summary;

INSERT INTO mart.mart_customer_summary
SELECT
    dc.customer_sk,
    dc.customer_norm_key,
    dc.customer_display_name,
    dc.customer_type,
    dc.is_identifiable,
    dc.raw_variant_count,
    COUNT(*) AS line_count_all,
    COUNT(DISTINCT f.declaration_no) AS declaration_count_all,
    SUM(f.reported_usd_value) AS reported_usd_all,
    SUM(CASE WHEN f.is_analytical_valid THEN 1 ELSE 0 END) AS line_count_clean,
    COUNT(DISTINCT CASE WHEN f.is_analytical_valid THEN f.declaration_no END) AS declaration_count_clean,
    SUM(CASE WHEN f.is_analytical_valid THEN f.reported_usd_value ELSE 0.0 END) AS clean_usd_value,
    CASE
        WHEN COUNT(DISTINCT CASE WHEN f.is_analytical_valid THEN f.declaration_no END) > 0
            THEN SUM(CASE WHEN f.is_analytical_valid THEN f.reported_usd_value ELSE 0.0 END)
                 / COUNT(DISTINCT CASE WHEN f.is_analytical_valid THEN f.declaration_no END)
        ELSE NULL
    END AS avg_clean_usd_per_decl,
    COALESCE(SUM(CASE WHEN f.is_analytical_valid THEN f.std_weight_kg ELSE 0.0 END), 0.0) AS std_weight_kg_clean,
    COUNT(DISTINCT CASE WHEN f.is_analytical_valid AND dm.market_scope = 'INTERNATIONAL' THEN f.market_sk END) AS distinct_markets_clean,
    COUNT(DISTINCT CASE WHEN f.is_analytical_valid THEN dp.hs_code_4 END) AS distinct_hs4_clean,
    COUNT(DISTINCT CASE WHEN f.is_analytical_valid THEN f.report_month END) AS active_months_clean,
    MIN(dd.full_date) AS first_export_date,
    MAX(dd.full_date) AS last_export_date
FROM mart.fact_export_line f
JOIN mart.dim_customer dc ON f.customer_sk = dc.customer_sk
JOIN mart.dim_market   dm ON f.market_sk   = dm.market_sk
JOIN mart.dim_product  dp ON f.product_sk  = dp.product_sk
JOIN mart.dim_date     dd ON f.date_sk     = dd.date_sk
GROUP BY 1, 2, 3, 4, 5, 6;

-- 4. Analytical View: Case Study — Vietnam OEM Fruit Juice (HS 2009) into USA
CREATE OR REPLACE VIEW mart.vw_case_study_usa_juice AS
SELECT
    f.report_month,
    dd.full_date AS declaration_date,
    f.declaration_no,
    dc.customer_sk,
    dc.customer_display_name,
    dc.customer_type,
    dc.is_identifiable,
    de.exporter_code,
    dp.hs_code_8,
    dp.hs_code_6,
    dp.hs4_group_name_vi,
    f.product_description,
    f.incoterms,
    f.transport_mode,
    f.raw_uom,
    f.raw_quantity,
    f.std_weight_kg,
    f.unit_price_usd,
    f.reported_usd_value,
    f.is_analytical_valid
FROM mart.fact_export_line f
JOIN mart.dim_date     dd ON f.date_sk     = dd.date_sk
JOIN mart.dim_customer dc ON f.customer_sk = dc.customer_sk
JOIN mart.dim_exporter de ON f.exporter_sk = de.exporter_sk
JOIN mart.dim_market   dm ON f.market_sk   = dm.market_sk
JOIN mart.dim_product  dp ON f.product_sk  = dp.product_sk
WHERE dm.market_name_std = 'United States of America'
  AND dp.is_juice_hs2009 = TRUE;
