-- =============================================================================
-- 03_mart_dimensions.sql
-- Incremental, idempotent upsert of all 5 Kimball Dimension tables from
-- staging.stg_export_lines (preserving existing surrogate keys across loads!).
-- Includes UNKNOWN (-1) sentinel members to prevent fact row loss on JOIN.
-- =============================================================================

-- 0. Ensure UNKNOWN (-1) sentinel members exist in every Dimension
INSERT OR IGNORE INTO mart.dim_customer
    (customer_sk, customer_norm_key, customer_display_name, customer_type, is_identifiable, raw_variant_count)
VALUES
    (-1, 'UNKNOWN', 'UNKNOWN', 'UNKNOWN', FALSE, 0);

INSERT OR IGNORE INTO mart.dim_exporter
    (exporter_sk, exporter_tax_id_hash, exporter_code, raw_name_variant_count)
VALUES
    (-1, 'UNKNOWN', 'EXP_UNKNOWN', 0);

INSERT OR IGNORE INTO mart.dim_market
    (market_sk, market_name_std, market_scope, region_group)
VALUES
    (-1, 'UNKNOWN', 'UNKNOWN', 'Unknown');

INSERT OR IGNORE INTO mart.dim_product
    (product_sk, hs_code_8, hs_code_6, hs_code_4, hs4_group_name_vi, hs4_group_name_en, is_juice_hs2009)
VALUES
    (-1, 'UNKNOWN', 'UNK', 'UNK', 'Không xác định', 'Unknown', FALSE);

-- 1. dim_date (natural integer key YYYYMMDD)
INSERT OR IGNORE INTO mart.dim_date
SELECT DISTINCT
    s.date_sk,
    s.declaration_date AS full_date,
    EXTRACT(YEAR FROM s.declaration_date)::INTEGER AS year,
    EXTRACT(QUARTER FROM s.declaration_date)::INTEGER AS quarter,
    EXTRACT(MONTH FROM s.declaration_date)::INTEGER AS month,
    s.report_month AS year_month,
    EXTRACT(DAY FROM s.declaration_date)::INTEGER AS day_of_month,
    EXTRACT(ISODOW FROM s.declaration_date)::INTEGER AS day_of_week,
    (EXTRACT(ISODOW FROM s.declaration_date) IN (6, 7)) AS is_weekend
FROM staging.stg_export_lines s
WHERE s.report_month = $report_month;

-- 2. dim_market (incremental insert of unseen standardized markets)
INSERT INTO mart.dim_market (market_sk, market_name_std, market_scope, region_group)
WITH current_max AS (
    SELECT COALESCE(MAX(CASE WHEN market_sk > 0 THEN market_sk ELSE 0 END), 0) AS max_sk
    FROM mart.dim_market
),
new_markets AS (
    SELECT DISTINCT
        s.market_name_std,
        s.market_scope,
        s.region_group
    FROM staging.stg_export_lines s
    WHERE s.report_month = $report_month
      AND s.market_name_std <> 'UNKNOWN'
      AND s.market_name_std NOT IN (SELECT market_name_std FROM mart.dim_market)
)
SELECT
    cm.max_sk + ROW_NUMBER() OVER (ORDER BY nm.market_name_std) AS market_sk,
    nm.market_name_std,
    nm.market_scope,
    nm.region_group
FROM new_markets nm
CROSS JOIN current_max cm;

-- 3. dim_product (incremental insert of unseen HS8 codes)
INSERT INTO mart.dim_product
    (product_sk, hs_code_8, hs_code_6, hs_code_4, hs4_group_name_vi, hs4_group_name_en, is_juice_hs2009)
WITH current_max AS (
    SELECT COALESCE(MAX(CASE WHEN product_sk > 0 THEN product_sk ELSE 0 END), 0) AS max_sk
    FROM mart.dim_product
),
new_products AS (
    SELECT DISTINCT
        s.hs_code_8,
        s.hs_code_6,
        s.hs_code_4,
        s.hs4_group_name_vi,
        s.hs4_group_name_en,
        s.is_juice_hs2009
    FROM staging.stg_export_lines s
    WHERE s.report_month = $report_month
      AND s.hs_code_8 NOT IN (SELECT hs_code_8 FROM mart.dim_product)
)
SELECT
    cm.max_sk + ROW_NUMBER() OVER (ORDER BY np.hs_code_8) AS product_sk,
    np.hs_code_8,
    np.hs_code_6,
    np.hs_code_4,
    np.hs4_group_name_vi,
    np.hs4_group_name_en,
    np.is_juice_hs2009
FROM new_products np
CROSS JOIN current_max cm;

-- 4. dim_exporter (anonymized by SHA-256 of LPAD MST; zero raw PII stored!)
INSERT INTO mart.dim_exporter
    (exporter_sk, exporter_tax_id_hash, exporter_code, raw_name_variant_count)
WITH current_max AS (
    SELECT COALESCE(MAX(CASE WHEN exporter_sk > 0 THEN exporter_sk ELSE 0 END), 0) AS max_sk
    FROM mart.dim_exporter
),
new_exporters AS (
    SELECT
        s.exporter_tax_id_hash,
        COUNT(DISTINCT s.exporter_raw_name)::INTEGER AS raw_name_variant_count
    FROM staging.stg_export_lines s
    WHERE s.report_month = $report_month
      AND s.exporter_tax_id_hash NOT IN (SELECT exporter_tax_id_hash FROM mart.dim_exporter)
    GROUP BY s.exporter_tax_id_hash
),
numbered AS (
    SELECT
        cm.max_sk + ROW_NUMBER() OVER (ORDER BY ne.exporter_tax_id_hash) AS sk,
        ne.exporter_tax_id_hash,
        ne.raw_name_variant_count
    FROM new_exporters ne
    CROSS JOIN current_max cm
)
SELECT
    sk AS exporter_sk,
    exporter_tax_id_hash,
    'EXP_' || LPAD(CAST(sk AS VARCHAR), 4, '0') AS exporter_code,
    raw_name_variant_count
FROM numbered;

-- Refresh exporter variant count across all staged months
UPDATE mart.dim_exporter d
SET raw_name_variant_count = agg.cnt
FROM (
    SELECT exporter_tax_id_hash, COUNT(DISTINCT exporter_raw_name)::INTEGER AS cnt
    FROM staging.stg_export_lines
    GROUP BY exporter_tax_id_hash
) agg
WHERE d.exporter_tax_id_hash = agg.exporter_tax_id_hash;

-- 5. dim_customer (incremental insert of unseen normalized importers; pick highest-USD display name)
INSERT INTO mart.dim_customer
    (customer_sk, customer_norm_key, customer_display_name, customer_type, is_identifiable, raw_variant_count)
WITH current_max AS (
    SELECT COALESCE(MAX(CASE WHEN customer_sk > 0 THEN customer_sk ELSE 0 END), 0) AS max_sk
    FROM mart.dim_customer
),
ranked_names AS (
    SELECT
        s.customer_norm_key,
        s.customer_display_name,
        s.customer_type,
        s.is_identifiable,
        SUM(s.reported_usd_value) AS total_usd,
        ROW_NUMBER() OVER (
            PARTITION BY s.customer_norm_key
            ORDER BY SUM(s.reported_usd_value) DESC, s.customer_display_name ASC
        ) AS rn
    FROM staging.stg_export_lines s
    WHERE s.report_month = $report_month
      AND s.customer_norm_key <> 'UNKNOWN'
    GROUP BY 1, 2, 3, 4
),
variant_counts AS (
    SELECT
        customer_norm_key,
        COUNT(DISTINCT customer_raw_name)::INTEGER AS raw_variant_count
    FROM staging.stg_export_lines
    GROUP BY customer_norm_key
),
new_customers AS (
    SELECT
        r.customer_norm_key,
        r.customer_display_name,
        r.customer_type,
        r.is_identifiable,
        COALESCE(vc.raw_variant_count, 1) AS raw_variant_count
    FROM ranked_names r
    LEFT JOIN variant_counts vc ON r.customer_norm_key = vc.customer_norm_key
    WHERE r.rn = 1
      AND r.customer_norm_key NOT IN (SELECT customer_norm_key FROM mart.dim_customer)
)
SELECT
    cm.max_sk + ROW_NUMBER() OVER (ORDER BY nc.customer_norm_key) AS customer_sk,
    nc.customer_norm_key,
    nc.customer_display_name,
    nc.customer_type,
    nc.is_identifiable,
    nc.raw_variant_count
FROM new_customers nc
CROSS JOIN current_max cm;

-- Refresh raw_variant_count across all currently loaded months
UPDATE mart.dim_customer d
SET raw_variant_count = agg.cnt
FROM (
    SELECT customer_norm_key, COUNT(DISTINCT customer_raw_name)::INTEGER AS cnt
    FROM staging.stg_export_lines
    GROUP BY customer_norm_key
) agg
WHERE d.customer_norm_key = agg.customer_norm_key;
