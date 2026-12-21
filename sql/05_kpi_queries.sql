-- =============================================================================
-- 05_kpi_queries.sql
-- Reference analytical KPI queries (KPI-01 through KPI-05 + Case Study USA HS2009)
-- =============================================================================

-- KPI-01 & KPI-02: Monthly Export Value & MoM Growth (Reported vs Clean Analytical)
WITH monthly AS (
    SELECT
        report_month,
        SUM(line_count) AS line_count,
        SUM(reported_usd_value) AS reported_usd,
        SUM(clean_usd_value) AS clean_usd,
        SUM(reported_usd_value) - SUM(clean_usd_value) AS anomaly_usd
    FROM mart.mart_market_monthly
    GROUP BY report_month
)
SELECT
    report_month,
    line_count,
    ROUND(reported_usd, 2) AS reported_usd,
    ROUND(clean_usd, 2) AS clean_usd,
    ROUND(anomaly_usd, 2) AS anomaly_usd,
    ROUND((reported_usd - LAG(reported_usd) OVER (ORDER BY report_month))
          / NULLIF(LAG(reported_usd) OVER (ORDER BY report_month), 0) * 100.0, 2) AS mom_reported_pct,
    ROUND((clean_usd - LAG(clean_usd) OVER (ORDER BY report_month))
          / NULLIF(LAG(clean_usd) OVER (ORDER BY report_month), 0) * 100.0, 2) AS mom_clean_pct
FROM monthly
ORDER BY report_month;

-- KPI-03a: Top 15 International Markets Share (Clean Analytical Scope)
WITH intl AS (
    SELECT
        market_name_std,
        region_group,
        SUM(clean_usd_value) AS clean_usd,
        SUM(line_count) AS line_count
    FROM mart.mart_market_monthly
    WHERE market_scope = 'INTERNATIONAL'
      AND is_analytical_valid = TRUE
    GROUP BY 1, 2
),
tot AS (SELECT SUM(clean_usd) AS grand_usd FROM intl)
SELECT
    i.market_name_std,
    i.region_group,
    i.line_count,
    ROUND(i.clean_usd, 2) AS clean_usd,
    ROUND(i.clean_usd / t.grand_usd * 100.0, 2) AS share_pct
FROM intl i
CROSS JOIN tot t
ORDER BY i.clean_usd DESC
LIMIT 15;

-- KPI-03b: Product Structure by HS4 Group (Clean Analytical Scope)
WITH hs4 AS (
    SELECT
        hs_code_4,
        hs4_group_name_vi,
        SUM(line_count) AS line_count,
        SUM(reported_usd_value) AS reported_usd,
        SUM(clean_usd_value) AS clean_usd
    FROM mart.mart_market_monthly
    GROUP BY 1, 2
),
tot AS (SELECT SUM(clean_usd) AS grand_clean FROM hs4)
SELECT
    h.hs_code_4,
    h.hs4_group_name_vi,
    h.line_count,
    ROUND(h.reported_usd, 2) AS reported_usd,
    ROUND(h.clean_usd, 2) AS clean_usd,
    ROUND(h.clean_usd / t.grand_clean * 100.0, 2) AS clean_share_pct
FROM hs4 h
CROSS JOIN tot t
ORDER BY h.clean_usd DESC;

-- KPI-04: Herfindahl-Hirschman Index (HHI) on International Markets (0-10,000 scale)
WITH mkt AS (
    SELECT
        market_name_std,
        SUM(clean_usd_value) AS market_usd
    FROM mart.mart_market_monthly
    WHERE market_scope = 'INTERNATIONAL'
      AND is_analytical_valid = TRUE
    GROUP BY market_name_std
),
shares AS (
    SELECT
        market_name_std,
        market_usd,
        market_usd / SUM(market_usd) OVER () * 100.0 AS share_pct
    FROM mkt
)
SELECT
    COUNT(*) AS active_international_markets,
    ROUND(SUM(market_usd), 2) AS total_international_clean_usd,
    ROUND(SUM(POWER(share_pct, 2)), 2) AS hhi_index,
    ROUND(SUM(CASE WHEN rnk <= 5 THEN share_pct ELSE 0 END), 2) AS cr5_top5_share_pct,
    ROUND(SUM(CASE WHEN rnk <= 10 THEN share_pct ELSE 0 END), 2) AS cr10_top10_share_pct
FROM (
    SELECT *, ROW_NUMBER() OVER (ORDER BY market_usd DESC) AS rnk
    FROM shares
);

-- KPI-05: Top 15 Identified B2B Importers (Clean Analytical Scope)
SELECT
    customer_display_name,
    raw_variant_count,
    declaration_count_clean,
    line_count_clean,
    ROUND(clean_usd_value, 2) AS clean_usd_value,
    ROUND(avg_clean_usd_per_decl, 2) AS avg_usd_per_decl,
    distinct_markets_clean,
    active_months_clean
FROM mart.mart_customer_summary
WHERE is_identifiable = TRUE
ORDER BY clean_usd_value DESC
LIMIT 15;
