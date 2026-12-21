-- =============================================================================
-- 02_staging_transform.sql
-- Partition-isolated Delete-Insert transform from raw.export_declarations
-- into staging.stg_export_lines for a single report_month.
-- Parameters: $report_month, $anon_salt
-- =============================================================================

DELETE FROM staging.stg_export_lines
WHERE report_month = $report_month;

INSERT INTO staging.stg_export_lines
WITH base AS (
    SELECT
        r.report_month,
        r.source_file_name,
        r.source_month_row_num,
        CAST(r."Ngày_ISO" AS DATE) AS declaration_date,
        r."Ngày_hợp_đồng_ISO" AS raw_contract_date_iso,
        TRIM(CAST(r."Số tờ khai" AS VARCHAR)) AS declaration_no,
        TRIM(CAST(r."Tờ khai" AS VARCHAR)) AS declaration_full,
        NULLIF(NULLIF(TRIM(CAST(r."Số hợp đồng" AS VARCHAR)), ''), '0') AS contract_no,
        TRIM(CAST(r."MST Cty xuất khẩu" AS VARCHAR)) AS mst_raw,
        TRIM(CAST(r."Tên Cty xuất khẩu" AS VARCHAR)) AS exporter_raw_name,
        TRIM(CAST(r."Tên Cty nhập khẩu" AS VARCHAR)) AS customer_raw_name,
        TRIM(COALESCE(CAST(r."Tên nước nhập khẩu" AS VARCHAR), '')) AS raw_country_name,
        TRIM(CAST(r."HS code" AS VARCHAR)) AS hs_code_8,
        NULLIF(TRIM(CAST(r."Mã sản phẩm" AS VARCHAR)), '') AS product_code_raw,
        NULLIF(TRIM(CAST(r."Tên sản phẩm" AS VARCHAR)), '') AS product_description,
        NULLIF(TRIM(CAST(r."Xuất xứ" AS VARCHAR)), '') AS origin_country,
        NULLIF(TRIM(CAST(r."Loại hình" AS VARCHAR)), '') AS export_type,
        NULLIF(TRIM(CAST(r."Chi cục hải quan" AS VARCHAR)), '') AS customs_office,
        NULLIF(TRIM(CAST(r."Điều kiện giao hàng" AS VARCHAR)), '') AS incoterms,
        NULLIF(TRIM(CAST(r."Phương tiện vận chuyển" AS VARCHAR)), '') AS transport_mode,
        CASE
            WHEN NULLIF(TRIM(CAST(r."Mã phương thức thanh toán" AS VARCHAR)), '') IS NULL
              OR TRIM(CAST(r."Mã phương thức thanh toán" AS VARCHAR)) = '0'
                THEN 'UNKNOWN'
            ELSE UPPER(TRIM(CAST(r."Mã phương thức thanh toán" AS VARCHAR)))
        END AS payment_method,
        CASE
            WHEN NULLIF(TRIM(CAST(r."Nguyên tệ" AS VARCHAR)), '') IS NULL
              OR TRIM(CAST(r."Nguyên tệ" AS VARCHAR)) = '0'
                THEN 'UNKNOWN'
            ELSE UPPER(TRIM(CAST(r."Nguyên tệ" AS VARCHAR)))
        END AS currency_code,
        TRIM(COALESCE(CAST(r."Đơn vị tính" AS VARCHAR), 'Khác')) AS raw_uom,
        CAST(r."Số Lượng" AS DOUBLE) AS raw_quantity,
        CAST(r."Đơn giá Nguyên tệ" AS DOUBLE) AS unit_price_orig,
        CAST(r."Đơn giá khai báo(USD)" AS DOUBLE) AS unit_price_usd,
        CAST(r."Trị giá USD" AS DOUBLE) AS reported_usd_value,
        CAST(r."Tỷ giá nguyên tệ" AS DOUBLE) AS fx_orig_vnd,
        CAST(r."Tỷ giá USD" AS DOUBLE) AS fx_usd_vnd
    FROM raw.export_declarations r
    WHERE r.report_month = $report_month
),
normalized AS (
    SELECT
        b.*,
        -- Restore leading zeros stripped by Excel for 10-digit HQ MST and 13-digit branch MST
        CASE
            WHEN LENGTH(b.mst_raw) = 9  THEN LPAD(b.mst_raw, 10, '0')
            WHEN LENGTH(b.mst_raw) = 12 THEN LPAD(b.mst_raw, 13, '0')
            ELSE b.mst_raw
        END AS mst_std,
        (LENGTH(b.mst_raw) IN (9, 12)) AS dq_mst_padded_flag,

        -- Classify customer identifiability without false-positiving real B2B 'RETAIL TRADING' firms
        CASE
            WHEN b.customer_raw_name = '' OR UPPER(b.customer_raw_name) IN ('KHAC', 'KHÁC', 'UNKNOWN', 'KHONG XAC DINH', 'KHÔNG XÁC ĐỊNH', 'NONE', 'NULL')
                THEN 'UNKNOWN'
            WHEN REGEXP_MATCHES(UPPER(b.customer_raw_name), '(HANH KHACH|HÀNH KHÁCH|PASSENGER)')
                THEN 'PASSENGER'
            WHEN REGEXP_MATCHES(UPPER(b.customer_raw_name), '(KHACH LE|KHÁCH LẺ|KHACH DI QUOC TE)')
                THEN 'RETAIL_AIRPORT'
            ELSE 'IDENTIFIED_B2B'
        END AS customer_type,

        -- Basic punctuation + conservative legal suffix normalization for Entity Resolution
        TRIM(
            REGEXP_REPLACE(
                REGEXP_REPLACE(
                    REGEXP_REPLACE(
                        REGEXP_REPLACE(
                            REGEXP_REPLACE(
                                REGEXP_REPLACE(
                                    REGEXP_REPLACE(
                                        REGEXP_REPLACE(
                                            REGEXP_REPLACE(
                                                UPPER(b.customer_raw_name),
                                                '[^A-Z0-9]+', ' ', 'g'
                                            ),
                                            '\bCOMPANY LIMITED\b', 'CO LTD', 'g'
                                        ),
                                        '\bPRIVATE LIMITED\b', 'PTE LTD', 'g'
                                    ),
                                    '\bCORPORATION\b', 'CORP', 'g'
                                ),
                                '\bINCORPORATED\b', 'INC', 'g'
                            ),
                            '\bLIMITED\b', 'LTD', 'g'
                        ),
                        '\bL L C\b', 'LLC', 'g'
                    ),
                    '\bCO LLC\b', 'LLC', 'g'
                ),
                '\s+', ' ', 'g'
            )
        ) AS norm_key_auto,

        -- Valid contract date (strip Excel sentinel 1900-12-30 / 1901-01-30 and > 2026)
        CASE
            WHEN b.raw_contract_date_iso BETWEEN '2020-01-01' AND '2026-12-31'
                THEN CAST(b.raw_contract_date_iso AS DATE)
            ELSE NULL
        END AS contract_date_clean
    FROM base b
),
enriched AS (
    SELECT
        sha256(n.report_month || '|' || CAST(n.source_month_row_num AS VARCHAR)) AS export_line_sk,
        n.report_month,
        n.source_file_name,
        n.source_month_row_num,
        n.declaration_date,
        CAST(strftime(n.declaration_date, '%Y%m%d') AS INTEGER) AS date_sk,
        n.contract_date_clean AS contract_date,
        n.declaration_no,
        n.declaration_full,
        n.contract_no,
        sha256($anon_salt || '|' || n.mst_std) AS exporter_tax_id_hash,
        n.exporter_raw_name,
        n.customer_raw_name,
        CASE
            WHEN n.customer_type = 'UNKNOWN' THEN 'UNKNOWN'
            ELSE COALESCE(cm.canonical_norm_key, n.norm_key_auto)
        END AS customer_norm_key,
        CASE
            WHEN n.customer_type = 'UNKNOWN' THEN 'UNKNOWN'
            ELSE COALESCE(cm.canonical_display_name, n.customer_raw_name)
        END AS customer_display_name,
        n.customer_type,
        (n.customer_type = 'IDENTIFIED_B2B') AS is_identifiable,
        COALESCE(mr.market_name_std, NULLIF(n.raw_country_name, ''), 'UNKNOWN') AS market_name_std,
        COALESCE(
            mr.market_scope,
            CASE WHEN n.raw_country_name = '' THEN 'UNKNOWN' ELSE 'INTERNATIONAL' END
        ) AS market_scope,
        COALESCE(mr.region_group, 'Other / Unmapped') AS region_group,
        n.hs_code_8,
        LEFT(n.hs_code_8, 6) AS hs_code_6,
        LEFT(n.hs_code_8, 4) AS hs_code_4,
        COALESCE(h.hs4_group_name_vi, 'Khác (Chương 20)') AS hs4_group_name_vi,
        COALESCE(h.hs4_group_name_en, 'Other (Chapter 20)') AS hs4_group_name_en,
        COALESCE(h.is_juice_hs2009, FALSE) AS is_juice_hs2009,
        n.product_code_raw,
        n.product_description,
        n.origin_country,
        n.export_type,
        n.customs_office,
        n.incoterms,
        n.transport_mode,
        n.payment_method,
        n.currency_code,
        n.raw_uom,
        n.raw_quantity,
        -- Strictly convert only physically unambiguous mass units to kg
        CASE
            WHEN n.raw_uom = 'Khối lượng (kg)'  THEN n.raw_quantity
            WHEN n.raw_uom = 'Khối lượng (tấn)' THEN n.raw_quantity * 1000.0
            WHEN n.raw_uom = 'Khối lượng (lbs)' THEN n.raw_quantity * 0.45359237
            ELSE NULL
        END AS std_weight_kg,
        (n.raw_uom IN ('Khối lượng (kg)', 'Khối lượng (tấn)', 'Khối lượng (lbs)')) AS is_weight_convertible,
        (n.raw_uom = 'Thể tích (barrel)') AS is_mislabeled_barrel_flag,
        n.unit_price_orig,
        n.unit_price_usd,
        n.reported_usd_value,
        CASE
            WHEN n.currency_code = 'USD' THEN n.raw_quantity * n.unit_price_orig
            ELSE NULL
        END AS implied_orig_usd_value,
        n.fx_orig_vnd,
        n.fx_usd_vnd,
        -- Soft warning flag: USD row where invoice unit price differs from customs USD unit price > 1%
        (
            n.currency_code = 'USD'
            AND ABS(n.unit_price_orig - n.unit_price_usd)
                > GREATEST(0.01, 0.01 * GREATEST(ABS(n.unit_price_orig), ABS(n.unit_price_usd)))
        ) AS dq_price_mismatch_flag,
        -- Hard anomaly flag: severe valuation distortion (>10x/<0.1x price ratio, >100 USD/kg, or >$5M line)
        (
            (
                n.currency_code = 'USD'
                AND n.unit_price_orig > 0
                AND (
                    (n.unit_price_usd / n.unit_price_orig) > 10.0
                    OR (n.unit_price_usd / n.unit_price_orig) < 0.1
                )
            )
            OR (n.raw_uom = 'Khối lượng (kg)' AND n.unit_price_usd > 100.0)
            OR (n.reported_usd_value > 5000000.0)
        ) AS dq_severe_price_anomaly_flag,
        -- Invalid contract date flag: sentinel date, out-of-range, or after declaration date
        (
            n.contract_date_clean IS NULL
            OR n.contract_date_clean > n.declaration_date
        ) AS dq_invalid_contract_date_flag,
        n.dq_mst_padded_flag
    FROM normalized n
    LEFT JOIN meta.ref_customer_mapping cm
        ON n.norm_key_auto = cm.norm_key_source
    LEFT JOIN meta.ref_market_region mr
        ON n.raw_country_name = mr.raw_country_name
    LEFT JOIN meta.ref_hs20 h
        ON LEFT(n.hs_code_8, 4) = h.hs_code_4
)
SELECT
    export_line_sk,
    report_month,
    source_file_name,
    source_month_row_num,
    declaration_date,
    date_sk,
    contract_date,
    declaration_no,
    declaration_full,
    contract_no,
    exporter_tax_id_hash,
    exporter_raw_name,
    customer_raw_name,
    customer_norm_key,
    customer_display_name,
    customer_type,
    is_identifiable,
    market_name_std,
    market_scope,
    region_group,
    hs_code_8,
    hs_code_6,
    hs_code_4,
    hs4_group_name_vi,
    hs4_group_name_en,
    is_juice_hs2009,
    product_code_raw,
    product_description,
    origin_country,
    export_type,
    customs_office,
    incoterms,
    transport_mode,
    payment_method,
    currency_code,
    raw_uom,
    raw_quantity,
    std_weight_kg,
    is_weight_convertible,
    is_mislabeled_barrel_flag,
    unit_price_orig,
    unit_price_usd,
    reported_usd_value,
    implied_orig_usd_value,
    fx_orig_vnd,
    fx_usd_vnd,
    dq_price_mismatch_flag,
    dq_severe_price_anomaly_flag,
    dq_invalid_contract_date_flag,
    dq_mst_padded_flag,
    NOT dq_severe_price_anomaly_flag AS is_analytical_valid,
    CURRENT_TIMESTAMP AS staged_at
FROM enriched;
