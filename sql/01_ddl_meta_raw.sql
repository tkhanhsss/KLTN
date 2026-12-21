-- =============================================================================
-- 01_ddl_meta_raw.sql
-- Initialize schemas (meta, raw, staging, mart), metadata tracking tables,
-- reference tables, and immutable raw landing table in DuckDB.
-- =============================================================================

CREATE SCHEMA IF NOT EXISTS meta;
CREATE SCHEMA IF NOT EXISTS raw;
CREATE SCHEMA IF NOT EXISTS staging;
CREATE SCHEMA IF NOT EXISTS mart;

-- 1. File manifest tracking (DE08 standard: anti-duplicate & auditability)
CREATE TABLE IF NOT EXISTS meta.file_manifest (
    report_month       VARCHAR PRIMARY KEY,
    file_name          VARCHAR NOT NULL,
    file_sha256        VARCHAR NOT NULL,
    row_count          BIGINT NOT NULL,
    reported_usd_sum   DOUBLE NOT NULL,
    status             VARCHAR NOT NULL,
    first_loaded_at    TIMESTAMP NOT NULL,
    last_loaded_at     TIMESTAMP NOT NULL,
    load_count         INTEGER NOT NULL DEFAULT 1
);

-- 2. Pipeline execution audit log
CREATE TABLE IF NOT EXISTS meta.pipeline_runs (
    run_id             VARCHAR PRIMARY KEY,
    started_at         TIMESTAMP NOT NULL,
    finished_at        TIMESTAMP,
    duration_sec       DOUBLE,
    mode               VARCHAR NOT NULL,
    target_months      VARCHAR NOT NULL,
    status             VARCHAR NOT NULL,
    rows_loaded        BIGINT DEFAULT 0,
    error_message      VARCHAR
);

-- 3. Source-to-target reconciliation audit log
CREATE TABLE IF NOT EXISTS meta.reconciliation_log (
    run_id             VARCHAR NOT NULL,
    checked_at         TIMESTAMP NOT NULL,
    report_month       VARCHAR NOT NULL,
    raw_rows           BIGINT NOT NULL,
    staging_rows       BIGINT NOT NULL,
    fact_rows          BIGINT NOT NULL,
    mart_rows          BIGINT NOT NULL,
    raw_usd            DOUBLE NOT NULL,
    staging_usd        DOUBLE NOT NULL,
    fact_usd           DOUBLE NOT NULL,
    mart_usd           DOUBLE NOT NULL,
    row_diff           BIGINT NOT NULL,
    usd_diff           DOUBLE NOT NULL,
    reconcile_status   VARCHAR NOT NULL
);

-- 4. Reference tables (reloaded cleanly from config/*.csv)
CREATE TABLE IF NOT EXISTS meta.ref_hs20 (
    hs_code_4          VARCHAR PRIMARY KEY,
    hs4_group_name_vi  VARCHAR NOT NULL,
    hs4_group_name_en  VARCHAR NOT NULL,
    is_juice_hs2009    BOOLEAN NOT NULL
);

CREATE TABLE IF NOT EXISTS meta.ref_market_region (
    raw_country_name   VARCHAR PRIMARY KEY,
    market_name_std    VARCHAR NOT NULL,
    market_scope       VARCHAR NOT NULL,
    region_group       VARCHAR NOT NULL
);

CREATE TABLE IF NOT EXISTS meta.ref_customer_mapping (
    norm_key_source        VARCHAR PRIMARY KEY,
    canonical_norm_key     VARCHAR NOT NULL,
    canonical_display_name VARCHAR NOT NULL,
    override_reason        VARCHAR
);

-- 5. Raw landing table (preserves all 33 original columns + landing metadata)
CREATE TABLE IF NOT EXISTS raw.export_declarations (
    "Năm"                       INTEGER,
    "Tháng"                     INTEGER,
    "Ngày"                      VARCHAR,
    "MST Cty xuất khẩu"         VARCHAR,
    "Tên Cty xuất khẩu"         VARCHAR,
    "Địa chỉ Cty xuất khẩu"     VARCHAR,
    "Điện thoại Cty xuất khẩu"  VARCHAR,
    "Tên Cty nhập khẩu"         VARCHAR,
    "Địa chỉ Cty nhập khẩu"     VARCHAR,
    "HS code"                   VARCHAR,
    "Mã sản phẩm"               VARCHAR,
    "Tên sản phẩm"              VARCHAR,
    "Xuất xứ"                   VARCHAR,
    "Thuế suất XNK"             DOUBLE,
    "Đơn vị tính"               VARCHAR,
    "Số Lượng"                  DOUBLE,
    "Đơn giá Nguyên tệ"         DOUBLE,
    "Đơn giá khai báo(USD)"     DOUBLE,
    "Trị giá USD"               DOUBLE,
    "Nguyên tệ"                 VARCHAR,
    "Tỷ giá nguyên tệ"          DOUBLE,
    "Tỷ giá USD"                DOUBLE,
    "Mã phương thức thanh toán" VARCHAR,
    "Điều kiện giao hàng"       VARCHAR,
    "Phương tiện vận chuyển"    VARCHAR,
    "Tên nuớc xuất khẩu"        VARCHAR,
    "Tên nước nhập khẩu"        VARCHAR,
    "Chi cục hải quan"          VARCHAR,
    "Loại hình"                 VARCHAR,
    "Số tờ khai"                VARCHAR,
    "Tờ khai"                   VARCHAR,
    "Số hợp đồng"               VARCHAR,
    "Ngày hợp đồng"             VARCHAR,
    source_excel_row_num        BIGINT,
    "Ngày_ISO"                  VARCHAR,
    "Ngày_hợp_đồng_ISO"         VARCHAR,
    report_month                VARCHAR NOT NULL,
    source_month_row_num        BIGINT NOT NULL,
    source_file_name            VARCHAR NOT NULL,
    ingested_at                 TIMESTAMP NOT NULL
);

-- 6. Staging table DDL
CREATE TABLE IF NOT EXISTS staging.stg_export_lines (
    export_line_sk                VARCHAR PRIMARY KEY,
    report_month                  VARCHAR NOT NULL,
    source_file_name              VARCHAR NOT NULL,
    source_month_row_num          BIGINT NOT NULL,
    declaration_date              DATE NOT NULL,
    date_sk                       INTEGER NOT NULL,
    contract_date                 DATE,
    declaration_no                VARCHAR NOT NULL,
    declaration_full              VARCHAR NOT NULL,
    contract_no                   VARCHAR,
    exporter_tax_id_hash          VARCHAR NOT NULL,
    exporter_raw_name             VARCHAR NOT NULL,
    customer_raw_name             VARCHAR NOT NULL,
    customer_norm_key             VARCHAR NOT NULL,
    customer_display_name         VARCHAR NOT NULL,
    customer_type                 VARCHAR NOT NULL,
    is_identifiable               BOOLEAN NOT NULL,
    market_name_std               VARCHAR NOT NULL,
    market_scope                  VARCHAR NOT NULL,
    region_group                  VARCHAR NOT NULL,
    hs_code_8                     VARCHAR NOT NULL,
    hs_code_6                     VARCHAR NOT NULL,
    hs_code_4                     VARCHAR NOT NULL,
    hs4_group_name_vi             VARCHAR NOT NULL,
    hs4_group_name_en             VARCHAR NOT NULL,
    is_juice_hs2009               BOOLEAN NOT NULL,
    product_code_raw              VARCHAR,
    product_description           VARCHAR,
    origin_country                VARCHAR,
    export_type                   VARCHAR,
    customs_office                VARCHAR,
    incoterms                     VARCHAR,
    transport_mode                VARCHAR,
    payment_method                VARCHAR,
    currency_code                 VARCHAR,
    raw_uom                       VARCHAR,
    raw_quantity                  DOUBLE NOT NULL,
    std_weight_kg                 DOUBLE,
    is_weight_convertible         BOOLEAN NOT NULL,
    is_mislabeled_barrel_flag     BOOLEAN NOT NULL,
    unit_price_orig               DOUBLE,
    unit_price_usd                DOUBLE,
    reported_usd_value            DOUBLE NOT NULL,
    implied_orig_usd_value        DOUBLE,
    fx_orig_vnd                   DOUBLE,
    fx_usd_vnd                    DOUBLE,
    dq_price_mismatch_flag        BOOLEAN NOT NULL,
    dq_severe_price_anomaly_flag  BOOLEAN NOT NULL,
    dq_invalid_contract_date_flag BOOLEAN NOT NULL,
    dq_mst_padded_flag            BOOLEAN NOT NULL,
    is_analytical_valid           BOOLEAN NOT NULL,
    staged_at                     TIMESTAMP NOT NULL
);

-- 7. Mart Dimension & Fact DDLs (Kimball Star Schema)
CREATE TABLE IF NOT EXISTS mart.dim_date (
    date_sk      INTEGER PRIMARY KEY,
    full_date    DATE NOT NULL,
    year         INTEGER NOT NULL,
    quarter      INTEGER NOT NULL,
    month        INTEGER NOT NULL,
    year_month   VARCHAR NOT NULL,
    day_of_month INTEGER NOT NULL,
    day_of_week  INTEGER NOT NULL,
    is_weekend   BOOLEAN NOT NULL
);

CREATE TABLE IF NOT EXISTS mart.dim_customer (
    customer_sk           INTEGER PRIMARY KEY,
    customer_norm_key     VARCHAR UNIQUE NOT NULL,
    customer_display_name VARCHAR NOT NULL,
    customer_type         VARCHAR NOT NULL,
    is_identifiable       BOOLEAN NOT NULL,
    raw_variant_count     INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS mart.dim_exporter (
    exporter_sk            INTEGER PRIMARY KEY,
    exporter_tax_id_hash   VARCHAR UNIQUE NOT NULL,
    exporter_code          VARCHAR UNIQUE NOT NULL,
    raw_name_variant_count INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS mart.dim_market (
    market_sk       INTEGER PRIMARY KEY,
    market_name_std VARCHAR UNIQUE NOT NULL,
    market_scope    VARCHAR NOT NULL,
    region_group    VARCHAR NOT NULL
);

CREATE TABLE IF NOT EXISTS mart.dim_product (
    product_sk        INTEGER PRIMARY KEY,
    hs_code_8         VARCHAR UNIQUE NOT NULL,
    hs_code_6         VARCHAR NOT NULL,
    hs_code_4         VARCHAR NOT NULL,
    hs4_group_name_vi VARCHAR NOT NULL,
    hs4_group_name_en VARCHAR NOT NULL,
    is_juice_hs2009   BOOLEAN NOT NULL
);

CREATE TABLE IF NOT EXISTS mart.fact_export_line (
    export_line_sk                VARCHAR PRIMARY KEY,
    date_sk                       INTEGER NOT NULL,
    customer_sk                   INTEGER NOT NULL,
    exporter_sk                   INTEGER NOT NULL,
    market_sk                     INTEGER NOT NULL,
    product_sk                    INTEGER NOT NULL,
    report_month                  VARCHAR NOT NULL,
    declaration_no                VARCHAR NOT NULL,
    declaration_full              VARCHAR NOT NULL,
    contract_date                 DATE,
    export_type                   VARCHAR,
    customs_office                VARCHAR,
    incoterms                     VARCHAR,
    transport_mode                VARCHAR,
    payment_method                VARCHAR,
    currency_code                 VARCHAR,
    origin_country                VARCHAR,
    product_description           VARCHAR,
    raw_uom                       VARCHAR,
    raw_quantity                  DOUBLE NOT NULL,
    std_weight_kg                 DOUBLE,
    is_weight_convertible         BOOLEAN NOT NULL,
    is_mislabeled_barrel_flag     BOOLEAN NOT NULL,
    unit_price_orig               DOUBLE,
    unit_price_usd                DOUBLE,
    reported_usd_value            DOUBLE NOT NULL,
    implied_orig_usd_value        DOUBLE,
    dq_price_mismatch_flag        BOOLEAN NOT NULL,
    dq_severe_price_anomaly_flag  BOOLEAN NOT NULL,
    dq_invalid_contract_date_flag BOOLEAN NOT NULL,
    dq_mst_padded_flag            BOOLEAN NOT NULL,
    is_analytical_valid           BOOLEAN NOT NULL
);

-- Pre-aggregated analytical Mart tables (rebuilt after monthly loads)
CREATE TABLE IF NOT EXISTS mart.mart_market_monthly (
    report_month         VARCHAR NOT NULL,
    market_sk            INTEGER NOT NULL,
    market_name_std      VARCHAR NOT NULL,
    market_scope         VARCHAR NOT NULL,
    region_group         VARCHAR NOT NULL,
    product_sk           INTEGER NOT NULL,
    hs_code_8            VARCHAR NOT NULL,
    hs_code_4            VARCHAR NOT NULL,
    hs4_group_name_vi    VARCHAR NOT NULL,
    is_juice_hs2009      BOOLEAN NOT NULL,
    is_analytical_valid  BOOLEAN NOT NULL,
    line_count           BIGINT NOT NULL,
    declaration_count    BIGINT NOT NULL,
    reported_usd_value   DOUBLE NOT NULL,
    clean_usd_value      DOUBLE NOT NULL,
    std_weight_kg        DOUBLE NOT NULL
);

CREATE TABLE IF NOT EXISTS mart.mart_customer_summary (
    customer_sk              INTEGER PRIMARY KEY,
    customer_norm_key        VARCHAR NOT NULL,
    customer_display_name    VARCHAR NOT NULL,
    customer_type            VARCHAR NOT NULL,
    is_identifiable          BOOLEAN NOT NULL,
    raw_variant_count        INTEGER NOT NULL,
    line_count_all           BIGINT NOT NULL,
    declaration_count_all    BIGINT NOT NULL,
    reported_usd_all         DOUBLE NOT NULL,
    line_count_clean         BIGINT NOT NULL,
    declaration_count_clean  BIGINT NOT NULL,
    clean_usd_value          DOUBLE NOT NULL,
    avg_clean_usd_per_decl   DOUBLE,
    std_weight_kg_clean      DOUBLE NOT NULL,
    distinct_markets_clean   BIGINT NOT NULL,
    distinct_hs4_clean       BIGINT NOT NULL,
    active_months_clean      BIGINT NOT NULL,
    first_export_date        DATE,
    last_export_date         DATE
);
