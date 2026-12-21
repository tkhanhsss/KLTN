"""Core DuckDB ETL pipeline for the Vietnam FMCG HS Chapter 20 Customer & Market Data Mart.

Supports:
- 3-layer architecture (Raw -> Staging -> Mart) with Kimball Star Schema
- Incremental monthly partition loading (Delete-Insert idempotency)
- File manifest tracking (SHA-256) and pipeline execution / reconciliation logs
- Pre-ingestion schema validation (fail-fast) & post-load DQ checks
- Mart export to Parquet/CSV for Power BI Desktop
- Clean execution on both the full 7-month dataset and the anonymized sample
"""

from __future__ import annotations

import hashlib
import json
import os
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable

import duckdb
import pandas as pd
import yaml

ROOT = Path(__file__).resolve().parent.parent

REQUIRED_RAW_COLUMNS = [
    "Năm",
    "Tháng",
    "Ngày",
    "MST Cty xuất khẩu",
    "Tên Cty xuất khẩu",
    "Địa chỉ Cty xuất khẩu",
    "Điện thoại Cty xuất khẩu",
    "Tên Cty nhập khẩu",
    "Địa chỉ Cty nhập khẩu",
    "HS code",
    "Mã sản phẩm",
    "Tên sản phẩm",
    "Xuất xứ",
    "Thuế suất XNK",
    "Đơn vị tính",
    "Số Lượng",
    "Đơn giá Nguyên tệ",
    "Đơn giá khai báo(USD)",
    "Trị giá USD",
    "Nguyên tệ",
    "Tỷ giá nguyên tệ",
    "Tỷ giá USD",
    "Mã phương thức thanh toán",
    "Điều kiện giao hàng",
    "Phương tiện vận chuyển",
    "Tên nuớc xuất khẩu",
    "Tên nước nhập khẩu",
    "Chi cục hải quan",
    "Loại hình",
    "Số tờ khai",
    "Tờ khai",
    "Số hợp đồng",
    "Ngày hợp đồng",
    "source_excel_row_num",
    "Ngày_ISO",
    "Ngày_hợp_đồng_ISO",
    "report_month",
    "source_month_row_num",
    "source_file_name",
]


class SchemaValidationError(ValueError):
    """Raised when an incoming landing Parquet file violates the required schema contract."""


class DataQualityError(ValueError):
    """Raised when critical data quality assertions fail during strict validation."""


def load_config(config_path: Path | None = None) -> dict:
    path = config_path or (ROOT / "config" / "pipeline_config.yaml")
    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


class ExportDataMartPipeline:
    """Orchestrates Raw -> Staging -> Mart loading, reconciliation, QA, and BI export."""

    def __init__(
        self,
        db_path: Path | None = None,
        config_path: Path | None = None,
    ) -> None:
        self.cfg = load_config(config_path)
        self.db_path = db_path or (ROOT / self.cfg["paths"]["warehouse_db"])
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.sql_dir = ROOT / "sql"
        self.config_dir = ROOT / self.cfg["paths"]["config_dir"]
        salt_env = self.cfg["privacy"]["hash_salt_env_var"]
        self.anon_salt = os.environ.get(salt_env, self.cfg["privacy"]["default_dev_salt"])
        self.recon_tol = float(self.cfg["data_quality"]["reconciliation_usd_tol"])

    def _connect(self) -> duckdb.DuckDBPyConnection:
        return duckdb.connect(str(self.db_path))

    def _read_sql(self, filename: str) -> str:
        return (self.sql_dir / filename).read_text(encoding="utf-8")

    def _execute_sql_file(
        self,
        con: duckdb.DuckDBPyConnection,
        filename: str,
        params: dict[str, object] | None = None,
    ) -> None:
        """Execute a multi-statement SQL file statement-by-statement with parameter binding."""
        raw_sql = self._read_sql(filename)
        # Strip full-line comments and split on semicolons
        cleaned_lines = [
            line for line in raw_sql.splitlines() if not line.lstrip().startswith("--")
        ]
        statements = [s.strip() for s in "\n".join(cleaned_lines).split(";") if s.strip()]
        for stmt in statements:
            if params:
                used = {k: v for k, v in params.items() if f"${k}" in stmt}
                if used:
                    con.execute(stmt, used)
                else:
                    con.execute(stmt)
            else:
                con.execute(stmt)

    def initialize_warehouse(self, con: duckdb.DuckDBPyConnection | None = None) -> None:
        """Create schemas/tables and refresh reference lookup tables from config/*.csv."""
        close_after = con is None
        con = con or self._connect()
        try:
            con.execute(self._read_sql("01_ddl_meta_raw.sql"))

            # Reload HS20 reference
            hs_df = pd.read_csv(self.config_dir / "hs20_reference.csv", dtype={"hs_code_4": str})
            con.execute("DELETE FROM meta.ref_hs20")
            con.register("_tmp_hs20", hs_df)
            con.execute(
                """
                INSERT INTO meta.ref_hs20
                SELECT TRIM(hs_code_4), hs4_group_name_vi, hs4_group_name_en, CAST(is_juice_hs2009 AS BOOLEAN)
                FROM _tmp_hs20
                """
            )
            con.unregister("_tmp_hs20")

            # Reload Market/Region reference (preserve empty string key!)
            mr_df = pd.read_csv(
                self.config_dir / "market_region_map.csv",
                dtype=str,
                keep_default_na=False,
            )
            con.execute("DELETE FROM meta.ref_market_region")
            con.register("_tmp_mr", mr_df)
            con.execute(
                """
                INSERT INTO meta.ref_market_region
                SELECT TRIM(raw_country_name), market_name_std, market_scope, region_group
                FROM _tmp_mr
                """
            )
            con.unregister("_tmp_mr")

            # Reload Customer canonical mapping
            cm_df = pd.read_csv(
                self.config_dir / "customer_mapping.csv",
                dtype=str,
                keep_default_na=False,
            )
            con.execute("DELETE FROM meta.ref_customer_mapping")
            con.register("_tmp_cm", cm_df)
            con.execute(
                """
                INSERT INTO meta.ref_customer_mapping
                SELECT TRIM(norm_key_source), TRIM(canonical_norm_key),
                       TRIM(canonical_display_name), override_reason
                FROM _tmp_cm
                """
            )
            con.unregister("_tmp_cm")
        finally:
            if close_after:
                con.close()

    def validate_source_schema(self, parquet_path: Path) -> list[str]:
        """Fail-fast contract validation ensuring all 33 raw columns + metadata exist."""
        if not parquet_path.exists():
            raise FileNotFoundError(f"Landing Parquet file not found: {parquet_path}")
        probe = duckdb.connect()
        try:
            cols = [
                row[0]
                for row in probe.execute(
                    f"DESCRIBE SELECT * FROM read_parquet('{parquet_path.as_posix()}')"
                ).fetchall()
            ]
        finally:
            probe.close()

        missing = [c for c in REQUIRED_RAW_COLUMNS if c not in cols]
        if missing:
            raise SchemaValidationError(
                f"Schema contract violation in {parquet_path.name}: missing columns {missing}"
            )
        return cols

    def run_dq_checks(
        self,
        con: duckdb.DuckDBPyConnection,
        report_month: str | None = None,
    ) -> list[dict]:
        """Execute automated DQ-01..DQ-04 & REC-01 rules and return structured results."""
        m_filter_stg = f"WHERE report_month = '{report_month}'" if report_month else ""
        m_filter_fact = f"WHERE f.report_month = '{report_month}'" if report_month else ""

        checks: list[dict] = []

        # DQ-01a: Required non-null fields
        null_violations = con.execute(
            f"""
            SELECT COUNT(*) FROM staging.stg_export_lines {m_filter_stg}
            {'AND' if m_filter_stg else 'WHERE'} (
                export_line_sk IS NULL OR declaration_date IS NULL OR declaration_no IS NULL
                OR hs_code_8 IS NULL OR reported_usd_value IS NULL OR raw_quantity IS NULL
            )
            """
        ).fetchone()[0]
        checks.append({
            "test_id": "DQ-01a",
            "name": "Completeness of critical fields",
            "violations": int(null_violations),
            "status": "PASS" if null_violations == 0 else "FAIL",
        })

        # DQ-01b: HS Chapter 20 validity (8 digits starting with '20')
        hs_violations = con.execute(
            f"""
            SELECT COUNT(*) FROM staging.stg_export_lines {m_filter_stg}
            {'AND' if m_filter_stg else 'WHERE'} NOT REGEXP_MATCHES(hs_code_8, '^20[0-9]{{6}}$')
            """
        ).fetchone()[0]
        checks.append({
            "test_id": "DQ-01b",
            "name": "HS Chapter 20 format validity (^20xxxxxx)",
            "violations": int(hs_violations),
            "status": "PASS" if hs_violations == 0 else "FAIL",
        })

        # DQ-02a: Fact PK uniqueness
        dup_pk = con.execute(
            f"""
            SELECT COUNT(*) - COUNT(DISTINCT export_line_sk)
            FROM mart.fact_export_line f {m_filter_fact}
            """
        ).fetchone()[0]
        checks.append({
            "test_id": "DQ-02a",
            "name": "Fact PK uniqueness (export_line_sk)",
            "violations": int(dup_pk),
            "status": "PASS" if dup_pk == 0 else "FAIL",
        })

        # DQ-02b: Referential integrity across all 5 dimensions
        orphan_fk = con.execute(
            f"""
            SELECT COUNT(*)
            FROM mart.fact_export_line f
            LEFT JOIN mart.dim_date     dd ON f.date_sk     = dd.date_sk
            LEFT JOIN mart.dim_customer dc ON f.customer_sk = dc.customer_sk
            LEFT JOIN mart.dim_exporter de ON f.exporter_sk = de.exporter_sk
            LEFT JOIN mart.dim_market   dm ON f.market_sk   = dm.market_sk
            LEFT JOIN mart.dim_product  dp ON f.product_sk  = dp.product_sk
            {m_filter_fact}
            {'AND' if m_filter_fact else 'WHERE'} (
                dd.date_sk IS NULL OR dc.customer_sk IS NULL OR de.exporter_sk IS NULL
                OR dm.market_sk IS NULL OR dp.product_sk IS NULL
            )
            """
        ).fetchone()[0]
        checks.append({
            "test_id": "DQ-02b",
            "name": "Referential integrity (0 orphan FKs across 5 dims)",
            "violations": int(orphan_fk),
            "status": "PASS" if orphan_fk == 0 else "FAIL",
        })

        # DQ-03a: Positive USD & Quantity
        non_pos = con.execute(
            f"""
            SELECT COUNT(*) FROM staging.stg_export_lines {m_filter_stg}
            {'AND' if m_filter_stg else 'WHERE'} (
                reported_usd_value IS NULL OR reported_usd_value <= 0
                OR raw_quantity IS NULL OR raw_quantity <= 0
            )
            """
        ).fetchone()[0]
        checks.append({
            "test_id": "DQ-03a",
            "name": "Positive USD value and quantity",
            "violations": int(non_pos),
            "status": "PASS" if non_pos == 0 else "FAIL",
        })

        # DQ-03b: Zero remaining sentinel contract dates (1900/1901)
        bad_cdate = con.execute(
            f"""
            SELECT COUNT(*) FROM mart.fact_export_line f {m_filter_fact}
            {'AND' if m_filter_fact else 'WHERE'} (
                f.contract_date IS NOT NULL
                AND (f.contract_date < DATE '2020-01-01' OR f.contract_date > DATE '2026-12-31')
            )
            """
        ).fetchone()[0]
        checks.append({
            "test_id": "DQ-03b",
            "name": "No sentinel/out-of-range contract dates in Fact",
            "violations": int(bad_cdate),
            "status": "PASS" if bad_cdate == 0 else "FAIL",
        })

        # DQ-04: Exporter anonymization compliance (code matches EXP_xxxx or EXP_UNKNOWN, 64-char hash)
        pii_leak = con.execute(
            """
            SELECT COUNT(*) FROM mart.dim_exporter
            WHERE exporter_sk > 0
              AND (
                  NOT REGEXP_MATCHES(exporter_code, '^EXP_[0-9]{4,}$')
                  OR LENGTH(exporter_tax_id_hash) <> 64
              )
            """
        ).fetchone()[0]
        checks.append({
            "test_id": "DQ-04",
            "name": "Exporter anonymization compliance (0 PII in dim_exporter)",
            "violations": int(pii_leak),
            "status": "PASS" if pii_leak == 0 else "FAIL",
        })

        return checks

    def _reconcile_month(
        self, con: duckdb.DuckDBPyConnection, report_month: str, run_id: str
    ) -> dict:
        raw_r, raw_u = con.execute(
            'SELECT COUNT(*), COALESCE(SUM("Trị giá USD"), 0.0) FROM raw.export_declarations WHERE report_month = ?',
            [report_month],
        ).fetchone()
        stg_r, stg_u = con.execute(
            "SELECT COUNT(*), COALESCE(SUM(reported_usd_value), 0.0) FROM staging.stg_export_lines WHERE report_month = ?",
            [report_month],
        ).fetchone()
        fct_r, fct_u = con.execute(
            "SELECT COUNT(*), COALESCE(SUM(reported_usd_value), 0.0) FROM mart.fact_export_line WHERE report_month = ?",
            [report_month],
        ).fetchone()
        mrt_r, mrt_u = con.execute(
            "SELECT COALESCE(SUM(line_count), 0), COALESCE(SUM(reported_usd_value), 0.0) FROM mart.mart_market_monthly WHERE report_month = ?",
            [report_month],
        ).fetchone()

        row_diff = max(abs(raw_r - stg_r), abs(raw_r - fct_r), abs(raw_r - mrt_r))
        usd_diff = max(abs(raw_u - stg_u), abs(raw_u - fct_u), abs(raw_u - mrt_u))
        status = "PASS" if (row_diff == 0 and usd_diff <= self.recon_tol) else "FAIL"

        con.execute(
            """
            INSERT INTO meta.reconciliation_log
            VALUES (?, CURRENT_TIMESTAMP, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                run_id,
                report_month,
                int(raw_r),
                int(stg_r),
                int(fct_r),
                int(mrt_r),
                float(raw_u),
                float(stg_u),
                float(fct_u),
                float(mrt_u),
                int(row_diff),
                float(usd_diff),
                status,
            ],
        )
        return {
            "report_month": report_month,
            "raw_rows": int(raw_r),
            "staging_rows": int(stg_r),
            "fact_rows": int(fct_r),
            "mart_rows": int(mrt_r),
            "raw_usd": round(float(raw_u), 2),
            "fact_usd": round(float(fct_u), 2),
            "mart_usd": round(float(mrt_u), 2),
            "row_diff": int(row_diff),
            "usd_diff": round(float(usd_diff), 6),
            "status": status,
        }

    def load_parquet_partition(
        self,
        parquet_path: Path,
        report_month: str,
        run_id: str | None = None,
        strict_dq: bool = True,
        con: duckdb.DuckDBPyConnection | None = None,
    ) -> dict:
        """Atomically load/reload a single report_month partition (Delete-Insert idempotent)."""
        self.validate_source_schema(parquet_path)
        file_hash = sha256_file(parquet_path)
        own_run = run_id is None
        run_id = run_id or str(uuid.uuid4())[:12]
        t0 = time.perf_counter()

        close_after = con is None
        con = con or self._connect()
        try:
            self.initialize_warehouse(con)
            if own_run:
                con.execute(
                    """
                    INSERT INTO meta.pipeline_runs (run_id, started_at, mode, target_months, status)
                    VALUES (?, CURRENT_TIMESTAMP, 'single_month', ?, 'RUNNING')
                    """,
                    [run_id, report_month],
                )

            cols_sql = ", ".join(f'"{c}"' for c in REQUIRED_RAW_COLUMNS)
            con.begin()
            try:
                # 1. Raw Delete-Insert for this month
                con.execute(
                    "DELETE FROM raw.export_declarations WHERE report_month = ?",
                    [report_month],
                )
                con.execute(
                    f"""
                    INSERT INTO raw.export_declarations ({cols_sql}, ingested_at)
                    SELECT {cols_sql}, CURRENT_TIMESTAMP
                    FROM read_parquet('{parquet_path.as_posix()}')
                    WHERE report_month = ?
                    """,
                    [report_month],
                )

                # 2. Staging transform
                self._execute_sql_file(
                    con,
                    "02_staging_transform.sql",
                    {"report_month": report_month, "anon_salt": self.anon_salt},
                )

                # 3. Incremental Dimensions upsert
                self._execute_sql_file(
                    con,
                    "03_mart_dimensions.sql",
                    {"report_month": report_month},
                )

                # 4. Fact & Mart views
                self._execute_sql_file(
                    con,
                    "04_mart_fact_and_views.sql",
                    {"report_month": report_month},
                )

                # 5. Automated DQ checks
                dq_results = self.run_dq_checks(con, report_month=report_month)
                failed_dq = [d for d in dq_results if d["status"] != "PASS"]
                if strict_dq and failed_dq:
                    raise DataQualityError(f"DQ check failed for {report_month}: {failed_dq}")

                # 6. Reconciliation
                recon = self._reconcile_month(con, report_month, run_id)
                if strict_dq and recon["status"] != "PASS":
                    raise DataQualityError(f"Reconciliation failed for {report_month}: {recon}")

                # 7. Upsert manifest
                con.execute(
                    """
                    INSERT INTO meta.file_manifest
                        (report_month, file_name, file_sha256, row_count, reported_usd_sum,
                         status, first_loaded_at, last_loaded_at, load_count)
                    VALUES (?, ?, ?, ?, ?, 'LOADED', CURRENT_TIMESTAMP, CURRENT_TIMESTAMP, 1)
                    ON CONFLICT (report_month) DO UPDATE SET
                        file_name        = excluded.file_name,
                        file_sha256      = excluded.file_sha256,
                        row_count        = excluded.row_count,
                        reported_usd_sum = excluded.reported_usd_sum,
                        status           = 'LOADED',
                        last_loaded_at   = excluded.last_loaded_at,
                        load_count       = file_manifest.load_count + 1
                    """,
                    [
                        report_month,
                        parquet_path.name,
                        file_hash,
                        recon["raw_rows"],
                        recon["raw_usd"],
                    ],
                )
                con.commit()
            except Exception as exc:
                con.rollback()
                if own_run:
                    dur = time.perf_counter() - t0
                    con.execute(
                        """
                        UPDATE meta.pipeline_runs
                        SET finished_at = CURRENT_TIMESTAMP, duration_sec = ?,
                            status = 'FAILED', error_message = ?
                        WHERE run_id = ?
                        """,
                        [round(dur, 4), str(exc)[:500], run_id],
                    )
                raise

            dur = time.perf_counter() - t0
            if own_run:
                con.execute(
                    """
                    UPDATE meta.pipeline_runs
                    SET finished_at = CURRENT_TIMESTAMP, duration_sec = ?,
                        status = 'SUCCESS', rows_loaded = ?
                    WHERE run_id = ?
                    """,
                    [round(dur, 4), recon["fact_rows"], run_id],
                )

            return {
                "run_id": run_id,
                "report_month": report_month,
                "duration_sec": round(dur, 4),
                "reconciliation": recon,
                "dq_checks": dq_results,
            }
        finally:
            if close_after:
                con.close()

    def run_months(
        self,
        months: Iterable[str] | None = None,
        monthly_dir: Path | None = None,
        mode: str = "full",
        strict_dq: bool = True,
    ) -> dict:
        """Load a list of monthly Parquet partitions sequentially with full run auditing."""
        target_months = list(months or self.cfg["project"]["scope_months"])
        src_dir = monthly_dir or (ROOT / self.cfg["paths"]["raw_monthly_dir"])
        run_id = str(uuid.uuid4())[:12]
        t0 = time.perf_counter()

        con = self._connect()
        try:
            self.initialize_warehouse(con)
            con.execute(
                """
                INSERT INTO meta.pipeline_runs (run_id, started_at, mode, target_months, status)
                VALUES (?, CURRENT_TIMESTAMP, ?, ?, 'RUNNING')
                """,
                [run_id, mode, ",".join(target_months)],
            )

            month_results = []
            total_rows = 0
            try:
                for ym in target_months:
                    pfile = src_dir / f"export_{ym.replace('-', '_')}.parquet"
                    res = self.load_parquet_partition(
                        parquet_path=pfile,
                        report_month=ym,
                        run_id=run_id,
                        strict_dq=strict_dq,
                        con=con,
                    )
                    month_results.append(res)
                    total_rows += res["reconciliation"]["fact_rows"]
            except Exception as exc:
                dur = time.perf_counter() - t0
                con.execute(
                    """
                    UPDATE meta.pipeline_runs
                    SET finished_at = CURRENT_TIMESTAMP, duration_sec = ?,
                        status = 'FAILED', rows_loaded = ?, error_message = ?
                    WHERE run_id = ?
                    """,
                    [round(dur, 4), total_rows, str(exc)[:500], run_id],
                )
                raise

            global_dq = self.run_dq_checks(con, report_month=None)
            dur = time.perf_counter() - t0
            con.execute(
                """
                UPDATE meta.pipeline_runs
                SET finished_at = CURRENT_TIMESTAMP, duration_sec = ?,
                    status = 'SUCCESS', rows_loaded = ?
                WHERE run_id = ?
                """,
                [round(dur, 4), total_rows, run_id],
            )
            return {
                "run_id": run_id,
                "mode": mode,
                "months_loaded": target_months,
                "total_rows_loaded": total_rows,
                "duration_sec": round(dur, 4),
                "month_results": month_results,
                "global_dq_checks": global_dq,
            }
        finally:
            con.close()

    def run_on_sample(self, sample_parquet: Path | None = None) -> dict:
        """Run complete pipeline on the Git-safe anonymized sample file."""
        sample_path = sample_parquet or (
            ROOT / self.cfg["paths"]["sample_dir"] / "export_sample_anon.parquet"
        )
        self.validate_source_schema(sample_path)
        probe = duckdb.connect()
        try:
            months = [
                r[0]
                for r in probe.execute(
                    f"SELECT DISTINCT report_month FROM read_parquet('{sample_path.as_posix()}') ORDER BY 1"
                ).fetchall()
            ]
        finally:
            probe.close()

        run_id = str(uuid.uuid4())[:12]
        t0 = time.perf_counter()
        con = self._connect()
        try:
            self.initialize_warehouse(con)
            con.execute(
                """
                INSERT INTO meta.pipeline_runs (run_id, started_at, mode, target_months, status)
                VALUES (?, CURRENT_TIMESTAMP, 'sample', ?, 'RUNNING')
                """,
                [run_id, ",".join(months)],
            )
            month_results = []
            total_rows = 0
            for ym in months:
                res = self.load_parquet_partition(
                    parquet_path=sample_path,
                    report_month=ym,
                    run_id=run_id,
                    strict_dq=True,
                    con=con,
                )
                month_results.append(res)
                total_rows += res["reconciliation"]["fact_rows"]

            global_dq = self.run_dq_checks(con, report_month=None)
            dur = time.perf_counter() - t0
            con.execute(
                """
                UPDATE meta.pipeline_runs
                SET finished_at = CURRENT_TIMESTAMP, duration_sec = ?,
                    status = 'SUCCESS', rows_loaded = ?
                WHERE run_id = ?
                """,
                [round(dur, 4), total_rows, run_id],
            )
            return {
                "run_id": run_id,
                "mode": "sample",
                "months_loaded": months,
                "total_rows_loaded": total_rows,
                "duration_sec": round(dur, 4),
                "month_results": month_results,
                "global_dq_checks": global_dq,
            }
        finally:
            con.close()

    def export_mart_for_powerbi(self, out_dir: Path | None = None) -> dict[str, int]:
        """Export Star Schema tables & analytical Mart views to Parquet (and summary CSVs) for Power BI."""
        target_dir = out_dir or (ROOT / self.cfg["paths"]["mart_export_dir"])
        target_dir.mkdir(parents=True, exist_ok=True)
        objects = [
            "dim_date",
            "dim_customer",
            "dim_exporter",
            "dim_market",
            "dim_product",
            "fact_export_line",
            "mart_market_monthly",
            "mart_customer_summary",
            "vw_case_study_usa_juice",
        ]
        counts: dict[str, int] = {}
        con = self._connect()
        try:
            for obj in objects:
                pq_path = target_dir / f"{obj}.parquet"
                con.execute(
                    f"COPY (SELECT * FROM mart.{obj}) TO '{pq_path.as_posix()}' (FORMAT PARQUET)"
                )
                cnt = con.execute(f"SELECT COUNT(*) FROM mart.{obj}").fetchone()[0]
                counts[obj] = int(cnt)
            # Also export lightweight CSVs for aggregated marts & dims for quick inspection
            for csv_obj in ["mart_market_monthly", "mart_customer_summary", "vw_case_study_usa_juice"]:
                csv_path = target_dir / f"{csv_obj}.csv"
                con.execute(
                    f"COPY (SELECT * FROM mart.{csv_obj}) TO '{csv_path.as_posix()}' (HEADER, DELIMITER ',')"
                )
        finally:
            con.close()
        return counts

    def export_kpi_reports(self, reports_dir: Path | None = None) -> dict:
        """Compute KPI-01..KPI-05, Case Study USA HS2009, and Warehouse Stats into reports/."""
        out_dir = reports_dir or (ROOT / self.cfg["paths"]["reports_dir"])
        out_dir.mkdir(parents=True, exist_ok=True)
        con = self._connect()
        try:
            # 1. Table row counts
            table_counts = {}
            for tbl in [
                "raw.export_declarations",
                "staging.stg_export_lines",
                "mart.dim_date",
                "mart.dim_customer",
                "mart.dim_exporter",
                "mart.dim_market",
                "mart.dim_product",
                "mart.fact_export_line",
                "mart.mart_market_monthly",
                "mart.mart_customer_summary",
            ]:
                table_counts[tbl] = int(con.execute(f"SELECT COUNT(*) FROM {tbl}").fetchone()[0])

            # 2. KPI-01 & KPI-02 Monthly trend
            kpi_monthly = con.execute(
                """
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
                    CAST(line_count AS BIGINT) AS line_count,
                    ROUND(reported_usd, 2) AS reported_usd,
                    ROUND(clean_usd, 2) AS clean_usd,
                    ROUND(anomaly_usd, 2) AS anomaly_usd,
                    ROUND((reported_usd - LAG(reported_usd) OVER (ORDER BY report_month))
                          / NULLIF(LAG(reported_usd) OVER (ORDER BY report_month), 0) * 100.0, 2) AS mom_reported_pct,
                    ROUND((clean_usd - LAG(clean_usd) OVER (ORDER BY report_month))
                          / NULLIF(LAG(clean_usd) OVER (ORDER BY report_month), 0) * 100.0, 2) AS mom_clean_pct
                FROM monthly
                ORDER BY report_month
                """
            ).fetchdf()

            # 3. KPI-03a Top 15 International Markets
            kpi_markets = con.execute(
                """
                WITH intl AS (
                    SELECT market_name_std, region_group,
                           SUM(clean_usd_value) AS clean_usd,
                           SUM(line_count) AS line_count
                    FROM mart.mart_market_monthly
                    WHERE market_scope = 'INTERNATIONAL' AND is_analytical_valid = TRUE
                    GROUP BY 1, 2
                ),
                tot AS (SELECT SUM(clean_usd) AS grand_usd FROM intl)
                SELECT i.market_name_std, i.region_group, CAST(i.line_count AS BIGINT) AS line_count,
                       ROUND(i.clean_usd, 2) AS clean_usd,
                       ROUND(i.clean_usd / t.grand_usd * 100.0, 2) AS share_pct
                FROM intl i CROSS JOIN tot t
                ORDER BY i.clean_usd DESC
                LIMIT 15
                """
            ).fetchdf()

            # 4. KPI-03b HS4 product mix
            kpi_hs4 = con.execute(
                """
                WITH hs4 AS (
                    SELECT hs_code_4, hs4_group_name_vi,
                           SUM(line_count) AS line_count,
                           SUM(reported_usd_value) AS reported_usd,
                           SUM(clean_usd_value) AS clean_usd
                    FROM mart.mart_market_monthly
                    GROUP BY 1, 2
                ),
                tot AS (SELECT SUM(clean_usd) AS grand_clean FROM hs4)
                SELECT h.hs_code_4, h.hs4_group_name_vi, CAST(h.line_count AS BIGINT) AS line_count,
                       ROUND(h.reported_usd, 2) AS reported_usd,
                       ROUND(h.clean_usd, 2) AS clean_usd,
                       ROUND(h.clean_usd / t.grand_clean * 100.0, 2) AS clean_share_pct
                FROM hs4 h CROSS JOIN tot t
                ORDER BY h.clean_usd DESC
                """
            ).fetchdf()

            # 5. KPI-04 HHI
            hhi_row = con.execute(
                """
                WITH mkt AS (
                    SELECT market_name_std, SUM(clean_usd_value) AS market_usd
                    FROM mart.mart_market_monthly
                    WHERE market_scope = 'INTERNATIONAL' AND is_analytical_valid = TRUE
                    GROUP BY market_name_std
                ),
                shares AS (
                    SELECT market_name_std, market_usd,
                           market_usd / SUM(market_usd) OVER () * 100.0 AS share_pct
                    FROM mkt
                ),
                ranked AS (
                    SELECT *, ROW_NUMBER() OVER (ORDER BY market_usd DESC) AS rnk FROM shares
                )
                SELECT COUNT(*), ROUND(SUM(market_usd), 2),
                       ROUND(SUM(POWER(share_pct, 2)), 2),
                       ROUND(SUM(CASE WHEN rnk <= 5 THEN share_pct ELSE 0 END), 2),
                       ROUND(SUM(CASE WHEN rnk <= 10 THEN share_pct ELSE 0 END), 2)
                FROM ranked
                """
            ).fetchone()
            kpi_hhi = {
                "active_international_markets": int(hhi_row[0]),
                "total_international_clean_usd": float(hhi_row[1]),
                "hhi_index": float(hhi_row[2]),
                "cr5_top5_share_pct": float(hhi_row[3]),
                "cr10_top10_share_pct": float(hhi_row[4]),
            }

            # 6. KPI-05 Top 15 Identified B2B Customers
            kpi_customers = con.execute(
                """
                SELECT customer_display_name, raw_variant_count,
                       declaration_count_clean, line_count_clean,
                       ROUND(clean_usd_value, 2) AS clean_usd_value,
                       ROUND(avg_clean_usd_per_decl, 2) AS avg_usd_per_decl,
                       distinct_markets_clean, active_months_clean
                FROM mart.mart_customer_summary
                WHERE is_identifiable = TRUE
                ORDER BY clean_usd_value DESC
                LIMIT 15
                """
            ).fetchdf()

            # 7. Customer segmentation summary (Identified vs Non-Identifiable)
            cust_seg = con.execute(
                """
                SELECT customer_type, is_identifiable,
                       COUNT(*) AS customer_entities,
                       SUM(line_count_all) AS lines_all,
                       ROUND(SUM(reported_usd_all), 2) AS reported_usd,
                       ROUND(SUM(clean_usd_value), 2) AS clean_usd
                FROM mart.mart_customer_summary
                GROUP BY 1, 2
                ORDER BY clean_usd DESC
                """
            ).fetchdf()

            # 8. Case Study: USA + HS 2009 Juice
            cs_overview = con.execute(
                """
                SELECT COUNT(*) AS lines,
                       COUNT(DISTINCT declaration_no) AS declarations,
                       COUNT(DISTINCT CASE WHEN is_identifiable THEN customer_sk END) AS identified_importers,
                       ROUND(SUM(reported_usd_value), 2) AS reported_usd,
                       ROUND(SUM(CASE WHEN is_analytical_valid THEN reported_usd_value ELSE 0 END), 2) AS clean_usd
                FROM mart.vw_case_study_usa_juice
                """
            ).fetchone()
            cs_top_buyers = con.execute(
                """
                SELECT customer_display_name,
                       COUNT(DISTINCT declaration_no) AS declarations,
                       COUNT(*) AS lines,
                       ROUND(SUM(reported_usd_value), 2) AS clean_usd
                FROM mart.vw_case_study_usa_juice
                WHERE is_identifiable = TRUE AND is_analytical_valid = TRUE
                GROUP BY 1
                ORDER BY clean_usd DESC
                LIMIT 15
                """
            ).fetchdf()
            cs_hs8 = con.execute(
                """
                SELECT hs_code_8,
                       COUNT(*) AS lines,
                       ROUND(SUM(reported_usd_value), 2) AS clean_usd
                FROM mart.vw_case_study_usa_juice
                WHERE is_analytical_valid = TRUE
                GROUP BY 1
                ORDER BY clean_usd DESC
                LIMIT 10
                """
            ).fetchdf()

            # 9. Latest reconciliation per month
            recon_df = con.execute(
                """
                SELECT report_month, raw_rows, staging_rows, fact_rows, mart_rows,
                       ROUND(raw_usd, 2) AS raw_usd, ROUND(mart_usd, 2) AS mart_usd,
                       row_diff, ROUND(usd_diff, 6) AS usd_diff, reconcile_status
                FROM (
                    SELECT *, ROW_NUMBER() OVER (PARTITION BY report_month ORDER BY checked_at DESC) AS rn
                    FROM meta.reconciliation_log
                )
                WHERE rn = 1
                ORDER BY report_month
                """
            ).fetchdf()

            payload = {
                "generated_at_utc": datetime.now(timezone.utc).isoformat(),
                "table_counts": table_counts,
                "kpi_hhi": kpi_hhi,
                "kpi_monthly": kpi_monthly.to_dict(orient="records"),
                "kpi_top15_markets": kpi_markets.to_dict(orient="records"),
                "kpi_hs4_mix": kpi_hs4.to_dict(orient="records"),
                "kpi_top15_customers": kpi_customers.to_dict(orient="records"),
                "customer_segmentation": cust_seg.to_dict(orient="records"),
                "case_study_usa_hs2009": {
                    "lines": int(cs_overview[0]),
                    "declarations": int(cs_overview[1]),
                    "identified_importers": int(cs_overview[2]),
                    "reported_usd": float(cs_overview[3]),
                    "clean_usd": float(cs_overview[4]),
                    "top15_buyers": cs_top_buyers.to_dict(orient="records"),
                    "top10_hs8": cs_hs8.to_dict(orient="records"),
                },
                "reconciliation_latest": recon_df.to_dict(orient="records"),
            }
        finally:
            con.close()

        (out_dir / "kpi_summary.json").write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        # Render thesis-ready Markdown report
        def df_to_md(df: pd.DataFrame) -> str:
            cols = list(df.columns)
            header = "| " + " | ".join(cols) + " |"
            sep = "| " + " | ".join(["---"] * len(cols)) + " |"
            body = []
            for _, r in df.iterrows():
                vals = []
                for v in r.values:
                    if pd.isna(v):
                        vals.append("—")
                    elif isinstance(v, float):
                        vals.append(f"{v:,.2f}")
                    elif isinstance(v, int):
                        vals.append(f"{v:,}")
                    else:
                        vals.append(str(v))
                body.append("| " + " | ".join(vals) + " |")
            return "\n".join([header, sep] + body)

        md = [
            "# Báo Cáo Tổng Hợp Chỉ Số Data Mart (KPI-01 đến KPI-05 & Đối Soát)",
            "",
            f"- **Thời điểm tạo (UTC):** `{payload['generated_at_utc']}`",
            f"- **Số dòng `fact_export_line`:** `{table_counts['mart.fact_export_line']:,}` | "
            f"`dim_customer`: `{table_counts['mart.dim_customer']:,}` | "
            f"`dim_exporter`: `{table_counts['mart.dim_exporter']:,}` | "
            f"`dim_market`: `{table_counts['mart.dim_market']:,}` | "
            f"`dim_product`: `{table_counts['mart.dim_product']:,}` | "
            f"`dim_date`: `{table_counts['mart.dim_date']:,}`",
            "",
            "## 1. Kết quả đối soát 3 tầng (Raw = Staging = Fact = Mart)",
            "",
            df_to_md(recon_df),
            "",
            "## 2. KPI-01 & KPI-02: Kim ngạch và tăng trưởng tháng (Reported vs Clean Analytical)",
            "",
            df_to_md(kpi_monthly),
            "",
            "## 3. KPI-04: Chỉ số tập trung thị trường quốc tế (HHI)",
            "",
            f"- **Số thị trường quốc tế hoạt động:** `{kpi_hhi['active_international_markets']}`",
            f"- **Tổng kim ngạch quốc tế (Clean Analytical):** `USD {kpi_hhi['total_international_clean_usd']:,.2f}`",
            f"- **Chỉ số HHI (thang 0–10.000):** `{kpi_hhi['hhi_index']:,.2f}` *(ngưỡng DOJ/FTC: < 1.500 là thị trường phân tán / không tập trung cao)*",
            f"- **Tỷ trọng Top 5 thị trường (CR5):** `{kpi_hhi['cr5_top5_share_pct']:.2f}%` | **Top 10 (CR10):** `{kpi_hhi['cr10_top10_share_pct']:.2f}%`",
            "",
            "## 4. KPI-03a: Top 15 Thị trường nhập khẩu quốc tế (Clean Analytical)",
            "",
            df_to_md(kpi_markets),
            "",
            "## 5. KPI-03b: Cơ cấu sản phẩm theo nhóm HS 4 chữ số",
            "",
            df_to_md(kpi_hs4),
            "",
            "## 6. Phân loại khách hàng (Định danh vs Phi định danh)",
            "",
            df_to_md(cust_seg),
            "",
            "## 7. KPI-05: Top 15 Nhà nhập khẩu B2B định danh (Sau Entity Resolution, Clean Analytical)",
            "",
            df_to_md(kpi_customers),
            "",
            "## 8. Case Study: Doanh nghiệp OEM Nước ép trái cây (HS 2009) vào Hoa Kỳ",
            "",
            f"- **Quy mô lát cắt:** `{cs_overview[0]:,}` dòng hàng | `{cs_overview[1]:,}` tờ khai | `{cs_overview[2]:,}` nhà nhập khẩu B2B định danh",
            f"- **Kim ngạch khai báo:** `USD {cs_overview[3]:,.2f}` | **Kim ngạch Clean Analytical:** `USD {cs_overview[4]:,.2f}`",
            "",
            "### 8.1. Top 10 mã HS 8 chữ số nhóm 2009 xuất sang Hoa Kỳ",
            "",
            df_to_md(cs_hs8),
            "",
            "### 8.2. Top 15 Nhà nhập khẩu nước ép (HS 2009) tại Hoa Kỳ",
            "",
            df_to_md(cs_top_buyers),
            "",
        ]
        (out_dir / "kpi_summary.md").write_text("\n".join(md), encoding="utf-8")
        return payload
