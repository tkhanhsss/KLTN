"""Automated Data Quality (DQ-01..DQ-04), Reconciliation (REC-01),
Idempotency (ETL-01), and Clean Sample Reproducibility tests.

Run with:
    pytest -v
"""

from __future__ import annotations

from pathlib import Path

import duckdb
import pytest

from src.etl_pipeline import ROOT, ExportDataMartPipeline


@pytest.fixture(scope="module")
def sample_warehouse(tmp_path_factory: pytest.TempPathFactory) -> tuple[ExportDataMartPipeline, Path]:
    """Build a fresh warehouse strictly from the Git-safe anonymized sample."""
    db_path = tmp_path_factory.mktemp("sample_dw") / "sample_test.duckdb"
    pipe = ExportDataMartPipeline(db_path=db_path)
    pipe.run_on_sample()
    return pipe, db_path


@pytest.fixture(scope="module")
def full_warehouse_path() -> Path | None:
    """Return full 7-month warehouse path if present locally (skipped on clean CI without raw data)."""
    db_path = ROOT / "warehouse" / "kltn_export.duckdb"
    if not db_path.exists():
        return None
    return db_path


def _assert_all_dq_pass(db_path: Path) -> None:
    pipe = ExportDataMartPipeline(db_path=db_path)
    con = duckdb.connect(str(db_path), read_only=True)
    try:
        checks = pipe.run_dq_checks(con, report_month=None)
    finally:
        con.close()
    failed = [c for c in checks if c["status"] != "PASS"]
    assert not failed, f"DQ checks failed: {failed}"


def _assert_reconciliation_exact(db_path: Path) -> None:
    con = duckdb.connect(str(db_path), read_only=True)
    try:
        raw_r, raw_u = con.execute(
            'SELECT COUNT(*), SUM("Trị giá USD") FROM raw.export_declarations'
        ).fetchone()
        stg_r, stg_u = con.execute(
            "SELECT COUNT(*), SUM(reported_usd_value) FROM staging.stg_export_lines"
        ).fetchone()
        fct_r, fct_u = con.execute(
            "SELECT COUNT(*), SUM(reported_usd_value) FROM mart.fact_export_line"
        ).fetchone()
        mm_r, mm_u = con.execute(
            "SELECT SUM(line_count), SUM(reported_usd_value) FROM mart.mart_market_monthly"
        ).fetchone()
        cs_r, cs_u = con.execute(
            "SELECT SUM(line_count_all), SUM(reported_usd_all) FROM mart.mart_customer_summary"
        ).fetchone()
    finally:
        con.close()

    assert raw_r > 0
    assert raw_r == stg_r == fct_r == mm_r == cs_r
    assert abs(raw_u - stg_u) < 0.01
    assert abs(raw_u - fct_u) < 0.01
    assert abs(raw_u - mm_u) < 0.01
    assert abs(raw_u - cs_u) < 0.01


def test_sample_dq_01_to_04(sample_warehouse: tuple[ExportDataMartPipeline, Path]) -> None:
    _, db_path = sample_warehouse
    _assert_all_dq_pass(db_path)


def test_sample_rec_01_source_to_target(sample_warehouse: tuple[ExportDataMartPipeline, Path]) -> None:
    _, db_path = sample_warehouse
    _assert_reconciliation_exact(db_path)


def test_sample_etl_01_idempotency(sample_warehouse: tuple[ExportDataMartPipeline, Path]) -> None:
    """ETL-01: Re-running the entire pipeline on already-loaded months produces 0 duplicates."""
    pipe, db_path = sample_warehouse
    con = duckdb.connect(str(db_path), read_only=True)
    before = {
        "fact_rows": con.execute("SELECT COUNT(*) FROM mart.fact_export_line").fetchone()[0],
        "fact_usd": con.execute("SELECT SUM(reported_usd_value) FROM mart.fact_export_line").fetchone()[0],
        "dim_cust": con.execute("SELECT COUNT(*) FROM mart.dim_customer").fetchone()[0],
        "dim_exp": con.execute("SELECT COUNT(*) FROM mart.dim_exporter").fetchone()[0],
        "dim_mkt": con.execute("SELECT COUNT(*) FROM mart.dim_market").fetchone()[0],
        "dim_prod": con.execute("SELECT COUNT(*) FROM mart.dim_product").fetchone()[0],
    }
    con.close()

    # Re-run full sample pipeline a 2nd time
    pipe.run_on_sample()

    con = duckdb.connect(str(db_path), read_only=True)
    after = {
        "fact_rows": con.execute("SELECT COUNT(*) FROM mart.fact_export_line").fetchone()[0],
        "fact_usd": con.execute("SELECT SUM(reported_usd_value) FROM mart.fact_export_line").fetchone()[0],
        "dim_cust": con.execute("SELECT COUNT(*) FROM mart.dim_customer").fetchone()[0],
        "dim_exp": con.execute("SELECT COUNT(*) FROM mart.dim_exporter").fetchone()[0],
        "dim_mkt": con.execute("SELECT COUNT(*) FROM mart.dim_market").fetchone()[0],
        "dim_prod": con.execute("SELECT COUNT(*) FROM mart.dim_product").fetchone()[0],
        "min_load_cnt": con.execute("SELECT MIN(load_count) FROM meta.file_manifest").fetchone()[0],
    }
    con.close()

    assert after["fact_rows"] == before["fact_rows"]
    assert abs(after["fact_usd"] - before["fact_usd"]) < 1e-6
    assert after["dim_cust"] == before["dim_cust"]
    assert after["dim_exp"] == before["dim_exp"]
    assert after["dim_mkt"] == before["dim_mkt"]
    assert after["dim_prod"] == before["dim_prod"]
    assert after["min_load_cnt"] >= 2


def test_uom_barrel_never_converted_to_weight(
    sample_warehouse: tuple[ExportDataMartPipeline, Path],
) -> None:
    """DQ-03c: Mislabeled 'Thể tích (barrel)' carton rows must NEVER be converted to std_weight_kg."""
    _, db_path = sample_warehouse
    con = duckdb.connect(str(db_path), read_only=True)
    try:
        bad = con.execute(
            """
            SELECT COUNT(*) FROM mart.fact_export_line
            WHERE raw_uom = 'Thể tích (barrel)'
              AND (std_weight_kg IS NOT NULL OR is_weight_convertible = TRUE)
            """
        ).fetchone()[0]
    finally:
        con.close()
    assert bad == 0


def test_full_warehouse_dq_and_reconciliation(full_warehouse_path: Path | None) -> None:
    """Validate full 7-month production warehouse (101,977 rows) when available locally."""
    if full_warehouse_path is None:
        pytest.skip("Full local warehouse not built (clean environment uses anonymized sample).")

    _assert_all_dq_pass(full_warehouse_path)
    _assert_reconciliation_exact(full_warehouse_path)

    con = duckdb.connect(str(full_warehouse_path), read_only=True)
    try:
        months = con.execute(
            "SELECT COUNT(DISTINCT report_month) FROM mart.fact_export_line"
        ).fetchone()[0]
        total_rows = con.execute("SELECT COUNT(*) FROM mart.fact_export_line").fetchone()[0]
        total_usd = con.execute(
            "SELECT SUM(reported_usd_value) FROM mart.fact_export_line"
        ).fetchone()[0]
        unmapped_mkts = con.execute(
            "SELECT COUNT(*) FROM mart.dim_market WHERE region_group = 'Other / Unmapped'"
        ).fetchone()[0]
        retail_false_pos = con.execute(
            """
            SELECT COUNT(*) FROM mart.dim_customer
            WHERE customer_display_name LIKE '%MITSUI%RETAIL%'
              AND is_identifiable = FALSE
            """
        ).fetchone()[0]
    finally:
        con.close()

    assert months == 7
    assert total_rows == 101_977
    assert abs(total_usd - 1_368_588_531.19) < 0.05
    assert unmapped_mkts == 0, "All 169 destination countries must map cleanly to a region_group"
    assert retail_false_pos == 0, "Real B2B firms with 'RETAIL' in name must not be falsely filtered"
