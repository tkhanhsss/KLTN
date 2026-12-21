"""Fault Injection Test Suite (FT-01 through FT-06).

Proves the ETL pipeline & QA rules detect labeled injected faults with 100% recall
and protect the Data Mart atomically against corrupted loads.
"""

from __future__ import annotations

from pathlib import Path

import duckdb
import pandas as pd
import pytest

from src.etl_pipeline import (
    ROOT,
    DataQualityError,
    ExportDataMartPipeline,
    SchemaValidationError,
)


def _load_sample_month_df(month: str = "2026-02") -> pd.DataFrame:
    sample_path = ROOT / "data" / "sample" / "export_sample_anon.parquet"
    df = pd.read_parquet(sample_path)
    return df[df["report_month"] == month].copy().reset_index(drop=True)


def test_ft01_missing_required_column_fail_fast(tmp_path: Path) -> None:
    """FT-01: Missing required column ('HS code') triggers fail-fast & preserves existing Mart."""
    db_path = tmp_path / "ft01.duckdb"
    pipe = ExportDataMartPipeline(db_path=db_path)

    # First load a valid month cleanly
    good_df = _load_sample_month_df("2026-02")
    good_pq = tmp_path / "good_2026_02.parquet"
    good_df.to_parquet(good_pq, index=False)
    pipe.load_parquet_partition(good_pq, report_month="2026-02")

    # Now attempt to load a broken month missing 'HS code'
    bad_df = _load_sample_month_df("2026-03").drop(columns=["HS code"])
    bad_pq = tmp_path / "bad_2026_03.parquet"
    bad_df.to_parquet(bad_pq, index=False)

    with pytest.raises(SchemaValidationError, match="HS code"):
        pipe.load_parquet_partition(bad_pq, report_month="2026-03")

    # Verify previously loaded valid month is completely intact
    con = duckdb.connect(str(db_path), read_only=True)
    cnt = con.execute("SELECT COUNT(*) FROM mart.fact_export_line").fetchone()[0]
    con.close()
    assert cnt == len(good_df)


def test_ft02_non_chapter20_hs_code_detected(tmp_path: Path) -> None:
    """FT-02: Inject 5 rows with HS code outside Chapter 20 ('08013200') -> DQ-01b catches 5/5."""
    db_path = tmp_path / "ft02.duckdb"
    pipe = ExportDataMartPipeline(db_path=db_path)

    df = _load_sample_month_df("2026-02")
    df.loc[:4, "HS code"] = "08013200"  # 5 invalid rows (Chapter 08)
    bad_pq = tmp_path / "ft02_bad_hs.parquet"
    df.to_parquet(bad_pq, index=False)

    # Strict mode must reject & roll back cleanly
    with pytest.raises(DataQualityError, match="DQ-01b"):
        pipe.load_parquet_partition(bad_pq, report_month="2026-02", strict_dq=True)

    # Non-strict audit mode confirms exact violation count == 5
    res = pipe.load_parquet_partition(bad_pq, report_month="2026-02", strict_dq=False)
    dq01b = next(c for c in res["dq_checks"] if c["test_id"] == "DQ-01b")
    assert dq01b["status"] == "FAIL"
    assert dq01b["violations"] == 5


def test_ft03_non_positive_or_null_usd_detected(tmp_path: Path) -> None:
    """FT-03: Inject 5 rows with negative/zero/NULL Trị giá USD -> DQ-03a catches 5/5."""
    db_path = tmp_path / "ft03.duckdb"
    pipe = ExportDataMartPipeline(db_path=db_path)

    df = _load_sample_month_df("2026-02")
    df.loc[0, "Trị giá USD"] = -500.0
    df.loc[1, "Trị giá USD"] = -1.0
    df.loc[2, "Trị giá USD"] = 0.0
    df.loc[3, "Trị giá USD"] = 0.0
    df.loc[4, "Trị giá USD"] = float("nan")
    bad_pq = tmp_path / "ft03_bad_usd.parquet"
    df.to_parquet(bad_pq, index=False)

    # Should fail during strict load (either NOT NULL constraint or DQ-03a)
    with pytest.raises((DataQualityError, duckdb.ConstraintException)):
        pipe.load_parquet_partition(bad_pq, report_month="2026-02", strict_dq=True)

    # Verify negative/zero subset directly via DQ-03a
    df_neg = _load_sample_month_df("2026-02")
    df_neg.loc[:4, "Trị giá USD"] = [-500.0, -10.0, 0.0, 0.0, -0.5]
    bad_neg_pq = tmp_path / "ft03_neg_usd.parquet"
    df_neg.to_parquet(bad_neg_pq, index=False)
    res = pipe.load_parquet_partition(bad_neg_pq, report_month="2026-02", strict_dq=False)
    dq03a = next(c for c in res["dq_checks"] if c["test_id"] == "DQ-03a")
    assert dq03a["status"] == "FAIL"
    assert dq03a["violations"] == 5


def test_ft04_duplicate_month_replay_idempotent(tmp_path: Path) -> None:
    """FT-04: Replaying identical month file twice keeps exact row/USD counts & increments manifest load_count."""
    db_path = tmp_path / "ft04.duckdb"
    pipe = ExportDataMartPipeline(db_path=db_path)

    df = _load_sample_month_df("2026-05")
    pq = tmp_path / "m05.parquet"
    df.to_parquet(pq, index=False)

    res1 = pipe.load_parquet_partition(pq, report_month="2026-05")
    res2 = pipe.load_parquet_partition(pq, report_month="2026-05")

    assert res1["reconciliation"]["fact_rows"] == res2["reconciliation"]["fact_rows"] == len(df)
    assert abs(res1["reconciliation"]["fact_usd"] - res2["reconciliation"]["fact_usd"]) < 1e-6

    con = duckdb.connect(str(db_path), read_only=True)
    load_cnt = con.execute(
        "SELECT load_count FROM meta.file_manifest WHERE report_month = '2026-05'"
    ).fetchone()[0]
    con.close()
    assert load_cnt == 2


def test_ft05_join_fanout_mutation_caught_by_reconciliation(tmp_path: Path) -> None:
    """FT-05: Simulate a bad many-to-many JOIN mutation duplicating revenue -> reconciliation catches inflation."""
    db_path = tmp_path / "ft05.duckdb"
    pipe = ExportDataMartPipeline(db_path=db_path)

    df = _load_sample_month_df("2026-02")
    pq = tmp_path / "m02.parquet"
    df.to_parquet(pq, index=False)
    pipe.load_parquet_partition(pq, report_month="2026-02")

    con = duckdb.connect(str(db_path))
    try:
        # Simulate a buggy mart query that fans out rows (2x duplication on 1 product)
        con.execute(
            """
            INSERT INTO mart.mart_market_monthly
            SELECT * FROM mart.mart_market_monthly LIMIT 1
            """
        )
        recon = pipe._reconcile_month(con, "2026-02", run_id="ft05_mutation")
    finally:
        con.close()

    assert recon["status"] == "FAIL"
    assert recon["row_diff"] > 0
    assert recon["usd_diff"] > 0.01


def test_ft06_mst_leading_zero_pad_and_importer_entity_resolution(tmp_path: Path) -> None:
    """FT-06: Inject 9-digit truncated MST and 3 spelling variants of STAR SNACKS -> properly normalized & merged."""
    db_path = tmp_path / "ft06.duckdb"
    pipe = ExportDataMartPipeline(db_path=db_path)

    df = _load_sample_month_df("2026-02").head(3).copy()
    # Same synthetic exporter: row 0 has 9-digit truncated MST, rows 1-2 have full 10-digit MST
    df.loc[0, "MST Cty xuất khẩu"] = "999000123"
    df.loc[1, "MST Cty xuất khẩu"] = "0999000123"
    df.loc[2, "MST Cty xuất khẩu"] = "0999000123"
    # Same importer written 3 different ways
    df.loc[0, "Tên Cty nhập khẩu"] = "STAR SNACKS CO.,LLC"
    df.loc[1, "Tên Cty nhập khẩu"] = "STAR SNACKS CO LLC"
    df.loc[2, "Tên Cty nhập khẩu"] = "STAR SNACKS CO., LLC"

    pq = tmp_path / "ft06_entity.parquet"
    df.to_parquet(pq, index=False)
    pipe.load_parquet_partition(pq, report_month="2026-02")

    con = duckdb.connect(str(db_path), read_only=True)
    try:
        exp_distinct = con.execute(
            "SELECT COUNT(DISTINCT exporter_sk) FROM mart.fact_export_line"
        ).fetchone()[0]
        padded_rows = con.execute(
            "SELECT COUNT(*) FROM mart.fact_export_line WHERE dq_mst_padded_flag = TRUE"
        ).fetchone()[0]
        cust_distinct = con.execute(
            "SELECT COUNT(DISTINCT customer_sk) FROM mart.fact_export_line"
        ).fetchone()[0]
        cust_info = con.execute(
            """
            SELECT customer_display_name, raw_variant_count, is_identifiable
            FROM mart.dim_customer WHERE customer_sk > 0
            """
        ).fetchone()
    finally:
        con.close()

    assert exp_distinct == 1, "9-digit truncated MST and 10-digit MST must resolve to 1 exporter_sk"
    assert padded_rows == 1, "Exactly 1 row should be flagged as dq_mst_padded_flag"
    assert cust_distinct == 1, "All 3 STAR SNACKS spelling variants must merge into 1 customer_sk"
    assert cust_info == ("STAR SNACKS CO. LLC", 3, True)
