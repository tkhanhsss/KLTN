"""Performance & Scalability Benchmark Suite (BM-01 & BM-02).

- BM-01 (Scaling): Measures pipeline runtime, throughput (rows/sec), DuckDB file size,
  and peak memory across 1 month (T2), 3 months (T2-T4), and 7 months (T2-T8).
- BM-02 (Query Latency): Measures median & p95 latency (10 iterations) for all 5 KPI
  queries comparing:
    (A) Flat table `raw.export_declarations` (with on-the-fly cleaning)
    (B) Star Schema (`mart.fact_export_line` + `mart.dim_*`)
    (C) Pre-aggregated Mart (`mart.mart_market_monthly` / `mart.mart_customer_summary`)

Outputs deterministic artifacts to `reports/benchmark_results.json` and `reports/benchmark_results.md`.
"""

from __future__ import annotations

import json
import statistics
import tempfile
import time
import tracemalloc
from datetime import datetime, timezone
from pathlib import Path

import duckdb

from src.etl_pipeline import ROOT, ExportDataMartPipeline


def run_scaling_benchmark() -> list[dict]:
    """BM-01: Incremental scaling across 1, 3, and 7 months in fresh isolated DBs."""
    scenarios = [
        ("1_month (T2)", ["2026-02"]),
        ("3_months (T2-T4)", ["2026-02", "2026-03", "2026-04"]),
        ("7_months (T2-T8)", ["2026-02", "2026-03", "2026-04", "2026-05", "2026-06", "2026-07", "2026-08"]),
    ]
    results = []
    with tempfile.TemporaryDirectory(prefix="kltn_bench_") as tmpdir:
        for label, months in scenarios:
            db_path = Path(tmpdir) / f"{label.split()[0]}.duckdb"
            pipe = ExportDataMartPipeline(db_path=db_path)

            tracemalloc.start()
            t0 = time.perf_counter()
            run_res = pipe.run_months(months=months, mode=f"bench_{len(months)}m")
            elapsed = time.perf_counter() - t0
            _, peak_bytes = tracemalloc.get_traced_memory()
            tracemalloc.stop()

            db_size_mb = db_path.stat().st_size / (1024 * 1024)
            rows = run_res["total_rows_loaded"]
            results.append({
                "scenario": label,
                "months_count": len(months),
                "rows_loaded": rows,
                "duration_sec": round(elapsed, 3),
                "throughput_rows_per_sec": round(rows / elapsed, 1),
                "duckdb_size_mb": round(db_size_mb, 2),
                "peak_python_mem_mb": round(peak_bytes / (1024 * 1024), 2),
            })
            print(
                f"[BM-01] {label:18s}: {rows:>7,} rows | {elapsed:>6.3f}s | "
                f"{rows/elapsed:>8,.1f} rows/s | DB={db_size_mb:>5.2f} MB | "
                f"PeakPyMem={peak_bytes/(1024*1024):>5.2f} MB"
            )
    return results


def _time_query(con: duckdb.DuckDBPyConnection, sql: str, iterations: int = 10) -> dict:
    # 1 warm-up run
    con.execute(sql).fetchall()
    samples_ms = []
    for _ in range(iterations):
        t0 = time.perf_counter()
        rows = con.execute(sql).fetchall()
        samples_ms.append((time.perf_counter() - t0) * 1000.0)
    samples_ms.sort()
    p95_idx = min(len(samples_ms) - 1, int(0.95 * len(samples_ms)))
    return {
        "median_ms": round(statistics.median(samples_ms), 2),
        "p95_ms": round(samples_ms[p95_idx], 2),
        "min_ms": round(samples_ms[0], 2),
        "result_rows": len(rows),
    }


def run_query_latency_benchmark(db_path: Path, iterations: int = 10) -> list[dict]:
    """BM-02: Compare KPI-01..KPI-05 latency on Flat Raw vs Star Schema vs Pre-Aggregated Mart."""
    kpi_queries = [
        (
            "KPI-01 & 02: Monthly Export Value & MoM%",
            # Flat Raw with on-the-fly severe anomaly detection
            """
            WITH m AS (
                SELECT report_month,
                       SUM("Trị giá USD") AS reported_usd,
                       SUM(CASE WHEN NOT (
                           (UPPER(TRIM("Nguyên tệ")) = 'USD' AND "Đơn giá Nguyên tệ" > 0
                            AND ("Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" > 10.0
                                 OR "Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" < 0.1))
                           OR ("Đơn vị tính" = 'Khối lượng (kg)' AND "Đơn giá khai báo(USD)" > 100.0)
                           OR ("Trị giá USD" > 5000000.0)
                       ) THEN "Trị giá USD" ELSE 0 END) AS clean_usd
                FROM raw.export_declarations
                GROUP BY report_month
            )
            SELECT report_month, reported_usd, clean_usd,
                   (clean_usd - LAG(clean_usd) OVER (ORDER BY report_month))
                   / NULLIF(LAG(clean_usd) OVER (ORDER BY report_month), 0) * 100.0
            FROM m ORDER BY report_month
            """,
            # Star Schema
            """
            WITH m AS (
                SELECT dd.year_month AS report_month,
                       SUM(f.reported_usd_value) AS reported_usd,
                       SUM(CASE WHEN f.is_analytical_valid THEN f.reported_usd_value ELSE 0 END) AS clean_usd
                FROM mart.fact_export_line f
                JOIN mart.dim_date dd ON f.date_sk = dd.date_sk
                GROUP BY dd.year_month
            )
            SELECT report_month, reported_usd, clean_usd,
                   (clean_usd - LAG(clean_usd) OVER (ORDER BY report_month))
                   / NULLIF(LAG(clean_usd) OVER (ORDER BY report_month), 0) * 100.0
            FROM m ORDER BY report_month
            """,
            # Pre-Aggregated Mart
            """
            WITH m AS (
                SELECT report_month,
                       SUM(reported_usd_value) AS reported_usd,
                       SUM(clean_usd_value) AS clean_usd
                FROM mart.mart_market_monthly
                GROUP BY report_month
            )
            SELECT report_month, reported_usd, clean_usd,
                   (clean_usd - LAG(clean_usd) OVER (ORDER BY report_month))
                   / NULLIF(LAG(clean_usd) OVER (ORDER BY report_month), 0) * 100.0
            FROM m ORDER BY report_month
            """,
        ),
        (
            "KPI-03a: Top 15 International Markets Share",
            """
            WITH intl AS (
                SELECT COALESCE(mr.market_name_std, TRIM("Tên nước nhập khẩu")) AS market,
                       SUM("Trị giá USD") AS clean_usd
                FROM raw.export_declarations r
                LEFT JOIN meta.ref_market_region mr ON TRIM(COALESCE(r."Tên nước nhập khẩu", '')) = mr.raw_country_name
                WHERE COALESCE(mr.market_scope, 'INTERNATIONAL') = 'INTERNATIONAL'
                  AND NOT (
                      (UPPER(TRIM("Nguyên tệ")) = 'USD' AND "Đơn giá Nguyên tệ" > 0
                       AND ("Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" > 10.0
                            OR "Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" < 0.1))
                      OR ("Đơn vị tính" = 'Khối lượng (kg)' AND "Đơn giá khai báo(USD)" > 100.0)
                      OR ("Trị giá USD" > 5000000.0)
                  )
                GROUP BY 1
            )
            SELECT market, clean_usd, clean_usd / SUM(clean_usd) OVER () * 100.0
            FROM intl ORDER BY clean_usd DESC LIMIT 15
            """,
            """
            WITH intl AS (
                SELECT dm.market_name_std, SUM(f.reported_usd_value) AS clean_usd
                FROM mart.fact_export_line f
                JOIN mart.dim_market dm ON f.market_sk = dm.market_sk
                WHERE dm.market_scope = 'INTERNATIONAL' AND f.is_analytical_valid = TRUE
                GROUP BY 1
            )
            SELECT market_name_std, clean_usd, clean_usd / SUM(clean_usd) OVER () * 100.0
            FROM intl ORDER BY clean_usd DESC LIMIT 15
            """,
            """
            WITH intl AS (
                SELECT market_name_std, SUM(clean_usd_value) AS clean_usd
                FROM mart.mart_market_monthly
                WHERE market_scope = 'INTERNATIONAL' AND is_analytical_valid = TRUE
                GROUP BY 1
            )
            SELECT market_name_std, clean_usd, clean_usd / SUM(clean_usd) OVER () * 100.0
            FROM intl ORDER BY clean_usd DESC LIMIT 15
            """,
        ),
        (
            "KPI-03b: Product Structure by HS4 Group",
            """
            SELECT LEFT(TRIM("HS code"), 4) AS hs4, COUNT(*), SUM("Trị giá USD")
            FROM raw.export_declarations
            WHERE NOT (
                (UPPER(TRIM("Nguyên tệ")) = 'USD' AND "Đơn giá Nguyên tệ" > 0
                 AND ("Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" > 10.0
                      OR "Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" < 0.1))
                OR ("Đơn vị tính" = 'Khối lượng (kg)' AND "Đơn giá khai báo(USD)" > 100.0)
                OR ("Trị giá USD" > 5000000.0)
            )
            GROUP BY 1 ORDER BY 3 DESC
            """,
            """
            SELECT dp.hs_code_4, COUNT(*), SUM(f.reported_usd_value)
            FROM mart.fact_export_line f
            JOIN mart.dim_product dp ON f.product_sk = dp.product_sk
            WHERE f.is_analytical_valid = TRUE
            GROUP BY 1 ORDER BY 3 DESC
            """,
            """
            SELECT hs_code_4, SUM(line_count), SUM(clean_usd_value)
            FROM mart.mart_market_monthly
            WHERE is_analytical_valid = TRUE
            GROUP BY 1 ORDER BY 3 DESC
            """,
        ),
        (
            "KPI-04: International Market Concentration (HHI)",
            """
            WITH mkt AS (
                SELECT COALESCE(mr.market_name_std, TRIM("Tên nước nhập khẩu")) AS market,
                       SUM("Trị giá USD") AS usd
                FROM raw.export_declarations r
                LEFT JOIN meta.ref_market_region mr ON TRIM(COALESCE(r."Tên nước nhập khẩu", '')) = mr.raw_country_name
                WHERE COALESCE(mr.market_scope, 'INTERNATIONAL') = 'INTERNATIONAL'
                  AND NOT (
                      (UPPER(TRIM("Nguyên tệ")) = 'USD' AND "Đơn giá Nguyên tệ" > 0
                       AND ("Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" > 10.0
                            OR "Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" < 0.1))
                      OR ("Đơn vị tính" = 'Khối lượng (kg)' AND "Đơn giá khai báo(USD)" > 100.0)
                      OR ("Trị giá USD" > 5000000.0)
                  )
                GROUP BY 1
            ),
            sh AS (SELECT usd / SUM(usd) OVER () * 100.0 AS pct FROM mkt)
            SELECT SUM(POWER(pct, 2)) FROM sh
            """,
            """
            WITH mkt AS (
                SELECT dm.market_name_std, SUM(f.reported_usd_value) AS usd
                FROM mart.fact_export_line f
                JOIN mart.dim_market dm ON f.market_sk = dm.market_sk
                WHERE dm.market_scope = 'INTERNATIONAL' AND f.is_analytical_valid = TRUE
                GROUP BY 1
            ),
            sh AS (SELECT usd / SUM(usd) OVER () * 100.0 AS pct FROM mkt)
            SELECT SUM(POWER(pct, 2)) FROM sh
            """,
            """
            WITH mkt AS (
                SELECT market_name_std, SUM(clean_usd_value) AS usd
                FROM mart.mart_market_monthly
                WHERE market_scope = 'INTERNATIONAL' AND is_analytical_valid = TRUE
                GROUP BY 1
            ),
            sh AS (SELECT usd / SUM(usd) OVER () * 100.0 AS pct FROM mkt)
            SELECT SUM(POWER(pct, 2)) FROM sh
            """,
        ),
        (
            "KPI-05: Top 15 Identified B2B Customers (Entity Resolved)",
            """
            WITH cleaned AS (
                SELECT
                    TRIM(REGEXP_REPLACE(REGEXP_REPLACE(REGEXP_REPLACE(REGEXP_REPLACE(
                        REGEXP_REPLACE(REGEXP_REPLACE(REGEXP_REPLACE(REGEXP_REPLACE(
                            UPPER(TRIM("Tên Cty nhập khẩu")), '[^A-Z0-9]+', ' ', 'g'),
                        '\\bCOMPANY LIMITED\\b', 'CO LTD', 'g'),
                        '\\bPRIVATE LIMITED\\b', 'PTE LTD', 'g'),
                        '\\bCORPORATION\\b', 'CORP', 'g'),
                        '\\bINCORPORATED\\b', 'INC', 'g'),
                        '\\bLIMITED\\b', 'LTD', 'g'),
                        '\\bL L C\\b', 'LLC', 'g'),
                        '\\bCO LLC\\b', 'LLC', 'g')) AS norm_k,
                    "Số tờ khai" AS decl_no,
                    "Trị giá USD" AS usd
                FROM raw.export_declarations
                WHERE NOT REGEXP_MATCHES(UPPER(TRIM("Tên Cty nhập khẩu")), '(KHACH LE|KHÁCH LẺ|HANH KHACH|HÀNH KHÁCH|KHACH DI QUOC TE|PASSENGER)')
                  AND NOT (
                      (UPPER(TRIM("Nguyên tệ")) = 'USD' AND "Đơn giá Nguyên tệ" > 0
                       AND ("Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" > 10.0
                            OR "Đơn giá khai báo(USD)" / "Đơn giá Nguyên tệ" < 0.1))
                      OR ("Đơn vị tính" = 'Khối lượng (kg)' AND "Đơn giá khai báo(USD)" > 100.0)
                      OR ("Trị giá USD" > 5000000.0)
                  )
            )
            SELECT norm_k, COUNT(DISTINCT decl_no), SUM(usd)
            FROM cleaned GROUP BY 1 ORDER BY 3 DESC LIMIT 15
            """,
            """
            SELECT dc.customer_display_name, COUNT(DISTINCT f.declaration_no), SUM(f.reported_usd_value)
            FROM mart.fact_export_line f
            JOIN mart.dim_customer dc ON f.customer_sk = dc.customer_sk
            WHERE dc.is_identifiable = TRUE AND f.is_analytical_valid = TRUE
            GROUP BY 1 ORDER BY 3 DESC LIMIT 15
            """,
            """
            SELECT customer_display_name, declaration_count_clean, clean_usd_value
            FROM mart.mart_customer_summary
            WHERE is_identifiable = TRUE
            ORDER BY clean_usd_value DESC LIMIT 15
            """,
        ),
    ]

    con = duckdb.connect(str(db_path), read_only=True)
    results = []
    try:
        for kpi_name, sql_raw, sql_star, sql_mart in kpi_queries:
            r_raw = _time_query(con, sql_raw, iterations=iterations)
            r_star = _time_query(con, sql_star, iterations=iterations)
            r_mart = _time_query(con, sql_mart, iterations=iterations)
            speedup_star = round(r_raw["median_ms"] / max(r_star["median_ms"], 0.01), 2)
            speedup_mart = round(r_raw["median_ms"] / max(r_mart["median_ms"], 0.01), 2)
            results.append({
                "kpi": kpi_name,
                "raw_median_ms": r_raw["median_ms"],
                "raw_p95_ms": r_raw["p95_ms"],
                "star_median_ms": r_star["median_ms"],
                "star_p95_ms": r_star["p95_ms"],
                "mart_median_ms": r_mart["median_ms"],
                "mart_p95_ms": r_mart["p95_ms"],
                "speedup_raw_vs_star_x": speedup_star,
                "speedup_raw_vs_mart_x": speedup_mart,
            })
            print(
                f"[BM-02] {kpi_name:52s} | Raw={r_raw['median_ms']:>6.2f}ms "
                f"| Star={r_star['median_ms']:>5.2f}ms ({speedup_star:>5.1f}x) "
                f"| Mart={r_mart['median_ms']:>5.2f}ms ({speedup_mart:>5.1f}x)"
            )
    finally:
        con.close()
    return results


def main() -> None:
    db_path = ROOT / "warehouse" / "kltn_export.duckdb"
    if not db_path.exists():
        raise FileNotFoundError(
            f"Warehouse DB not found: {db_path}. Run `python -m src.cli run-all` first."
        )

    scaling = run_scaling_benchmark()
    latency = run_query_latency_benchmark(db_path, iterations=10)

    reports_dir = ROOT / "reports"
    reports_dir.mkdir(parents=True, exist_ok=True)
    payload = {
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "bm01_scaling": scaling,
        "bm02_query_latency_10_iters": latency,
    }
    (reports_dir / "benchmark_results.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    lines = [
        "# Báo Cáo Thực Nghiệm Đánh Giá Hiệu Năng & Khả Năng Mở Rộng (Benchmark BM-01 & BM-02)",
        "",
        f"- **Thời điểm đo (UTC):** `{payload['generated_at_utc']}`",
        "- **Môi trường:** DuckDB nhúng cục bộ + Python 3.13 + Parquet phân vùng tháng",
        "",
        "## 1. BM-01: Khả năng mở rộng của Pipeline ETL theo quy mô (1 → 3 → 7 tháng)",
        "",
        "| Kịch bản | Số tháng | Số dòng nạp | Thời gian (giây) | Thông lượng (dòng/giây) | Dung lượng DuckDB (MB) | Peak Python RAM (MB) |",
        "|---|---:|---:|---:|---:|---:|---:|",
    ]
    for s in scaling:
        lines.append(
            f"| {s['scenario']} | {s['months_count']} | {s['rows_loaded']:,} | "
            f"{s['duration_sec']:.3f} | {s['throughput_rows_per_sec']:,.1f} | "
            f"{s['duckdb_size_mb']:.2f} | {s['peak_python_mem_mb']:.2f} |"
        )

    lines += [
        "",
        "## 2. BM-02: So sánh độ trễ truy vấn 5 KPI — Bảng phẳng Raw vs Star Schema vs Mart tổng hợp (trung vị 10 lần lặp)",
        "",
        "| Truy vấn KPI | Raw phẳng (ms) | Star Schema (ms) | Mart tổng hợp (ms) | Tăng tốc Raw → Star | Tăng tốc Raw → Mart |",
        "|---|---:|---:|---:|---:|---:|",
    ]
    for q in latency:
        lines.append(
            f"| {q['kpi']} | {q['raw_median_ms']:.2f} | {q['star_median_ms']:.2f} | "
            f"{q['mart_median_ms']:.2f} | **{q['speedup_raw_vs_star_x']:.1f}x** | **{q['speedup_raw_vs_mart_x']:.1f}x** |"
        )

    (reports_dir / "benchmark_results.md").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )
    print("[OK] Saved reports/benchmark_results.json and reports/benchmark_results.md.")


if __name__ == "__main__":
    main()
