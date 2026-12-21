"""Single-command CLI entrypoint for the KLTN Customer & Market Data Mart.

Examples:
    uv run kltn-etl run-all
    uv run kltn-etl run-month --month 2026-05
    uv run kltn-etl run-sample
    uv run kltn-etl export-bi
    uv run kltn-etl status
    # Module form is also supported:
    uv run python -m src.cli status
"""

from __future__ import annotations

import argparse
import io
import sys
from pathlib import Path

import duckdb

from src.etl_pipeline import ROOT, ExportDataMartPipeline

if hasattr(sys.stdout, "buffer"):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")


def cmd_run_all(args: argparse.Namespace) -> None:
    pipe = ExportDataMartPipeline(db_path=Path(args.db) if args.db else None)
    months = args.months.split(",") if args.months else None
    result = pipe.run_months(months=months, mode="full")
    print(
        f"[OK] Loaded {len(result['months_loaded'])} months "
        f"({result['total_rows_loaded']:,} rows) in {result['duration_sec']:.2f}s | "
        f"run_id={result['run_id']}"
    )
    for mr in result["month_results"]:
        rec = mr["reconciliation"]
        print(
            f"     {rec['report_month']}: raw={rec['raw_rows']:>6,} "
            f"fact={rec['fact_rows']:>6,} usd=${rec['fact_usd']:>15,.2f} "
            f"diff=${rec['usd_diff']:.4f} [{rec['status']}] ({mr['duration_sec']:.2f}s)"
        )
    failed = [c for c in result["global_dq_checks"] if c["status"] != "PASS"]
    print(
        f"[DQ] {len(result['global_dq_checks']) - len(failed)}/{len(result['global_dq_checks'])} checks PASSED."
    )
    if not args.skip_export:
        bi_counts = pipe.export_mart_for_powerbi()
        print(f"[BI] Exported {len(bi_counts)} Mart objects to data/mart_exports/.")
        pipe.export_kpi_reports()
        print("[RPT] Generated reports/kpi_summary.json and reports/kpi_summary.md.")


def cmd_run_month(args: argparse.Namespace) -> None:
    pipe = ExportDataMartPipeline(db_path=Path(args.db) if args.db else None)
    pfile = (
        ROOT
        / pipe.cfg["paths"]["raw_monthly_dir"]
        / f"export_{args.month.replace('-', '_')}.parquet"
    )
    res = pipe.load_parquet_partition(parquet_path=pfile, report_month=args.month)
    rec = res["reconciliation"]
    print(
        f"[OK] Reloaded month {args.month} idempotently in {res['duration_sec']:.2f}s | "
        f"rows={rec['fact_rows']:,} | usd=${rec['fact_usd']:,.2f} | [{rec['status']}]"
    )
    if not args.skip_export:
        pipe.export_mart_for_powerbi()
        pipe.export_kpi_reports()


def cmd_run_sample(args: argparse.Namespace) -> None:
    sample_db = Path(args.db) if args.db else (ROOT / "warehouse" / "kltn_sample.duckdb")
    if sample_db.exists():
        sample_db.unlink()
    pipe = ExportDataMartPipeline(db_path=sample_db)
    res = pipe.run_on_sample()
    print(
        f"[OK] Sample pipeline verified on {res['total_rows_loaded']:,} anonymized rows "
        f"across {len(res['months_loaded'])} months in {res['duration_sec']:.2f}s -> {sample_db.name}"
    )
    for c in res["global_dq_checks"]:
        print(f"     [{c['status']}] {c['test_id']} {c['name']} (violations={c['violations']})")


def cmd_export_bi(args: argparse.Namespace) -> None:
    pipe = ExportDataMartPipeline(db_path=Path(args.db) if args.db else None)
    counts = pipe.export_mart_for_powerbi()
    for name, cnt in counts.items():
        print(f"  {name:28s}: {cnt:>8,} rows")
    pipe.export_kpi_reports()
    print("[OK] Power BI exports and KPI reports refreshed.")


def cmd_status(args: argparse.Namespace) -> None:
    pipe = ExportDataMartPipeline(db_path=Path(args.db) if args.db else None)
    if not pipe.db_path.exists():
        print(f"Warehouse DB does not exist yet: {pipe.db_path}")
        return
    con = duckdb.connect(str(pipe.db_path), read_only=True)
    try:
        print("=== FILE MANIFEST (meta.file_manifest) ===")
        print(con.execute("SELECT * FROM meta.file_manifest ORDER BY report_month").fetchdf().to_string(index=False))
        print("\n=== RECENT PIPELINE RUNS (meta.pipeline_runs) ===")
        print(
            con.execute(
                "SELECT run_id, mode, target_months, status, rows_loaded, duration_sec, started_at "
                "FROM meta.pipeline_runs ORDER BY started_at DESC LIMIT 10"
            ).fetchdf().to_string(index=False)
        )
    finally:
        con.close()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="KLTN Vietnam FMCG HS20 Export Customer & Market Data Mart CLI"
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_all = sub.add_parser("run-all", help="Load all monthly partitions, reconcile, export BI & KPIs")
    p_all.add_argument("--months", default=None, help="Comma-separated months, e.g. 2026-02,2026-03")
    p_all.add_argument("--db", default=None, help="Optional custom DuckDB file path")
    p_all.add_argument("--skip-export", action="store_true", help="Skip Power BI & KPI report exports")
    p_all.set_defaults(func=cmd_run_all)

    p_one = sub.add_parser("run-month", help="Idempotently reload a single month (Delete-Insert)")
    p_one.add_argument("--month", required=True, help="Target month YYYY-MM, e.g. 2026-05")
    p_one.add_argument("--db", default=None, help="Optional custom DuckDB file path")
    p_one.add_argument("--skip-export", action="store_true")
    p_one.set_defaults(func=cmd_run_month)

    p_smp = sub.add_parser("run-sample", help="Run full ETL verification on Git-safe anonymized sample")
    p_smp.add_argument("--db", default=None, help="Optional custom DuckDB file path")
    p_smp.set_defaults(func=cmd_run_sample)

    p_bi = sub.add_parser("export-bi", help="Export Mart tables to Parquet/CSV for Power BI Desktop")
    p_bi.add_argument("--db", default=None)
    p_bi.set_defaults(func=cmd_export_bi)

    p_st = sub.add_parser("status", help="Inspect file manifest and recent pipeline runs")
    p_st.add_argument("--db", default=None)
    p_st.set_defaults(func=cmd_status)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
