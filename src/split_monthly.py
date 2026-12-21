"""Split raw Excel customs workbook into immutable monthly Parquet files,
generate an anonymized sample dataset for clean reproducibility, and export
a deterministic raw data profiling report.

Usage:
    python src/split_monthly.py
"""

from __future__ import annotations

import hashlib
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pandas as pd
import yaml

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
ROOT = Path(__file__).resolve().parent.parent


def load_config() -> dict:
    cfg_path = ROOT / "config" / "pipeline_config.yaml"
    with cfg_path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def col_to_idx(cell_ref: str) -> int:
    match = re.match(r"^([A-Z]+)", cell_ref)
    if not match:
        return 0
    idx = 0
    for ch in match.group(1):
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def excel_serial_to_iso(val: str) -> str:
    if not val:
        return ""
    try:
        num = float(val)
        # Excel serial date epoch (1899-12-30 accounts for Excel 1900 leap-year bug for serial >= 61)
        dt = datetime(1899, 12, 30) + timedelta(days=int(num))
        return dt.strftime("%Y-%m-%d")
    except Exception:
        return val


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def read_excel_fast(xlsx_path: Path) -> pd.DataFrame:
    """Stream-parse Sheet1 from .xlsx without losing leading zeros or precision."""
    print(f"[1/4] Streaming raw Excel workbook: {xlsx_path.name} ...")
    with zipfile.ZipFile(xlsx_path) as z:
        sst: list[str] = []
        with z.open("xl/sharedStrings.xml") as f:
            for _, elem in ET.iterparse(f, events=("end",)):
                if elem.tag == f"{NS}si":
                    sst.append("".join(t.text or "" for t in elem.iter(f"{NS}t")))
                    elem.clear()

        headers: list[str] = []
        ncols = 0
        rows: list[list[str]] = []
        excel_row_nums: list[int] = []

        with z.open("xl/worksheets/sheet1.xml") as f:
            for _, elem in ET.iterparse(f, events=("end",)):
                if elem.tag == f"{NS}row":
                    r_idx = int(elem.attrib.get("r", 0))
                    row_vals: dict[int, str] = {}
                    max_c = -1
                    for c in elem:
                        if c.tag == f"{NS}c":
                            ref = c.attrib.get("r", "")
                            ci = col_to_idx(ref) if ref else (max_c + 1)
                            if ci > max_c:
                                max_c = ci
                            t = c.attrib.get("t")
                            v = c.find(f"{NS}v")
                            if t == "s" and v is not None and v.text is not None:
                                val = sst[int(v.text)]
                            elif t == "inlineStr":
                                val = "".join(x.text or "" for x in c.iter(f"{NS}t"))
                            elif v is not None and v.text is not None:
                                val = v.text
                            else:
                                val = ""
                            row_vals[ci] = val

                    if r_idx == 1:
                        ncols = max_c + 1
                        headers = [row_vals.get(i, f"COL_{i}") for i in range(ncols)]
                    else:
                        vals = [row_vals.get(i, "") for i in range(ncols)]
                        if any(v != "" for v in vals):
                            rows.append(vals)
                            excel_row_nums.append(r_idx)
                    elem.clear()

    df = pd.DataFrame(rows, columns=headers)
    df["source_excel_row_num"] = excel_row_nums
    # Preserve raw date serials and add parsed ISO date strings for readability in raw landing
    df["Ngày_ISO"] = df["Ngày"].map(excel_serial_to_iso)
    df["Ngày_hợp_đồng_ISO"] = df["Ngày hợp đồng"].map(excel_serial_to_iso)

    # Numeric columns kept as float64 alongside exact raw strings where appropriate
    for num_col in [
        "Năm",
        "Tháng",
        "Thuế suất XNK",
        "Số Lượng",
        "Đơn giá Nguyên tệ",
        "Đơn giá khai báo(USD)",
        "Trị giá USD",
        "Tỷ giá nguyên tệ",
        "Tỷ giá USD",
    ]:
        df[num_col] = pd.to_numeric(df[num_col], errors="coerce")

    df["Năm"] = df["Năm"].astype("Int64")
    df["Tháng"] = df["Tháng"].astype("Int64")
    df["report_month"] = (
        df["Năm"].astype(str) + "-" + df["Tháng"].astype(str).str.zfill(2)
    )
    print(f"      Loaded {len(df):,} rows x {len(headers)} raw columns.")
    return df


def split_monthly_parquet(df: pd.DataFrame, cfg: dict) -> dict:
    out_dir = ROOT / cfg["paths"]["raw_monthly_dir"]
    out_dir.mkdir(parents=True, exist_ok=True)
    scope_months = cfg["project"]["scope_months"]

    print(f"[2/4] Splitting into monthly Parquet files in {out_dir} ...")
    manifest_entries = []
    for ym in sorted(df["report_month"].unique()):
        part = df[df["report_month"] == ym].copy().reset_index(drop=True)
        part["source_month_row_num"] = range(1, len(part) + 1)
        fname = f"export_{ym.replace('-', '_')}.parquet"
        part["source_file_name"] = fname
        fpath = out_dir / fname
        part.to_parquet(fpath, index=False, engine="pyarrow")

        entry = {
            "report_month": ym,
            "file_name": fname,
            "in_official_scope": ym in scope_months,
            "row_count": int(len(part)),
            "unique_declarations": int(part["Tờ khai"].nunique()),
            "total_usd_reported": round(float(part["Trị giá USD"].sum()), 4),
            "min_date": str(part["Ngày_ISO"].min()),
            "max_date": str(part["Ngày_ISO"].max()),
            "file_size_bytes": int(fpath.stat().st_size),
            "sha256": sha256_file(fpath),
        }
        manifest_entries.append(entry)
        print(
            f"      {fname}: {entry['row_count']:>6,} rows | "
            f"{entry['unique_declarations']:>5,} decls | "
            f"${entry['total_usd_reported']:>15,.2f} | "
            f"{entry['file_size_bytes']/1024:>7.1f} KB"
        )

    manifest = {
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "source_workbook": cfg["paths"]["raw_excel_source"],
        "total_rows": int(len(df)),
        "total_unique_declarations": int(df["Tờ khai"].nunique()),
        "total_usd_reported": round(float(df["Trị giá USD"].sum()), 4),
        "months": manifest_entries,
    }
    manifest_path = out_dir / "monthly_manifest.json"
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return manifest


def generate_anonymized_sample(df: pd.DataFrame, cfg: dict) -> Path:
    """Create a reproducible, Git-safe anonymized sample preserving edge cases."""
    sample_dir = ROOT / cfg["paths"]["sample_dir"]
    sample_dir.mkdir(parents=True, exist_ok=True)
    n_per_month = int(cfg["sample_generation"]["rows_per_month"])
    seed = int(cfg["sample_generation"]["random_seed"])

    print(f"[3/4] Generating anonymized sample ({n_per_month} rows/month, seed={seed}) ...")
    chunks = []
    for ym, grp in df.groupby("report_month", sort=True):
        # Guarantee representation of key DQ edge cases in the sample
        must_include = []
        edge_masks = [
            grp["Tên nước nhập khẩu"].str.strip().eq(""),
            grp["Tên nước nhập khẩu"].eq("Viet Nam"),
            grp["Đơn vị tính"].eq("Thể tích (barrel)"),
            grp["Ngày_hợp_đồng_ISO"].isin(["1900-12-30", "1901-01-30"]),
            (grp["Nguyên tệ"].eq("USD"))
            & (
                (grp["Đơn giá Nguyên tệ"] - grp["Đơn giá khai báo(USD)"]).abs()
                > 0.01 * grp[["Đơn giá Nguyên tệ", "Đơn giá khai báo(USD)"]].max(axis=1).clip(lower=1.0)
            ),
            (grp["Tên nước nhập khẩu"].eq("United States of America"))
            & (grp["HS code"].str.startswith("2009")),
        ]
        for idx_m, mask in enumerate(edge_masks):
            sub = grp[mask]
            if len(sub) > 0:
                must_include.append(sub.sample(n=min(5, len(sub)), random_state=seed + idx_m))

        edge_df = pd.concat(must_include, ignore_index=False).drop_duplicates(
            subset=["source_excel_row_num"]
        )
        rem_n = max(0, n_per_month - len(edge_df))
        rem_pool = grp.drop(index=edge_df.index)
        rem_df = rem_pool.sample(n=min(rem_n, len(rem_pool)), random_state=seed)
        part = pd.concat([edge_df, rem_df], ignore_index=True).sort_values(
            "source_excel_row_num"
        )
        part["source_month_row_num"] = range(1, len(part) + 1)
        part["source_file_name"] = f"sample_{ym.replace('-', '_')}.parquet"
        chunks.append(part)

    sample_df = pd.concat(chunks, ignore_index=True)

    # Anonymize Vietnamese exporter PII & declaration/contract identifiers
    mst_map = {
        v: f"99{idx:08d}"
        for idx, v in enumerate(sorted(sample_df["MST Cty xuất khẩu"].unique()), start=1)
    }
    exp_map = {
        v: f"CONG TY XUAT KHAU AN DANH {idx:03d}"
        for idx, v in enumerate(sorted(sample_df["MST Cty xuất khẩu"].unique()), start=1)
    }
    decl_map = {
        v: f"3099{idx:08d}"
        for idx, v in enumerate(sorted(sample_df["Số tờ khai"].unique()), start=1)
    }

    sample_df["MST Cty xuất khẩu"] = sample_df["MST Cty xuất khẩu"].map(mst_map)
    sample_df["Tên Cty xuất khẩu"] = (
        df.loc[sample_df["source_excel_row_num"] - 2, "MST Cty xuất khẩu"]
        .map(exp_map)
        .values
    )
    sample_df["Địa chỉ Cty xuất khẩu"] = "DIA CHI AN DANH (SAMPLE)"
    sample_df["Điện thoại Cty xuất khẩu"] = "KHONG CONG KHAI"
    sample_df["Địa chỉ Cty nhập khẩu"] = "DIA CHI AN DANH (SAMPLE)"
    sample_df["Số tờ khai"] = sample_df["Số tờ khai"].map(decl_map)
    sample_df["Tờ khai"] = sample_df["Số tờ khai"] + "/ANON/00XX"
    sample_df["Số hợp đồng"] = sample_df["Số hợp đồng"].apply(
        lambda x: "0" if str(x).strip() == "0" else "HD-ANON-SAMPLE"
    )

    out_path = sample_dir / "export_sample_anon.parquet"
    sample_df.to_parquet(out_path, index=False, engine="pyarrow")
    print(f"      Saved {len(sample_df):,} anonymized rows -> {out_path}")
    return out_path


def build_profile_report(df: pd.DataFrame, manifest: dict, cfg: dict) -> None:
    reports_dir = ROOT / cfg["paths"]["reports_dir"]
    reports_dir.mkdir(parents=True, exist_ok=True)
    print(f"[4/4] Writing deterministic raw data profile reports to {reports_dir} ...")

    total_rows = len(df)
    total_usd = float(df["Trị giá USD"].sum())

    # Key DQ diagnostics
    mst_lengths = Counter(df["MST Cty xuất khẩu"].astype(str).str.strip().str.len())
    mst_short = int(
        df["MST Cty xuất khẩu"].astype(str).str.strip().str.len().isin([9, 12]).sum()
    )
    mst_multi_name = int(
        (df.groupby("MST Cty xuất khẩu")["Tên Cty xuất khẩu"].nunique() > 1).sum()
    )

    # Price mismatch when currency == USD
    usd_curr = df["Nguyên tệ"].str.strip().eq("USD")
    rel_tol = float(cfg["data_quality"]["price_mismatch_rel_tol"])
    abs_tol = float(cfg["data_quality"]["price_mismatch_abs_tol"])
    diff_up = (df["Đơn giá Nguyên tệ"] - df["Đơn giá khai báo(USD)"]).abs()
    thresh = (
        df[["Đơn giá Nguyên tệ", "Đơn giá khai báo(USD)"]].max(axis=1) * rel_tol
    ).clip(lower=abs_tol)
    price_mismatch_mask = usd_curr & (diff_up > thresh)

    # Extreme unit price outlier (e.g. > $100/kg on kg rows or single row > $5M)
    extreme_mask = (
        (df["Đơn vị tính"].eq("Khối lượng (kg)") & (df["Đơn giá khai báo(USD)"] > 100.0))
        | (df["Trị giá USD"] > 5_000_000.0)
    )

    # Sentinel contract dates
    sentinel_contract_mask = df["Ngày_hợp_đồng_ISO"].isin(["1900-12-30", "1901-01-30"])
    future_contract_mask = df["Ngày_hợp_đồng_ISO"] > "2026-12-31"
    contract_after_decl_mask = df["Ngày_hợp_đồng_ISO"] > df["Ngày_ISO"]

    # Country checks
    empty_country_mask = df["Tên nước nhập khẩu"].str.strip().eq("")
    vn_country_mask = df["Tên nước nhập khẩu"].str.strip().eq("Viet Nam")

    # UOM weight-convertible share
    weight_uoms = ["Khối lượng (kg)", "Khối lượng (tấn)", "Khối lượng (lbs)"]
    weight_mask = df["Đơn vị tính"].isin(weight_uoms)
    barrel_mask = df["Đơn vị tính"].eq("Thể tích (barrel)")

    # Importer basic normalization reduction
    raw_imp_nunique = int(df["Tên Cty nhập khẩu"].nunique())
    norm_imp = (
        df["Tên Cty nhập khẩu"]
        .str.upper()
        .str.replace(r"[^A-Z0-9]+", " ", regex=True)
        .str.strip()
    )
    norm_imp_nunique = int(norm_imp.nunique())

    # Multi-country importers
    imp_country_cnt = (
        df[~empty_country_mask]
        .groupby("Tên Cty nhập khẩu")["Tên nước nhập khẩu"]
        .nunique()
    )
    multi_country_importers = int((imp_country_cnt > 1).sum())

    # US HS2009 case study slice
    us_2009_mask = df["Tên nước nhập khẩu"].eq("United States of America") & df[
        "HS code"
    ].str.startswith("2009")

    profile = {
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "overview": {
            "total_rows": total_rows,
            "total_columns_raw": 33,
            "unique_declarations": int(df["Tờ khai"].nunique()),
            "date_min": str(df["Ngày_ISO"].min()),
            "date_max": str(df["Ngày_ISO"].max()),
            "total_usd_reported": round(total_usd, 2),
            "hs8_distinct": int(df["HS code"].nunique()),
            "exporter_mst_distinct": int(df["MST Cty xuất khẩu"].nunique()),
            "importer_raw_distinct": raw_imp_nunique,
            "importer_basic_norm_distinct": norm_imp_nunique,
            "country_distinct_non_empty": int(
                df.loc[~empty_country_mask, "Tên nước nhập khẩu"].nunique()
            ),
        },
        "data_quality_findings": {
            "usd_price_mismatch_rows": int(price_mismatch_mask.sum()),
            "usd_price_mismatch_reported_usd": round(
                float(df.loc[price_mismatch_mask, "Trị giá USD"].sum()), 2
            ),
            "extreme_outlier_rows": int(extreme_mask.sum()),
            "extreme_outlier_usd": round(
                float(df.loc[extreme_mask, "Trị giá USD"].sum()), 2
            ),
            "empty_country_rows": int(empty_country_mask.sum()),
            "empty_country_usd": round(
                float(df.loc[empty_country_mask, "Trị giá USD"].sum()), 2
            ),
            "vietnam_country_rows": int(vn_country_mask.sum()),
            "vietnam_country_usd": round(
                float(df.loc[vn_country_mask, "Trị giá USD"].sum()), 2
            ),
            "sentinel_contract_date_rows": int(sentinel_contract_mask.sum()),
            "future_contract_date_rows": int(future_contract_mask.sum()),
            "contract_after_declaration_rows": int(contract_after_decl_mask.sum()),
            "mst_missing_leading_zero_rows": mst_short,
            "mst_length_distribution": {str(k): int(v) for k, v in sorted(mst_lengths.items())},
            "mst_with_multiple_names": mst_multi_name,
            "uom_weight_convertible_rows": int(weight_mask.sum()),
            "uom_weight_convertible_usd_pct": round(
                float(df.loc[weight_mask, "Trị giá USD"].sum()) / total_usd * 100, 2
            ),
            "uom_barrel_mislabeled_rows": int(barrel_mask.sum()),
            "currency_zero_rows": int(df["Nguyên tệ"].str.strip().eq("0").sum()),
            "payment_zero_rows": int(
                df["Mã phương thức thanh toán"].str.strip().eq("0").sum()
            ),
            "contract_no_zero_rows": int(df["Số hợp đồng"].str.strip().eq("0").sum()),
            "multi_country_importers": multi_country_importers,
        },
        "case_study_usa_hs2009": {
            "rows": int(us_2009_mask.sum()),
            "total_usd": round(float(df.loc[us_2009_mask, "Trị giá USD"].sum()), 2),
            "distinct_importers": int(
                df.loc[us_2009_mask, "Tên Cty nhập khẩu"].nunique()
            ),
        },
        "monthly_summary": manifest["months"],
    }

    json_path = reports_dir / "raw_data_profile.json"
    json_path.write_text(
        json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    # Render concise markdown summary for report/thesis tables
    dq = profile["data_quality_findings"]
    ov = profile["overview"]
    cs = profile["case_study_usa_hs2009"]
    lines = [
        "# Báo Cáo Khảo Sát Dữ Liệu Nguồn (Raw Data Profile — T2–T8/2026)",
        "",
        f"- **Thời điểm sinh báo cáo (UTC):** `{profile['generated_at_utc']}`",
        f"- **Tệp nguồn:** `{cfg['paths']['raw_excel_source']}`",
        f"- **Quy mô:** `{ov['total_rows']:,}` dòng hàng | `{ov['unique_declarations']:,}` tờ khai | `{ov['hs8_distinct']}` mã HS8 Chương 20",
        f"- **Phạm vi ngày tờ khai:** `{ov['date_min']}` → `{ov['date_max']}` (07 tháng)",
        f"- **Tổng trị giá USD khai báo:** `USD {ov['total_usd_reported']:,.2f}`",
        "",
        "## 1. Phân bố theo kỳ tháng",
        "",
        "| Kỳ tháng | Số dòng | Số tờ khai | Tổng trị giá USD | Ngày nhỏ nhất | Ngày lớn nhất |",
        "|---|---:|---:|---:|---|---|",
    ]
    for m in manifest["months"]:
        lines.append(
            f"| {m['report_month']} | {m['row_count']:,} | {m['unique_declarations']:,} | "
            f"{m['total_usd_reported']:,.2f} | {m['min_date']} | {m['max_date']} |"
        )

    lines += [
        "",
        "## 2. Tổng hợp các khuyết tật dữ liệu phát hiện (Đầu vào thiết kế Staging & QA)",
        "",
        "| Hạng mục kiểm tra | Số lượng phát hiện | Ghi chú tác động kỹ thuật |",
        "|---|---:|---|",
        f"| Lệch `Đơn giá Nguyên tệ` vs `Đơn giá USD` (khi `Nguyên tệ=USD`, >1%) | {dq['usd_price_mismatch_rows']:,} dòng | Tổng trị giá khai báo USD {dq['usd_price_mismatch_reported_usd']:,.2f}; gây tăng vọt bất thường Tháng 5 |",
        f"| Ngoại lệ đơn giá/trị giá cực đoan (>100 USD/kg hoặc >5M USD/dòng) | {dq['extreme_outlier_rows']:,} dòng | Tổng trị giá USD {dq['extreme_outlier_usd']:,.2f} (gồm dòng MORNING DEW USD 34,12M) |",
        f"| Thiếu `Tên nước nhập khẩu` (NULL/trống) | {dq['empty_country_rows']:,} dòng | USD {dq['empty_country_usd']:,.2f} (7,31% dòng) |",
        f"| `Tên nước nhập khẩu` = `Viet Nam` | {dq['vietnam_country_rows']:,} dòng | USD {dq['vietnam_country_usd']:,.2f} (bán lẻ sân bay & xuất tại chỗ/DNCX) |",
        f"| `Ngày hợp đồng` giả (`1900-12-30` / `1901-01-30`) | {dq['sentinel_contract_date_rows']:,} dòng | 11,93% dữ liệu; cần chuẩn hóa về NULL + gắn cờ |",
        f"| `Ngày hợp đồng > Ngày tờ khai` / năm > 2026 | {dq['contract_after_declaration_rows']:,} / {dq['future_contract_date_rows']:,} dòng | Cần gắn cờ bất thường logic thời gian |",
        f"| `MST Cty xuất khẩu` bị cắt số `0` đầu (9 hoặc 12 số) | {dq['mst_missing_leading_zero_rows']:,} dòng | Cần LPAD về 10/13 ký tự `VARCHAR` và ẩn danh hóa |",
        f"| `MST` gắn với >1 tên doanh nghiệp xuất khẩu | {dq['mst_with_multiple_names']:,} MST | Dùng MST chuẩn làm Business Key của `dim_exporter` |",
        f"| Đơn vị tính `Thể tích (barrel)` (ánh xạ nhầm từ thùng carton) | {dq['uom_barrel_mislabeled_rows']:,} dòng | Tuyệt đối không quy đổi sang lít |",
        f"| Đơn vị tính khối lượng quy đổi chuẩn được sang `kg` (`kg/tấn/lbs`) | {dq['uom_weight_convertible_rows']:,} dòng | Phủ {dq['uom_weight_convertible_usd_pct']:.2f}% tổng kim ngạch USD |",
        f"| Giá trị `'0'` ở `Nguyên tệ` / `Thanh toán` / `Số hợp đồng` | {dq['currency_zero_rows']:,} / {dq['payment_zero_rows']:,} / {dq['contract_no_zero_rows']:,} dòng | Chuẩn hóa về `UNKNOWN` / `NULL` |",
        f"| Nhà nhập khẩu giao tới ≥ 2 quốc gia đích | {dq['multi_country_importers']:,} đối tác | Căn cứ tách riêng `dim_market` khỏi `dim_customer` |",
        "",
        "## 3. Lát cắt Case Study (Hoa Kỳ + HS 2009 Nước ép trái cây)",
        "",
        f"- **Số dòng hàng:** `{cs['rows']:,}` | **Tổng kim ngạch USD:** `USD {cs['total_usd']:,.2f}` | **Số nhà nhập khẩu:** `{cs['distinct_importers']:,}`",
    ]
    md_path = reports_dir / "raw_data_profile.md"
    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"      Saved {json_path.name} and {md_path.name}.")


def main() -> None:
    cfg = load_config()
    xlsx_path = ROOT / cfg["paths"]["raw_excel_source"]
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Raw Excel source not found: {xlsx_path}")

    df = read_excel_fast(xlsx_path)
    manifest = split_monthly_parquet(df, cfg)
    generate_anonymized_sample(df, cfg)
    build_profile_report(df, manifest, cfg)
    print("DONE: Monthly split, anonymized sample, and raw data profile generated.")


if __name__ == "__main__":
    main()
