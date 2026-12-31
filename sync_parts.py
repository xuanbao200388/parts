from __future__ import annotations

import argparse
import hashlib
import json
import logging
import os
import shutil
import tempfile
import unicodedata
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

# --- CẤU HÌNH MẶC ĐỊNH ---
BASE_DIR = Path(r"D:\OneDrive - Suntory Group\QNP_Master Data\Web App Inventory")
MASTER_DATA_DIR = BASE_DIR.parent  # D:\OneDrive - Suntory Group\QNP_Master Data
DEFAULT_EXCEL_PATH = BASE_DIR / "Query_Master Item Code.xlsx"
DEFAULT_OUT_JSON = BASE_DIR / "docs" / "parts.json"
DEFAULT_LOG_FILE = BASE_DIR / "sync.log"

# Nếu biết chính xác tên bảng Power Query (Excel Table), điền vào đây; để None sẽ tự dò
PREFERRED_TABLE_NAME: str | None = "DATA_ITEM_CODE"
PREFERRED_SHEET_NAME: str | None = "DATA_ITEM CODE"

# Mặc định loại bỏ cột giá/chi phí khi xuất ra Internet
INCLUDE_COST_COLS = False

ALL_COLUMNS = [
    "Item Code",
    "Long Text EN",
    "Long Text VI",
    "Base Unit of Measure",
    "SPVB Spare Production line",
    "SPVB Spare Part Machine",
    "Commodity level 3",
    "Part Number",
    "Manufacture",
    "ITEM_CODE_PART_NUMBER.Classify E/M",
    "ITEM_CODE_PART_NUMBER.Classify 1",
    "ITEM_CODE_PART_NUMBER.Classify 2",
    "ITEM_CODE_PART_NUMBER.Classify 3",
    "Asset Line Description",
    "Asset Machine Description",
    "Prices",
    "OnHand S1.Onhand",
    "OnHand R1.Onhand",
    "Cost S1",
    "Cost R1",
    "E&M Catalog",
]

NUM_COLS = {
    "Prices",
    "OnHand S1.Onhand",
    "OnHand R1.Onhand",
    "Cost S1",
    "Cost R1",
}
COST_COLS = {"Prices", "Cost S1", "Cost R1"}


def setup_logger(log_file: Path) -> logging.Logger:
    log_file.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("parts_sync")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler()
    sh.setFormatter(fmt)

    logger.addHandler(fh)
    logger.addHandler(sh)
    return logger


def strip_accents(text: str) -> str:
    text = text.replace("đ", "d").replace("Đ", "D")
    normalized = unicodedata.normalize("NFD", text)
    return "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn").lower()


def resolve_excel_path(explicit_path: str | None) -> Path:
    if explicit_path:
        p = Path(explicit_path)
        if not p.exists():
            raise FileNotFoundError(f"Không tìm thấy file Excel: {p}")
        return p

    env_path = os.environ.get("EXCEL_PATH", "").strip()
    if env_path:
        p = Path(env_path)
        if not p.exists():
            raise FileNotFoundError(f"Không tìm thấy file EXCEL_PATH: {p}")
        return p

    if DEFAULT_EXCEL_PATH.exists():
        return DEFAULT_EXCEL_PATH

    candidates = [
        p
        for p in MASTER_DATA_DIR.glob("*.xlsx")
        if not p.name.startswith("~$") and "Web App" not in p.name
    ]
    if not candidates:
        raise FileNotFoundError(
            f"Không tìm thấy file .xlsx nguồn trong {MASTER_DATA_DIR}. Hãy truyền --excel."
        )
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0]


def copy_unlocked(src: Path) -> Path:
    tmp_dir = Path(tempfile.gettempdir()) / "qnp_parts_sync"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    dst = tmp_dir / f"snapshot_{os.getpid()}_{src.name}"
    try:
        shutil.copy2(src, dst)
    except PermissionError as exc:
        raise PermissionError(
            f"Không thể đọc file nguồn '{src}'. Hãy đóng Excel/OneDrive "
            "đang khóa file rồi chạy lại."
        ) from exc
    return dst


def read_excel_table_or_sheet(
    xlsx_path: Path,
    table_name: str | None,
    sheet_name: str | None,
    logger: logging.Logger,
) -> pd.DataFrame:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=False)
    try:
        target_ws = None
        target_ref = None

        # 1. Ưu tiên đọc đúng Excel Table (Power Query output)
        for ws in wb.worksheets:
            if sheet_name and ws.title != sheet_name:
                continue
            for tbl in ws.tables.values():
                if table_name and tbl.name != table_name:
                    continue
                target_ws = ws
                target_ref = tbl.ref
                logger.info("Đọc Excel Table '%s' tại %s!%s", tbl.name, ws.title, tbl.ref)
                break
            if target_ws is not None:
                break

        if target_ws is not None and target_ref:
            rows = list(target_ws[target_ref])
            if len(rows) < 2:
                raise ValueError(f"Bảng {target_ref} không có dữ liệu.")
            headers = [str(c.value or "").strip() for c in rows[0]]
            data = [[c.value for c in r] for r in rows[1:]]
            return pd.DataFrame(data, columns=headers)
    finally:
        wb.close()

    # 2. Fallback sang sheet bằng pandas
    sheet_arg: int | str = sheet_name if sheet_name else 0
    logger.info("Không thấy Excel Table khớp, fallback đọc sheet=%s", sheet_arg)
    return pd.read_excel(xlsx_path, sheet_name=sheet_arg, dtype=object)


def normalize_dataframe(df: pd.DataFrame, logger: logging.Logger) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
    # Gộp khoảng trắng thừa trong tên cột nếu có
    df.columns = [" ".join(c.split()) for c in df.columns]

    missing = [c for c in ALL_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Thiếu cột bắt buộc trong nguồn Excel: {missing}")

    df = df[ALL_COLUMNS].copy()
    df["Item Code"] = df["Item Code"].fillna("").astype(str).str.strip()
    before_cnt = len(df)
    df = df[df["Item Code"] != ""].drop_duplicates(subset=["Item Code"], keep="last")
    logger.info("Số dòng hợp lệ theo Item Code: %d (bỏ %d dòng trống/trùng)", len(df), before_cnt - len(df))

    for col in NUM_COLS:
        cleaned = (
            df[col]
            .fillna(0)
            .astype(str)
            .str.replace(",", "", regex=False)
            .str.replace(" ", "", regex=False)
            .str.strip()
        )
        df[col] = pd.to_numeric(cleaned, errors="coerce").fillna(0.0)

    for col in ALL_COLUMNS:
        if col not in NUM_COLS:
            df[col] = df[col].fillna("").astype(str).str.strip()

    return df


def build_payload(df: pd.DataFrame, include_cost: bool) -> dict[str, Any]:
    keep_cols = [c for c in ALL_COLUMNS if include_cost or c not in COST_COLS]
    items: list[dict[str, Any]] = []

    for rec in df.to_dict(orient="records"):
        item = {c: rec[c] for c in keep_cols}
        for num_col in NUM_COLS:
            if num_col in item:
                val = float(item[num_col])
                item[num_col] = int(val) if val.is_integer() else round(val, 4)

        search_fields = [
            item.get("Item Code", ""),
            item.get("Part Number", ""),
            item.get("Long Text VI", ""),
            item.get("Long Text EN", ""),
            item.get("Manufacture", ""),
            item.get("SPVB Spare Production line", ""),
            item.get("SPVB Spare Part Machine", ""),
            item.get("Asset Line Description", ""),
            item.get("Asset Machine Description", ""),
            item.get("E&M Catalog", ""),
            item.get("Commodity level 3", ""),
        ]
        item["_search"] = strip_accents(" ".join(str(x) for x in search_fields))
        items.append(item)

    items.sort(key=lambda x: x["Item Code"])
    return {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "total_items": len(items),
        "include_cost": include_cost,
        "items": items,
    }


def is_same_items(out_json: Path, new_items: list[dict[str, Any]]) -> bool:
    if not out_json.exists():
        return False
    try:
        old_data = json.loads(out_json.read_text(encoding="utf-8"))
        old_items = old_data.get("items", [])
        h_old = hashlib.sha256(json.dumps(old_items, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()
        h_new = hashlib.sha256(json.dumps(new_items, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()
        return h_old == h_new
    except Exception:
        return False


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Đồng bộ Excel Power Query -> docs/parts.json")
    parser.add_argument("--excel", type=str, default=None, help="Đường dẫn file .xlsx nguồn")
    parser.add_argument("--table", type=str, default=PREFERRED_TABLE_NAME, help="Tên Excel Table")
    parser.add_argument("--sheet", type=str, default=PREFERRED_SHEET_NAME, help="Tên Sheet")
    parser.add_argument("--out", type=str, default=str(DEFAULT_OUT_JSON), help="Đường dẫn parts.json xuất ra")
    parser.add_argument("--log", type=str, default=str(DEFAULT_LOG_FILE), help="Đường dẫn file log")
    parser.add_argument("--include-cost", action="store_true", default=INCLUDE_COST_COLS)
    parser.add_argument("--force", action="store_true", help="Ghi đè kể cả khi dữ liệu không đổi")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    logger = setup_logger(Path(args.log))
    out_json = Path(args.out)

    tmp_xlsx: Path | None = None
    try:
        excel_path = resolve_excel_path(args.excel)
        logger.info("Nguồn Excel: %s", excel_path)

        tmp_xlsx = copy_unlocked(excel_path)
        raw_df = read_excel_table_or_sheet(tmp_xlsx, args.table, args.sheet, logger)
        clean_df = normalize_dataframe(raw_df, logger)
        payload = build_payload(clean_df, include_cost=args.include_cost)

        if not args.force and is_same_items(out_json, payload["items"]):
            logger.info("Dữ liệu không thay đổi (%d items) -> bỏ qua ghi file.", payload["total_items"])
            return 0

        out_json.parent.mkdir(parents=True, exist_ok=True)
        raw_bytes = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        digest = hashlib.sha256(raw_bytes).hexdigest()[:12]

        tmp_out = out_json.with_suffix(".json.tmp")
        tmp_out.write_bytes(raw_bytes)
        tmp_out.replace(out_json)

        logger.info("Đã xuất %d items | sha256=%s -> %s", payload["total_items"], digest, out_json)
        return 0
    except Exception as exc:
        logger.exception("Đồng bộ thất bại: %s", exc)
        return 1
    finally:
        if tmp_xlsx is not None:
            tmp_xlsx.unlink(missing_ok=True)


if __name__ == "__main__":
    raise SystemExit(main())