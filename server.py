"""ST Print Backoffice & ERP Web Dashboard Server.

Modules:
1. รายรับ (โอนเป็นหลัก): ซิงก์ยอดโอนมัดจำ + ยอดโอนจ่ายเต็ม/ส่วนต่าง จาก Google Sheet อัตโนมัติ + บันทึกรายรับเพิ่มเติม
2. รายจ่าย / เจ้าหนี้ / ค่าใช้จ่าย: บันทึกรายจ่าย, เจ้าหนี้ค้างจ่าย, วันครบกำหนดชำระ, แยกหมวดหมู่, สรุปกำไรสุทธิ
3. สต๊อก (สติ๊กเกอร์ / จำนวน / ประเภท / บรรจุภัณฑ์): ตัดยอดแผ่นสติ๊กเกอร์ที่ใช้จริงจากชีตออเดอร์อัตโนมัติ + รับเข้า/เบิกออก + แจ้งเตือนของใกล้หมด
4. ลูกค้า (CRM & Order Tracker): ประวัติการสั่งซื้อรายคน, รายละเอียดการสั่ง, ยอดมัดจำ/จ่ายเต็ม/ส่วนต่าง, สถานะการเตรียมผลิต และสถานะการจัดส่ง + เลขพัสดุ
"""
from __future__ import annotations

import base64
import csv
import datetime as dt
import io
import json
import os
import re
import shutil
import socket
import struct
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)

STORE_PATH = DATA_DIR / "erp_store.json"
SHEET_CACHE_PATH = DATA_DIR / "sheet_orders_cache.json"
ADMIN_CACHE_PATH = DATA_DIR / "admin_page_cache.json"
EXPENSE_CACHE_PATH = DATA_DIR / "expense_sheet_cache.json"
MYORDER_CACHE_PATH = DATA_DIR / "myorder_shipping_cache.json"
MYORDER_TOKEN_PATH = DATA_DIR / "myorder_token.txt"
XLSX_CACHE_PATH = DATA_DIR / "latest_sheet.xlsx"
META_ADS_CACHE_PATH = DATA_DIR / "meta_ad_spend_cache.json"
META_ACCOUNTS_CONFIG_PATH = DATA_DIR / "meta_accounts_config.json"
META_ADS_STUDIO_DB = Path(os.environ.get("META_ADS_STUDIO_DB", r"d:\ยิง AD AuTo\backend\data\ads_studio.db"))
META_ADS_SYNC_INTERVAL_SEC = 900  # 15 minutes auto-refresh from live Meta Ads

MYORDER_TEAM_ID = "62e0f2acb2da9100180e480f"
MYORDER_OM_BASE = "https://mod-om-gateway.myorder.ai"
MYORDER_CDP_PORT = 9225
MYORDER_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/131.0.0.0 Safari/537.36"
)

GSHEET_ID = "1rqqAl9nAc99TyfMed9zsAfvoQvH5LaClIdGOxoyt6co"
GSHEET_OCT_GID = "1721963082"
GSHEET_ADMIN_ID = "1xIo-PlD4j1aPrpK6YRGW50cdWWJpMZGnEO0LCKcjwVY"
GSHEET_ADMIN_OCT_GID = "1846638698"
GSHEET_EXPENSE_ID = "1Ju2akALpRhc8Hvxqtucgwdie2ON4AAgFUFPQFECKUJM"
PORT = int(os.environ.get("STPRINT_ERP_PORT", "3580"))
BKK = dt.timezone(dt.timedelta(hours=7))

ADMIN_PAGES = [
    "STprint",
    "PLP",
    "โรงงานสติ๊กเกอร์25",
    "ถูกดีจริง",
    "ถูกเว้ย25",
    "ฉลาก25",
    "พิมพ์สวย",
    "ปริ้นฉลาก",
]
ADMIN_NAMES = ["จูน", "เอม", "ปอนด์", "มาย"]

LAYOUT_NEW = {
    "seq": 1, "entry": 2, "dep_date": 3, "dep_amt": 4, "dep_time": 5,
    "full_date": 6, "full_amt": 7, "full_time": 8, "bank": None, "paid": 9,
    "note": 10, "new_cust": 11, "cust_file": 12, "old_file": 13, "sales": 14,
    "channel": 15, "fb": 16, "job": 17, "designer": 18, "print_time": 19,
    "color": 20, "size": 21, "sheets": 22, "bonus": 23, "qty": 24,
    "material": 25, "phone": 26, "recipient": 27, "address": 28, "st": 29,
}
LAYOUT_OLD = {
    "seq": 1, "entry": None, "dep_date": 2, "dep_amt": 3, "dep_time": 4,
    "full_date": 5, "full_amt": 6, "full_time": 7, "bank": 8, "paid": 9,
    "note": 10, "new_cust": 11, "cust_file": 12, "old_file": 13, "sales": 14,
    "channel": 15, "fb": 16, "job": 17, "designer": 18, "print_time": 19,
    "color": 20, "size": 21, "sheets": 22, "bonus": 23, "qty": 24,
    "material": 25, "phone": 26, "recipient": 27, "address": 28, "st": 29,
}


def _resolve_sheet_layout(hdr_row: tuple[Any, ...] | list[Any]) -> dict[str, int | None]:
    """Dynamically map 1-based column indices from sheet header row (supports 28/29/30/32-col layouts)."""
    header_b = str((hdr_row[1] if len(hdr_row) > 1 else "") or "").strip()
    base: dict[str, int | None] = dict(LAYOUT_OLD if header_b == "วันที่" else LAYOUT_NEW)
    base.setdefault("dep_sales", None)
    base.setdefault("buy_file", None)
    base.setdefault("full_sales", None)

    date_cols: list[int] = []
    time_cols: list[int] = []
    cust_cols: list[int] = []

    for idx0, raw_cell in enumerate(hdr_row):
        col1 = idx0 + 1
        h = re.sub(r"\s+", " ", str(raw_cell or "").strip())
        if not h:
            continue
        h_nospace = h.replace(" ", "")
        if h == "ลำดับ":
            base["seq"] = col1
        elif h == "ชื่อ":
            base["entry"] = col1
        elif h == "วันที่":
            date_cols.append(col1)
        elif h_nospace in ("เซลล์มจ.", "เซลล์มจ"):
            base["dep_sales"] = col1
        elif h == "มัดจำ":
            base["dep_amt"] = col1
        elif h == "ซื้อไฟล์":
            base["buy_file"] = col1
        elif h == "เวลาโอน":
            time_cols.append(col1)
        elif h_nospace in ("เซลล์สต.", "เซลล์สต"):
            base["full_sales"] = col1
        elif h == "ส่วนต่าง":
            base["full_amt"] = col1
        elif h in ("บ.ช.", "บช.", "บ.ช"):
            base["bank"] = col1
        elif h == "ชำระ":
            base["paid"] = col1
        elif "หมายเหตุ" in h or h.lower() == "note":
            base["note"] = col1
        elif h in ("ลค.ใหม่", "ลูกค้าใหม่"):
            base["new_cust"] = col1
        elif h_nospace in ("ไฟล์ลค.", "ไฟล์ลูกค้า", "ไฟล์ลค"):
            base["cust_file"] = col1
        elif h == "ไฟล์เก่า":
            base["old_file"] = col1
        elif h == "เซลล์":
            base["sales"] = col1
        elif h == "ช่องทาง":
            base["channel"] = col1
        elif h in ("ชื่อลูกค้า", "ชื่อเฟส/ไลน์ ลูกค้า", "ชื่อเฟสลูกค้า"):
            cust_cols.append(col1)
        elif h == "ชื่องาน":
            base["job"] = col1
        elif h == "คนทำไฟล์":
            base["designer"] = col1
        elif h == "เวลาส่งปริ้น":
            base["print_time"] = col1
        elif h in ("สี", "พลาสเทล"):
            base["color"] = col1
        elif h == "ขนาด":
            base["size"] = col1
        elif h == "จำนวนแผ่น":
            base["sheets"] = col1
        elif h == "แถม":
            base["bonus"] = col1
        elif h_nospace in ("จำนวน/สั่ง", "จำนวนสั่ง"):
            base["qty"] = col1
        elif h == "ชนิดสติ๊กเกอร์":
            base["material"] = col1
        elif h.startswith("เบอร์โทร"):
            base["phone"] = col1
        elif h == "ที่อยู่จัดส่ง":
            base["address"] = col1
        elif h.upper() == "ST":
            base["st"] = col1

    if len(date_cols) >= 1:
        base["dep_date"] = date_cols[0]
    if len(date_cols) >= 2:
        base["full_date"] = date_cols[1]
    if len(time_cols) >= 1:
        base["dep_time"] = time_cols[0]
    if len(time_cols) >= 2:
        base["full_time"] = time_cols[1]
    if len(cust_cols) >= 1:
        base["fb"] = cust_cols[0]
    if len(cust_cols) >= 2:
        base["recipient"] = cust_cols[1]

    return base

DEFAULT_STOCK_ITEMS = [
    {
        "id": "stk-pp-gloss",
        "code": "STK-001",
        "name": "สติ๊กเกอร์ PP ขาวเงา (A3+)",
        "category": "สติ๊กเกอร์",
        "material_match": ["ขาวเงา"],
        "unit": "แผ่น",
        "initial_qty": 50000,
        "min_qty": 3000,
        "cost_per_unit": 4.5,
        "note": "เนื้อหลักของร้าน (กันน้ำ 100%)",
    },
    {
        "id": "stk-pp-clear",
        "code": "STK-002",
        "name": "สติ๊กเกอร์ PP ใส (A3+)",
        "category": "สติ๊กเกอร์",
        "material_match": ["ใส"],
        "unit": "แผ่น",
        "initial_qty": 5000,
        "min_qty": 500,
        "cost_per_unit": 5.0,
        "note": "สติ๊กเกอร์ใสกันน้ำ",
    },
    {
        "id": "stk-pp-matte",
        "code": "STK-003",
        "name": "สติ๊กเกอร์ PP ขาวด้าน (A3+)",
        "category": "สติ๊กเกอร์",
        "material_match": ["ขาวด้าน"],
        "unit": "แผ่น",
        "initial_qty": 3000,
        "min_qty": 400,
        "cost_per_unit": 4.8,
        "note": "สติ๊กเกอร์ขาวด้านกันน้ำ",
    },
    {
        "id": "stk-pvc-gloss",
        "code": "STK-004",
        "name": "สติ๊กเกอร์ PVC ขาวเงา (A3+)",
        "category": "สติ๊กเกอร์",
        "material_match": ["PVC ขาวเงา"],
        "unit": "แผ่น",
        "initial_qty": 2500,
        "min_qty": 300,
        "cost_per_unit": 6.5,
        "note": "เนื้อ PVC ยืดหยุ่นสูง",
    },
    {
        "id": "stk-pvc-matte",
        "code": "STK-005",
        "name": "สติ๊กเกอร์ PVC ขาวด้าน (A3+)",
        "category": "สติ๊กเกอร์",
        "material_match": ["PVC ขาวด้าน"],
        "unit": "แผ่น",
        "initial_qty": 1500,
        "min_qty": 200,
        "cost_per_unit": 6.8,
        "note": "เนื้อ PVC ขาวด้าน",
    },
    {
        "id": "stk-pvc-clear",
        "code": "STK-006",
        "name": "สติ๊กเกอร์ PVC ใส (A3+)",
        "category": "สติ๊กเกอร์",
        "material_match": ["PVC ใส"],
        "unit": "แผ่น",
        "initial_qty": 1500,
        "min_qty": 200,
        "cost_per_unit": 6.8,
        "note": "เนื้อ PVC ใส",
    },
    {
        "id": "stk-art-paper",
        "code": "STK-007",
        "name": "สติ๊กเกอร์กระดาษอาร์ต (A3+)",
        "category": "สติ๊กเกอร์",
        "material_match": ["กระดาษอาร์ต", "กระดาษ"],
        "unit": "แผ่น",
        "initial_qty": 2000,
        "min_qty": 300,
        "cost_per_unit": 2.8,
        "note": "สติ๊กเกอร์กระดาษ",
    },
    {
        "id": "stk-vinyl",
        "code": "STK-008",
        "name": "สติ๊กเกอร์ไวนิล",
        "category": "สติ๊กเกอร์",
        "material_match": ["ไวนิล"],
        "unit": "แผ่น",
        "initial_qty": 500,
        "min_qty": 100,
        "cost_per_unit": 12.0,
        "note": "งานป้าย/ไวนิล",
    },
    {
        "id": "pkg-bag-a3",
        "code": "PKG-001",
        "name": "ซองพลาสติกใสใส่สติ๊กเกอร์ A3+",
        "category": "บรรจุภัณฑ์",
        "material_match": ["__ORDER_COUNT__"],
        "unit": "ใบ",
        "initial_qty": 5000,
        "min_qty": 500,
        "cost_per_unit": 1.5,
        "note": "ตัดอัตโนมัติ 1 ใบต่อ 1 ออเดอร์จัดส่ง",
    },
    {
        "id": "pkg-board-a3",
        "code": "PKG-002",
        "name": "แผ่นกระดาษแข็งดามหลังกันยับ A3+",
        "category": "บรรจุภัณฑ์",
        "material_match": ["__ORDER_COUNT__"],
        "unit": "แผ่น",
        "initial_qty": 5000,
        "min_qty": 500,
        "cost_per_unit": 3.0,
        "note": "ตัดอัตโนมัติ 1 แผ่นต่อ 1 ออเดอร์จัดส่ง",
    },
    {
        "id": "pkg-outer-env",
        "code": "PKG-003",
        "name": "ซองไปรษณีย์พลาสติกกันน้ำ / กล่องพัสดุ",
        "category": "บรรจุภัณฑ์",
        "material_match": ["__ORDER_COUNT__"],
        "unit": "ชิ้น",
        "initial_qty": 5000,
        "min_qty": 500,
        "cost_per_unit": 2.5,
        "note": "ตัดอัตโนมัติ 1 ชิ้นต่อ 1 ออเดอร์จัดส่ง",
    },
    {
        "id": "pkg-tape",
        "code": "PKG-004",
        "name": "เทปกาวแพ็กพัสดุ",
        "category": "บรรจุภัณฑ์",
        "material_match": [],
        "unit": "ม้วน",
        "initial_qty": 120,
        "min_qty": 20,
        "cost_per_unit": 25.0,
        "note": "เบิกใช้ตามม้วนจริง",
    },
]

DEFAULT_USERS = [
    {
        "id": "usr-owner",
        "username": "admin",
        "password": "1234",
        "display_name": "👑 เจ้าของร้าน (ดู/แก้ไขได้ทุกหน้า)",
        "tabs": ["overview", "income", "expense", "stock", "customer", "adminboard"],
        "can_edit": True,
        "hide_money": False,
        "can_manage_users": True,
    },
    {
        "id": "usr-stock",
        "username": "stock",
        "password": "1234",
        "display_name": "📦 ฝ่ายผลิต / แพ็กส่ง / เช็คสต๊อก",
        "tabs": ["stock", "customer"],
        "can_edit": True,
        "hide_money": True,
        "can_manage_users": False,
    },
    {
        "id": "usr-viewer",
        "username": "viewer",
        "password": "1234",
        "display_name": "👀 พนักงาน (ดูอย่างเดียว - View Only)",
        "tabs": ["stock", "customer"],
        "can_edit": False,
        "hide_money": True,
        "can_manage_users": False,
    },
]

_LOCK = threading.Lock()


def _load_store() -> dict[str, Any]:
    default_store = {
        "manual_incomes": [],
        "expenses": [],
        "stock_items": DEFAULT_STOCK_ITEMS,
        "stock_movements": [],
        "order_overrides": {},
        "reorder_contacted": {},
        "users": DEFAULT_USERS,
        "last_sync_ts": 0.0,
    }
    alt_store = DATA_DIR / "store.json"
    target_path = STORE_PATH if STORE_PATH.exists() else (alt_store if alt_store.exists() else None)
    if target_path is None:
        _save_store(default_store)
        return default_store
    try:
        data = json.loads(target_path.read_text(encoding="utf-8"))
        for k, v in default_store.items():
            if k not in data:
                data[k] = v
        if not data.get("stock_items"):
            data["stock_items"] = DEFAULT_STOCK_ITEMS
        if not data.get("users"):
            data["users"] = DEFAULT_USERS
        return data
    except Exception:
        return default_store


def _save_store(data: dict[str, Any], sync_cloud: bool = True) -> None:
    if sync_cloud or not data.get("updated_ts"):
        data["updated_ts"] = int(time.time() * 1000)
        data["updated_at"] = dt.datetime.now(BKK).strftime("%Y-%m-%d %H:%M:%S")
    tmp_path = STORE_PATH.with_suffix(".tmp")
    tmp_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp_path.replace(STORE_PATH)
    if sync_cloud:
        try:
            _sync_store_with_cloud_worker_async(force_push=True)
        except Exception:
            pass
        try:
            _publish_cloud_state_async()
        except Exception:
            pass


def _norm_date(v: Any, fallback_month: int = 10, fallback_year: int = 2026) -> str | None:
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        d = v.date()
    elif isinstance(v, dt.date):
        d = v
    else:
        s = str(v).strip()
        if not s or s in ("**", "-", "None"):
            return None
        m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
        if m:
            d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        else:
            m2 = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", s)
            if not m2:
                return None
            day, mon, yr = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
            if yr > 2400:
                yr -= 543
            elif yr < 100:
                yr = 2026 if yr == 69 else (2000 + yr)
            try:
                d = dt.date(yr, mon, day)
            except Exception:
                return None
    # Fix Buddhist short year 69 parsed by Excel as 1969 -> 2026
    if 1965 <= d.year <= 1975:
        try:
            d = d.replace(year=d.year + 57)
        except ValueError:
            d = dt.date(d.year + 57, d.month, 28)
    elif d.year > 2400:
        try:
            d = d.replace(year=d.year - 543)
        except ValueError:
            pass
    return d.isoformat()


def _norm_time(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%H:%M")
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    s = str(v).strip()
    if not s or s in ("**", "-", "None"):
        return ""
    m = re.match(r"^(\d{1,2})[:.](\d{2})", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}"
    return s


def _parse_float(v: Any) -> float:
    if v is None or isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if not s or s in ("**", "-", "None"):
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def _classify_prep_status(designer: str, raw_print_time: Any) -> tuple[str, str]:
    """Return (status_code, status_label) from sheet columns R (คนทำไฟล์) and S (เวลาส่งปริ้น)."""
    des = str(designer or "").strip()
    if des in ("None", "-", "**"):
        des = ""
    if isinstance(raw_print_time, (dt.datetime, dt.date, dt.time)):
        if isinstance(raw_print_time, (dt.datetime, dt.date)):
            d_iso = _norm_date(raw_print_time) or ""
            return "printed", f"ส่งปริ้นแล้ว ({d_iso})" if d_iso else "ส่งปริ้นแล้ว"
        return "printed", f"ส่งปริ้นแล้ว ({raw_print_time.strftime('%H:%M')})"
    pt = str(raw_print_time or "").strip()
    if pt in ("None", "-", "**"):
        pt = ""
    if pt:
        if re.match(r"^\d{4}-\d{2}-\d{2}", pt):
            d_iso = _norm_date(pt) or pt[:10]
            return "printed", f"ส่งปริ้นแล้ว ({d_iso})"
        if re.match(r"^\d{1,2}[:.]\d{2}", pt):
            return "printed", f"ส่งปริ้นแล้ว ({pt})"
        if "ผ่าน" in pt:
            return "approved", f"แบบผ่านแล้ว ({pt})"
        if "รอตรวจ" in pt:
            return "review", "รอลูกค้าตรวจแบบ"
        if "แก้" in pt:
            return "revision", f"รอแก้แบบ ({pt})"
        return "in_progress", pt
    if des:
        return "designing", f"กำลังทำไฟล์ ({des})"
    return "waiting", "รอทำไฟล์"


def _norm_customer_key(fb: str, phone: str, recipient: str) -> str:
    ph = re.sub(r"\D+", "", str(phone or ""))
    if len(ph) >= 9:
        return f"tel:{ph[:10]}"
    f = re.sub(r"\s+", "", str(fb or "")).lower()
    if f and f not in ("-", "**", "none"):
        return f"fb:{f}"
    r = re.sub(r"\s+", "", str(recipient or "")).lower()
    return f"rec:{r}" if r else "unknown"


def sync_from_google_sheet(all_months: bool = True) -> dict[str, Any]:
    """Download and parse orders & transfers from Google Sheet (all monthly tabs)."""
    import openpyxl

    url = f"https://docs.google.com/spreadsheets/d/{GSHEET_ID}/export?format=xlsx"
    timeout = 45

    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw_bytes = resp.read()
    XLSX_CACHE_PATH.write_bytes(raw_bytes)

    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
    orders: list[dict[str, Any]] = []
    incomes: list[dict[str, Any]] = []

    _THAI_MONTH_MAP = {
        "ม.ค": "01", "ก.พ": "02", "มี.ค": "03", "เม.ย": "04",
        "พ.ค": "05", "มิ.ย": "06", "ก.ค": "07", "ส.ค": "08",
        "ก.ย": "09", "ต.ค": "10", "พ.ย": "11", "ธ.ค": "12",
    }

    def _infer_sheet_month(s_name: str) -> str:
        for th_m, mm in _THAI_MONTH_MAP.items():
            if th_m in s_name:
                return f"2026-{mm}"
        return ""

    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            sheet_month = _infer_sheet_month(sheet_name)
            rows_iter = ws.iter_rows(values_only=True)
            try:
                hdr_row = next(rows_iter)
            except StopIteration:
                continue
            lay = _resolve_sheet_layout(hdr_row)

            last_primary_order: dict[str, Any] | None = None
            last_valid_date: str | None = None

            for r_idx, row_vals in enumerate(rows_iter, start=2):
                def g(key: str) -> Any:
                    c = lay.get(key)
                    if not c or c - 1 >= len(row_vals):
                        return None
                    return row_vals[c - 1]

                fb = str(g("fb") or "").strip()
                job = str(g("job") or "").strip()
                if fb in ("None", "**"):
                    fb = ""
                if job in ("None", "**"):
                    job = ""

                raw_dep_amt = _parse_float(g("dep_amt"))
                buy_amt = _parse_float(g("buy_file"))
                dep_amt = raw_dep_amt + buy_amt
                full_amt = _parse_float(g("full_amt"))
                raw_dep_date = _norm_date(g("dep_date"))
                raw_full_date = _norm_date(g("full_date"))
                print_date = _norm_date(g("print_time"))

                dep_date = raw_dep_date
                full_date = raw_full_date
                if sheet_month:
                    q_fallback = (print_date if (print_date and print_date.startswith(sheet_month)) else f"{sheet_month}-01")
                    if dep_date and not dep_date.startswith(sheet_month):
                        dep_date = q_fallback
                    if full_date and not full_date.startswith(sheet_month):
                        full_date = q_fallback

                if full_date:
                    last_valid_date = full_date
                elif dep_date:
                    last_valid_date = dep_date

                if not fb and not job and dep_amt <= 0 and full_amt <= 0:
                    continue

                raw_seq = re.sub(r"[\s\u200b-\u200d\ufeff]+", "", str(g("seq") or ""))
                # แถวที่แอดมินลงมัดจำเองแล้วพิมพ์ ** ในช่องส่วนต่าง (แต่มีเลขยอดมัดจำ/ซื้อไฟล์จริง) ต้องนับเป็นแถวหลัก ไม่ใช่แถวย่อย
                is_sub_row = (
                    dep_amt <= 0
                    and full_amt <= 0
                    and (
                        raw_seq == "**"
                        or str(g("full_amt") or "").strip() == "**"
                        or str(g("dep_amt") or "").strip() == "**"
                        or str(g("buy_file") or "").strip() == "**"
                    )
                )

                dep_time = _norm_time(g("dep_time"))
                full_time = _norm_time(g("full_time"))
                paid_flag = str(g("paid") or "").strip().lower() in ("true", "1", "yes", "✓", "✔")
                note = str(g("note") or "").strip()
                if note == "None":
                    note = ""

                is_new_cust = str(g("new_cust") or "").strip().lower() in ("ai", "true", "1", "yes", "✓", "✔")
                is_cust_file = str(g("cust_file") or "").strip().lower() in ("true", "1", "yes", "✓", "✔", "ai")
                is_old_file = str(g("old_file") or "").strip().lower() in ("true", "1", "yes", "✓", "✔", "ai")
                if is_new_cust:
                    order_type = "ลูกค้าใหม่ (ออกแบบ)"
                    order_type_code = "new_cust"
                elif is_cust_file:
                    order_type = "ไฟล์ลูกค้า"
                    order_type_code = "cust_file"
                elif is_old_file:
                    order_type = "ไฟล์เก่า"
                    order_type_code = "old_file"
                else:
                    order_type = "ทั่วไป"
                    order_type_code = "other"

                dep_sales = str(g("dep_sales") or "").strip()
                if dep_sales in ("None", "**", "-"):
                    dep_sales = ""
                full_sales = str(g("full_sales") or "").strip()
                if full_sales in ("None", "**", "-"):
                    full_sales = ""
                sales = str(g("sales") or "").strip()
                if sales in ("None", "**", "-"):
                    sales = ""
                if not sales:
                    sales = full_sales or dep_sales
                if not dep_sales:
                    dep_sales = sales
                if not full_sales:
                    full_sales = sales

                channel = str(g("channel") or "").strip()
                if channel in ("None", "**", "-"):
                    channel = ""
                designer = str(g("designer") or "").strip()
                if designer in ("None", "**", "-"):
                    designer = ""
                prep_code, prep_label = _classify_prep_status(designer, g("print_time"))

                size_str = str(g("size") or "").strip()
                if size_str in ("None", "**", "-"):
                    size_str = ""
                sheets_num = _parse_float(g("sheets"))
                bonus_num = _parse_float(g("bonus"))
                qty_text = str(g("qty") or "").strip()
                if qty_text in ("None", "**", "-"):
                    qty_text = f"{int(sheets_num) if sheets_num.is_integer() else sheets_num} แผ่น" if sheets_num > 0 else ""

                material = str(g("material") or "").strip()
                if material in ("None", "**", "-", ""):
                    material = "ขาวเงา" if (sheets_num > 0 or bonus_num > 0 or job) else ""

                phone = str(g("phone") or "").strip()
                if phone in ("None", "**", "-"):
                    phone = ""
                recipient = str(g("recipient") or "").strip()
                if recipient in ("None", "**", "-"):
                    recipient = ""
                address = str(g("address") or "").strip()
                if address in ("None", "**", "-"):
                    address = ""
                st_code = str(g("st") or "").strip()
                if st_code in ("None", "**", "-"):
                    st_code = ""

                order_date = full_date or dep_date or last_valid_date or dt.date.today().isoformat()
                order_id = f"{sheet_name}:R{r_idx}"

                # Inherit customer phone/address/recipient from primary row if this is a '**' continuation row
                if is_sub_row and last_primary_order and (not fb or fb == last_primary_order["fb"]):
                    if not fb:
                        fb = last_primary_order["fb"]
                    if not phone:
                        phone = last_primary_order["phone"]
                    if not recipient:
                        recipient = last_primary_order["recipient"]
                    if not address:
                        address = last_primary_order["address"]
                    if not channel:
                        channel = last_primary_order["channel"]
                    if not sales:
                        sales = last_primary_order["sales"]
                    if not dep_sales:
                        dep_sales = last_primary_order.get("dep_sales") or sales
                    if not full_sales:
                        full_sales = last_primary_order.get("full_sales") or sales

                order_rec = {
                    "id": order_id,
                    "sheet_name": sheet_name,
                    "row": r_idx,
                    "seq": raw_seq if raw_seq not in ("None", "**") else "",
                    "is_sub_row": is_sub_row,
                    "date": order_date,
                    "dep_date": dep_date or "",
                    "dep_sales": dep_sales,
                    "dep_amt": dep_amt,
                    "buy_amt": buy_amt,
                    "dep_time": dep_time,
                    "full_date": full_date or "",
                    "full_sales": full_sales,
                    "full_amt": full_amt,
                    "full_time": full_time,
                    "total_amt": dep_amt + full_amt,
                    "paid": paid_flag,
                    "note": note,
                    "order_type": order_type,
                    "order_type_code": order_type_code,
                    "sales": sales,
                    "channel": channel,
                    "fb": fb,
                    "job": job,
                    "designer": designer,
                    "prep_status_code": prep_code,
                    "prep_status_label": prep_label,
                    "size": size_str,
                    "sheets": sheets_num,
                    "bonus": bonus_num,
                    "total_sheets": sheets_num + bonus_num,
                    "qty_text": qty_text,
                    "material": material,
                    "phone": phone,
                    "recipient": recipient,
                    "address": address,
                    "st_code": st_code,
                    "customer_key": _norm_customer_key(fb, phone, recipient),
                }
                orders.append(order_rec)
                if not is_sub_row and fb:
                    last_primary_order = order_rec

                # Generate transfer income records ("โอนเป็นหลัก")
                if dep_amt > 0:
                    dep_label = (
                        "โอนมัดจำ + ซื้อไฟล์"
                        if (raw_dep_amt > 0 and buy_amt > 0)
                        else ("ซื้อไฟล์" if buy_amt > 0 else "โอนมัดจำ")
                    )
                    incomes.append({
                        "id": f"inc-dep-{order_id}",
                        "source": "sheet",
                        "transfer_type": "deposit",
                        "transfer_type_label": dep_label,
                        "date": dep_date or order_date,
                        "time": dep_time,
                        "amount": dep_amt,
                        "method": "โอนเงิน",
                        "verified": paid_flag,
                        "fb": fb,
                        "recipient": recipient,
                        "job": job,
                        "channel": channel,
                        "sales": dep_sales or sales,
                        "order_id": order_id,
                        "row": r_idx,
                        "sheet_name": sheet_name,
                        "note": note,
                    })
                if full_amt > 0:
                    incomes.append({
                        "id": f"inc-full-{order_id}",
                        "source": "sheet",
                        "transfer_type": "full_or_balance",
                        "transfer_type_label": "โอนส่วนต่าง (มีมัดจำ)" if dep_amt > 0 else "โอนยอดเต็ม",
                        "date": full_date or order_date,
                        "time": full_time,
                        "amount": full_amt,
                        "method": "โอนเงิน",
                        "verified": paid_flag,
                        "fb": fb,
                        "recipient": recipient,
                        "job": job,
                        "channel": channel,
                        "sales": full_sales or sales,
                        "order_id": order_id,
                        "row": r_idx,
                        "sheet_name": sheet_name,
                        "note": note,
                    })
    finally:
        wb.close()

    cache_payload = {
        "synced_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "orders": orders,
        "incomes": incomes,
    }
    SHEET_CACHE_PATH.write_text(json.dumps(cache_payload, ensure_ascii=False), encoding="utf-8")
    return cache_payload


def sync_admin_page_sheet() -> dict[str, Any]:
    url = f"https://docs.google.com/spreadsheets/d/{GSHEET_ADMIN_ID}/export?format=csv&gid={GSHEET_ADMIN_OCT_GID}"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        raw_csv = resp.read().decode("utf-8", errors="replace")
    rows = list(csv.reader(io.StringIO(raw_csv)))

    def cell(r: list[str], idx: int) -> str:
        return r[idx].strip() if idx < len(r) else ""

    days_raw: dict[str, dict[str, Any]] = {}
    admin_offsets = [("จูน", 1), ("เอม", 42), ("ปอนด์", 83)]

    for r_idx in range(3, min(34, len(rows))):
        r = rows[r_idx]
        d_str = _norm_date(cell(r, 0), 10)
        if not d_str:
            continue
        day_admins: dict[str, dict[str, dict[str, float]]] = {}
        for adm, start_col in admin_offsets:
            adm_pages: dict[str, dict[str, float]] = {}
            for p_idx, p_name in enumerate(ADMIN_PAGES):
                c0 = start_col + p_idx * 5
                p_amt = _parse_float(cell(r, c0))
                p_cust = _parse_float(cell(r, c0 + 1))
                d_amt = _parse_float(cell(r, c0 + 2))
                d_cust = _parse_float(cell(r, c0 + 3))
                adm_pages[p_name] = {
                    "print_amt": p_amt,
                    "print_cust": int(p_cust),
                    "dep_amt": d_amt,
                    "dep_cust": int(d_cust),
                }
            day_admins[adm] = adm_pages
        # มาย (col 124 if any)
        mai_val = _parse_float(cell(r, 124))
        day_admins["มาย"] = {
            p_name: {
                "print_amt": mai_val if p_idx == 0 else 0.0,
                "print_cust": 1 if (p_idx == 0 and mai_val > 0) else 0,
                "dep_amt": 0.0,
                "dep_cust": 0,
            }
            for p_idx, p_name in enumerate(ADMIN_PAGES)
        }
        days_raw[d_str] = {"date": d_str, "admins": day_admins}

    # Parse Ad Spend table (rows 74..82)
    ad_spend: list[dict[str, Any]] = []
    for r_idx in range(74, min(85, len(rows))):
        r = rows[r_idx]
        p_name = re.sub(r"ู+", "ู", cell(r, 1)).strip()
        if not p_name or p_name == "เพจ":
            continue
        ad_spend.append({
            "page": p_name,
            "daily_budget": _parse_float(cell(r, 2)),
            "boost_pct": cell(r, 3),
            "adjusted_budget": _parse_float(cell(r, 4)) or _parse_float(cell(r, 2)),
            "boost_date": _norm_date(cell(r, 5), 10) if cell(r, 5) else "",
            "monthly_total": _parse_float(cell(r, 6)),
        })

    payload = {
        "synced_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "days": days_raw,
        "ad_spend": ad_spend,
    }
    ADMIN_CACHE_PATH.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    return payload


def get_cached_admin_sheet() -> dict[str, Any]:
    if ADMIN_CACHE_PATH.exists():
        try:
            return json.loads(ADMIN_CACHE_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    try:
        return sync_admin_page_sheet()
    except Exception:
        return {"synced_at": "", "days": {}, "ad_spend": []}


_EXPENSE_THAI_MONTHS = [
    "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.",
    "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค.",
]


def _infer_sheet_tab_from_date(d_str: str) -> str:
    m = re.match(r"^(\d{4})-(\d{2})", str(d_str or "").strip())
    if not m:
        today = dt.date.today()
        return f"{_EXPENSE_THAI_MONTHS[today.month - 1]}{str(today.year)[-2:]}"
    yr = int(m.group(1))
    mon = int(m.group(2))
    if 1 <= mon <= 12:
        return f"{_EXPENSE_THAI_MONTHS[mon - 1]}{str(yr)[-2:]}"
    return ""


def _infer_sheet_ym_from_tab(tab_name: str) -> str:
    s = str(tab_name or "").strip()
    yr_m = re.search(r"(\d{2})\s*$", s)
    yr = (2000 + int(yr_m.group(1))) if yr_m else 2026
    if yr > 2500:
        yr -= 543
    for idx, th in enumerate(_EXPENSE_THAI_MONTHS, start=1):
        if th.rstrip(".") in s:
            return f"{yr:04d}-{idx:02d}"
    return ""


def _infer_expense_category(title: str, vendor: str) -> str:
    txt = f"{title} {vendor}".lower()
    if any(k in txt for k in ("สติ๊กเกอร์", "กระดาษ", "pvc", "ไวนิล")):
        return "ค่าสติ๊กเกอร์/วัตถุดิบ"
    if any(k in txt for k in ("ริโก้", "ricoh", "หมึก", "ใบมีด", "อะไหล่", "หัวพิมพ์")):
        return "ค่าหมึกพิมพ์/อะไหล่"
    if any(k in txt for k in ("ซอง", "กล่อง", "บับเบิล", "เทป", "ถุงแก้ว", "บรรจุภัณฑ์", "กันกระแทก")):
        return "ค่าบรรจุภัณฑ์/ซอง/กล่อง"
    if any(k in txt for k in ("จัดส่ง", "ขนส่ง", "พัสดุ", "lalamove", "มายออเดอร์", "myorder")):
        return "ค่าขนส่ง/พัสดุ"
    if any(k in txt for k in ("ยิงแอด", "ค่าแอด", "facebook", "โฆษณา")):
        return "ค่าโฆษณาเพจ (Ads)"
    if any(k in txt for k in ("เงินเดือน", "ค่าแรง", "คอมมิช", "เบี้ยขยัน", "ประกันสังคม")):
        return "เงินเดือน/ค่าแรง/คอมมิชชัน"
    if any(k in txt for k in ("ค่าน้ำ", "ค่าไฟ", "อินเทอร์เน็ต", "เน็ท", "ais", "การไฟฟ้า", "ประปา")):
        return "ค่าน้ำ/ค่าไฟ/อินเทอร์เน็ต"
    return "อื่นๆ"


def _clean_sheet_str(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = str(v).strip()
    return "" if s in ("None", "-") else s


def _normalize_expense_record(raw: dict[str, Any]) -> dict[str, Any]:
    rec = dict(raw)
    bill_d = str(rec.get("bill_date") or rec.get("date") or "").strip()
    acct_d = str(rec.get("date") or bill_d or dt.date.today().isoformat()).strip()
    if not bill_d:
        bill_d = acct_d
    rec["date"] = acct_d
    rec["bill_date"] = bill_d
    rec["sheet_tab"] = str(rec.get("sheet_tab") or "").strip() or _infer_sheet_tab_from_date(acct_d)
    rec["seq"] = _clean_sheet_str(rec.get("seq"))
    rec["doc_no"] = _clean_sheet_str(rec.get("doc_no"))
    rec["tax_inv_date"] = str(rec.get("tax_inv_date") or "").strip()
    rec["tax_inv_no"] = _clean_sheet_str(rec.get("tax_inv_no"))
    rec["tax_id"] = _clean_sheet_str(rec.get("tax_id"))
    rec["branch"] = _clean_sheet_str(rec.get("branch"))
    rec["vendor"] = str(rec.get("vendor") or "").strip()
    rec["title"] = str(rec.get("title") or "").strip()

    amt = _parse_float(rec.get("amount"))
    before_vat = _parse_float(rec.get("price_before_vat"))
    vat_7 = _parse_float(rec.get("vat_7"))
    wht = _parse_float(rec.get("wht"))
    if before_vat <= 0 and amt > 0 and vat_7 == 0 and wht == 0:
        before_vat = amt
    if amt <= 0 and before_vat > 0:
        amt = round(before_vat + vat_7 - wht, 4)

    rec["price_before_vat"] = round(before_vat, 4)
    rec["vat_7"] = round(vat_7, 4)
    rec["wht"] = round(wht, 4)
    rec["amount"] = round(amt, 4)

    status = str(rec.get("status") or "paid").strip()
    rec["status"] = status
    if status == "paid":
        rec["paid_amount"] = rec["amount"]
    elif status == "creditor":
        rec["paid_amount"] = 0.0
    else:
        rec["paid_amount"] = round(_parse_float(rec.get("paid_amount")), 4)

    cat = str(rec.get("category") or "").strip()
    rec["category"] = cat if cat else _infer_expense_category(rec["title"], rec["vendor"])
    rec["due_date"] = str(rec.get("due_date") or "").strip()
    rec["payment_method"] = str(rec.get("payment_method") or "โอนเงิน").strip()
    rec["note"] = str(rec.get("note") or "").strip()
    rec["source"] = str(rec.get("source") or "manual").strip()
    return rec


def sync_expense_sheet() -> dict[str, Any]:
    """Download and parse 13-column monthly expense tabs from Google Sheet."""
    import openpyxl

    url = f"https://docs.google.com/spreadsheets/d/{GSHEET_EXPENSE_ID}/export?format=xlsx"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=35) as resp:
        raw_bytes = resp.read()

    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    expenses: list[dict[str, Any]] = []
    tabs: list[str] = list(wb.sheetnames)
    try:
        for sn in wb.sheetnames:
            ws = wb[sn]
            sheet_ym = _infer_sheet_ym_from_tab(sn)
            all_rows = list(ws.iter_rows(values_only=True))
            hdr_idx = 1  # Default 0-based index 1 (Row 2)
            col_map = {
                "seq": 0,
                "date": 1,
                "doc_no": 2,
                "tax_inv_date": 3,
                "tax_inv_no": 4,
                "tax_id": 5,
                "branch": 6,
                "vendor": 7,
                "title": 8,
                "price_before_vat": 9,
                "vat_7": 10,
                "wht": 11,
                "amount": 12,
            }
            for probe_i in range(min(5, len(all_rows))):
                r_probe = all_rows[probe_i]
                joined = " ".join(str(c or "") for c in r_probe[:15])
                if "ลำดับ" in joined and ("รายการ" in joined or "ชื่อร้าน" in joined):
                    hdr_idx = probe_i
                    date_seen = 0
                    for c_i, raw_h in enumerate(r_probe[:20]):
                        h = re.sub(r"\s+", "", str(raw_h or ""))
                        if not h:
                            continue
                        if h == "ลำดับ":
                            col_map["seq"] = c_i
                        elif h == "วันที่":
                            if date_seen == 0:
                                col_map["date"] = c_i
                            date_seen += 1
                        elif h == "เลขที่":
                            col_map["doc_no"] = c_i
                        elif "วันที่ใบกำกับ" in h:
                            col_map["tax_inv_date"] = c_i
                        elif "เลขที่ใบกำกับ" in h:
                            col_map["tax_inv_no"] = c_i
                        elif "รหัสเสียภาษี" in h or "เลขผู้เสียภาษี" in h:
                            col_map["tax_id"] = c_i
                        elif h == "สาขา":
                            col_map["branch"] = c_i
                        elif "ชื่อร้าน" in h or "ร้านค้า" in h:
                            col_map["vendor"] = c_i
                        elif h == "รายการ":
                            col_map["title"] = c_i
                        elif "ก่อนvat" in h.lower() or "ราคาก่อน" in h:
                            col_map["price_before_vat"] = c_i
                        elif "vat" in h.lower():
                            col_map["vat_7"] = c_i
                        elif "หักณ" in h:
                            col_map["wht"] = c_i
                        elif "ราคาสุทธิ" in h or "ยอดสุทธิ" in h:
                            col_map["amount"] = c_i
                    break

            for r_idx0 in range(hdr_idx + 1, len(all_rows)):
                row = all_rows[r_idx0]
                row_num = r_idx0 + 1

                def gv(k: str) -> Any:
                    ci = col_map[k]
                    return row[ci] if ci < len(row) else None

                seq_s = _clean_sheet_str(gv("seq"))
                if seq_s.lower() in ("total", "รวม", "รวมทั้งสิ้น"):
                    continue
                vendor_s = _clean_sheet_str(gv("vendor"))
                title_s = _clean_sheet_str(gv("title"))
                before_vat = _parse_float(gv("price_before_vat"))
                vat_7 = _parse_float(gv("vat_7"))
                wht = _parse_float(gv("wht"))
                net_amt = _parse_float(gv("amount"))
                if not vendor_s and not title_s and before_vat <= 0 and net_amt <= 0:
                    continue

                bill_date = _norm_date(gv("date")) or (f"{sheet_ym}-01" if sheet_ym else dt.date.today().isoformat())
                acct_date = bill_date
                if sheet_ym and not bill_date.startswith(sheet_ym):
                    acct_date = f"{sheet_ym}-01"
                tax_inv_date = _norm_date(gv("tax_inv_date")) or ""

                rec = _normalize_expense_record({
                    "id": f"exp-gs-{sn}-R{row_num}",
                    "source": "gsheet",
                    "sheet_tab": sn,
                    "row": row_num,
                    "seq": seq_s,
                    "date": acct_date,
                    "bill_date": bill_date,
                    "doc_no": _clean_sheet_str(gv("doc_no")),
                    "tax_inv_date": tax_inv_date,
                    "tax_inv_no": _clean_sheet_str(gv("tax_inv_no")),
                    "tax_id": _clean_sheet_str(gv("tax_id")),
                    "branch": _clean_sheet_str(gv("branch")),
                    "vendor": vendor_s,
                    "title": title_s,
                    "price_before_vat": before_vat,
                    "vat_7": vat_7,
                    "wht": wht,
                    "amount": net_amt if net_amt > 0 else (before_vat + vat_7 - wht),
                    "status": "paid",
                    "payment_method": "โอนเงิน",
                })
                expenses.append(rec)
    finally:
        wb.close()

    payload = {
        "synced_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "tabs": tabs,
        "expenses": expenses,
    }
    EXPENSE_CACHE_PATH.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    return payload


def get_cached_expense_sheet() -> dict[str, Any]:
    if EXPENSE_CACHE_PATH.exists():
        try:
            return json.loads(EXPENSE_CACHE_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    try:
        return sync_expense_sheet()
    except Exception:
        return {"synced_at": "", "tabs": [], "expenses": []}


def _map_sales_to_admin(sales_str: str) -> str:
    s = str(sales_str or "").strip()
    if "จูน" in s:
        return "จูน"
    if "เอม" in s:
        return "เอม"
    if "ปอนด์" in s:
        return "ปอนด์"
    if any(k in s for k in ("มาย", "มิ้น", "ยีน", "ST")):
        return "มาย"
    return "จูน" if s else ""


def _map_channel_to_page(channel_str: str) -> str:
    ch = str(channel_str or "").strip().lower()
    if not ch:
        return ""
    if "st" in ch or "มาย" in ch:
        return "STprint"
    if "plp" in ch:
        return "PLP"
    if "โรงงาน" in ch:
        return "โรงงานสติ๊กเกอร์25"
    if "ถูกดีจริง" in ch:
        return "ถูกดีจริง"
    if "ถูกเว้ย" in ch:
        return "ถูกเว้ย25"
    if "ฉลาก25" in ch:
        return "ฉลาก25"
    if "พิมพ์สวย" in ch:
        return "พิมพ์สวย"
    if "ปริ้นฉลาก" in ch:
        return "ปริ้นฉลาก"
    return "STprint"


def build_admin_board_state(store: dict[str, Any], orders: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    raw = get_cached_admin_sheet()
    days_map: dict[str, Any] = {}

    # 1. Calculate daily Admin & Page stats 100% directly from main queue sheet (ลงคิวจากแอดมิน💰2026)
    auto_days: dict[str, dict[str, dict[str, dict[str, float]]]] = {}

    def _ensure_auto_cell(d_s: str, adm_s: str, pg_s: str) -> dict[str, float]:
        d_rec = auto_days.setdefault(d_s, {})
        a_rec = d_rec.setdefault(adm_s, {
            p: {"print_amt": 0.0, "print_cust": 0, "dep_amt": 0.0, "dep_cust": 0}
            for p in ADMIN_PAGES
        })
        return a_rec.setdefault(pg_s, {"print_amt": 0.0, "print_cust": 0, "dep_amt": 0.0, "dep_cust": 0})

    for o in (orders or []):
        f_amt = float(o.get("full_amt") or 0.0)
        d_amt = float(o.get("dep_amt") or 0.0)
        if f_amt <= 0 and d_amt <= 0:
            continue
        adm_default = _map_sales_to_admin(str(o.get("sales") or "")) or "จูน"
        adm_dep = _map_sales_to_admin(str(o.get("dep_sales") or o.get("sales") or "")) or adm_default
        adm_full = _map_sales_to_admin(str(o.get("full_sales") or o.get("sales") or "")) or adm_default
        pg = _map_channel_to_page(str(o.get("channel") or "")) or "STprint"
        is_sub = bool(o.get("is_sub_row"))
        f_date = str(o.get("full_date") or o.get("date") or "")[:10]
        d_date = str(o.get("dep_date") or o.get("date") or "")[:10]

        if f_amt > 0 and f_date:
            c = _ensure_auto_cell(f_date, adm_full, pg)
            c["print_amt"] += f_amt
            if not is_sub:
                c["print_cust"] += 1

        if d_amt > 0 and d_date:
            c = _ensure_auto_cell(d_date, adm_dep, pg)
            c["dep_amt"] += d_amt
            if not is_sub:
                c["dep_cust"] += 1

    for d_str, adm_dict in auto_days.items():
        day_rec = days_map.setdefault(d_str, {"date": d_str, "admins": {}})
        for adm, pg_dict in adm_dict.items():
            adm_rec = day_rec["admins"].setdefault(adm, {})
            for p_name, auto_v in pg_dict.items():
                adm_rec[p_name] = {
                    "print_amt": round(float(auto_v["print_amt"]), 2),
                    "print_cust": int(auto_v["print_cust"]),
                    "dep_amt": round(float(auto_v["dep_amt"]), 2),
                    "dep_cust": int(auto_v["dep_cust"]),
                }

    overrides: dict[str, Any] = store.get("admin_daily_overrides") or {}

    # Merge manual overrides
    for d_str, adm_map in overrides.items():
        day_rec = days_map.setdefault(d_str, {"date": d_str, "admins": {}})
        for adm, pages_override in (adm_map or {}).items():
            adm_rec = day_rec["admins"].setdefault(adm, {})
            for p_name, vals in (pages_override or {}).items():
                adm_rec[p_name] = {
                    "print_amt": _parse_float(vals.get("print_amt")),
                    "print_cust": int(_parse_float(vals.get("print_cust"))),
                    "dep_amt": _parse_float(vals.get("dep_amt")),
                    "dep_cust": int(_parse_float(vals.get("dep_cust"))),
                }

    # Build sorted daily list with candlestick & stacked bar metrics
    daily_list: list[dict[str, Any]] = []
    admin_totals: dict[str, dict[str, float]] = {
        a: {"print_amt": 0.0, "print_cust": 0, "dep_amt": 0.0, "dep_cust": 0, "total_amt": 0.0}
        for a in ADMIN_NAMES
    }
    page_totals: dict[str, dict[str, float]] = {
        p: {"print_amt": 0.0, "print_cust": 0, "dep_amt": 0.0, "dep_cust": 0, "total_amt": 0.0}
        for p in ADMIN_PAGES
    }

    prev_close = 0.0
    for d_str in sorted(days_map.keys()):
        d_obj = days_map[d_str]
        admins_data = d_obj.get("admins") or {}
        by_admin: dict[str, dict[str, float]] = {}
        by_page: dict[str, dict[str, float]] = {
            p: {"print_amt": 0.0, "print_cust": 0, "dep_amt": 0.0, "dep_cust": 0, "total_amt": 0.0}
            for p in ADMIN_PAGES
        }
        day_print = 0.0
        day_dep = 0.0
        day_print_cust = 0
        day_dep_cust = 0

        for adm in ADMIN_NAMES:
            p_map = admins_data.get(adm) or {}
            a_p_amt = 0.0
            a_p_cust = 0
            a_d_amt = 0.0
            a_d_cust = 0
            for p_name in ADMIN_PAGES:
                cell_v = p_map.get(p_name) or {}
                pa = float(cell_v.get("print_amt") or 0.0)
                pc = int(cell_v.get("print_cust") or 0)
                da = float(cell_v.get("dep_amt") or 0.0)
                dc = int(cell_v.get("dep_cust") or 0)
                a_p_amt += pa
                a_p_cust += pc
                a_d_amt += da
                a_d_cust += dc
                by_page[p_name]["print_amt"] += pa
                by_page[p_name]["print_cust"] += pc
                by_page[p_name]["dep_amt"] += da
                by_page[p_name]["dep_cust"] += dc
                by_page[p_name]["total_amt"] += pa + da
                page_totals[p_name]["print_amt"] += pa
                page_totals[p_name]["print_cust"] += pc
                page_totals[p_name]["dep_amt"] += da
                page_totals[p_name]["dep_cust"] += dc
                page_totals[p_name]["total_amt"] += pa + da

            a_tot = a_p_amt + a_d_amt
            by_admin[adm] = {
                "print_amt": a_p_amt,
                "print_cust": a_p_cust,
                "dep_amt": a_d_amt,
                "dep_cust": a_d_cust,
                "total_amt": a_tot,
                "pages": p_map,
            }
            admin_totals[adm]["print_amt"] += a_p_amt
            admin_totals[adm]["print_cust"] += a_p_cust
            admin_totals[adm]["dep_amt"] += a_d_amt
            admin_totals[adm]["dep_cust"] += a_d_cust
            admin_totals[adm]["total_amt"] += a_tot
            day_print += a_p_amt
            day_dep += a_d_amt
            day_print_cust += a_p_cust
            day_dep_cust += a_d_cust

        day_total = day_print + day_dep
        open_v = prev_close if prev_close > 0 else (day_print if day_total > 0 else 0.0)
        close_v = day_total
        high_v = max(open_v, close_v) + (day_dep if day_total > 0 else 0.0)
        low_v = min(open_v, close_v, day_print) if day_total > 0 else 0.0
        bullish = close_v >= open_v
        if day_total > 0:
            prev_close = close_v

        daily_list.append({
            "date": d_str,
            "print_amt": day_print,
            "print_cust": day_print_cust,
            "dep_amt": day_dep,
            "dep_cust": day_dep_cust,
            "total_amt": day_total,
            "open": open_v,
            "close": close_v,
            "high": high_v,
            "low": low_v,
            "bullish": bullish,
            "by_admin": by_admin,
            "by_page": by_page,
        })

    ad_spend_list = [dict(x) for x in (raw.get("ad_spend") or [])]
    if not ad_spend_list:
        ad_spend_list = [
            {
                "page": p,
                "daily_budget": 0.0,
                "boost_pct": "",
                "adjusted_budget": 0.0,
                "boost_date": "",
                "monthly_total": 0.0,
            }
            for p in ADMIN_PAGES
        ]
    raw_ad_overrides = store.get("ad_spend_overrides") or {}
    ad_overrides: dict[str, dict[str, Any]] = {}
    for rk, rv in raw_ad_overrides.items():
        nk = re.sub(r"ู+", "ู", str(rk or "")).strip()
        if not nk or not isinstance(rv, dict):
            continue
        nv = dict(rv)
        nv["page"] = nk
        # Prefer canonical key over typo key if both existed
        if nk not in ad_overrides or rk == nk:
            ad_overrides[nk] = nv
    cur_ym = dt.date.today().strftime("%Y-%m")
    active_dates = [
        d["date"]
        for d in daily_list
        if d["total_amt"] > 0 and str(d.get("date") or "").startswith(cur_ym)
    ]
    if not active_dates:
        active_dates = [f"{cur_ym}-{day:02d}" for day in range(1, dt.date.today().day + 1)]
    seen_ad_pages: set[str] = set()
    dedup_ad_spend: list[dict[str, Any]] = []
    for item in ad_spend_list:
        p_key = re.sub(r"ู+", "ู", str(item.get("page") or "")).strip()
        if not p_key or p_key in seen_ad_pages:
            continue
        item["page"] = p_key
        seen_ad_pages.add(p_key)
        ov = ad_overrides.get(p_key)
        if not ov and p_key == "พิมพ์สวยการพิมพ์":
            ov = ad_overrides.get("พิมพ์สวย")
        elif not ov and p_key == "พิมพ์สวย":
            ov = ad_overrides.get("พิมพ์สวยการพิมพ์")
        if ov:
            item.update(ov)
            item["page"] = p_key
        if ov or not item.get("monthly_total"):
            base_b = float(item.get("daily_budget") or 0.0)
            adj_b = float(item.get("adjusted_budget") or base_b)
            b_date = str(item.get("boost_date") or "").strip()
            tot_ad = 0.0
            for d_s in active_dates:
                if b_date and d_s >= b_date:
                    tot_ad += adj_b
                else:
                    tot_ad += base_b
            item["monthly_total"] = round(tot_ad, 2)
        dedup_ad_spend.append(item)
    ad_spend_list = dedup_ad_spend
    for p_key, ov in ad_overrides.items():
        if p_key not in seen_ad_pages and not (
            p_key in ("พิมพ์สวย", "พิมพ์สวยการพิมพ์")
            and ("พิมพ์สวย" in seen_ad_pages or "พิมพ์สวยการพิมพ์" in seen_ad_pages)
        ):
            item = dict(ov)
            item["page"] = p_key
            base_b = float(item.get("daily_budget") or 0.0)
            adj_b = float(item.get("adjusted_budget") or base_b)
            b_date = str(item.get("boost_date") or "").strip()
            tot_ad = sum(adj_b if (b_date and d_s >= b_date) else base_b for d_s in active_dates)
            item["monthly_total"] = round(tot_ad, 2)
            seen_ad_pages.add(p_key)
            ad_spend_list.append(item)

    return {
        "synced_at": raw.get("synced_at") or "",
        "sheet_id": GSHEET_ADMIN_ID,
        "pages": ADMIN_PAGES,
        "admins": ADMIN_NAMES,
        "daily": daily_list,
        "admin_totals": admin_totals,
        "page_totals": page_totals,
        "ad_spend": ad_spend_list,
    }


def _ws_eval_js_cdp(ws_url: str, expression: str, timeout: float = 4.0) -> Any:
    parsed = urllib.parse.urlparse(ws_url)
    host = parsed.hostname or "127.0.0.1"
    port = parsed.port or MYORDER_CDP_PORT
    path = parsed.path or "/"
    sock = socket.create_connection((host, port), timeout=timeout)
    try:
        key = base64.b64encode(os.urandom(16)).decode("ascii")
        handshake = (
            f"GET {path} HTTP/1.1\r\n"
            f"Host: {host}:{port}\r\n"
            "Upgrade: websocket\r\n"
            "Connection: Upgrade\r\n"
            f"Sec-WebSocket-Key: {key}\r\n"
            "Sec-WebSocket-Version: 13\r\n\r\n"
        )
        sock.sendall(handshake.encode("ascii"))
        buf = b""
        while b"\r\n\r\n" not in buf:
            chunk = sock.recv(4096)
            if not chunk:
                return None
            buf += chunk
        leftover = buf[buf.index(b"\r\n\r\n") + 4 :]
        payload_bytes = json.dumps(
            {
                "id": 1,
                "method": "Runtime.evaluate",
                "params": {"expression": expression, "returnByValue": True, "awaitPromise": True},
            }
        ).encode("utf-8")
        mask_key = os.urandom(4)
        masked = bytes(b ^ mask_key[i % 4] for i, b in enumerate(payload_bytes))
        length = len(payload_bytes)
        if length < 126:
            header = struct.pack("!BB", 0x81, 0x80 | length)
        elif length < 65536:
            header = struct.pack("!BBH", 0x81, 0x80 | 126, length)
        else:
            header = struct.pack("!BBQ", 0x81, 0x80 | 127, length)
        sock.sendall(header + mask_key + masked)

        def recv_exact(n: int) -> bytes:
            nonlocal leftover
            while len(leftover) < n:
                c = sock.recv(65536)
                if not c:
                    raise RuntimeError("EOF")
                leftover += c
            out = leftover[:n]
            leftover = leftover[n:]
            return out

        while True:
            b1, b2 = recv_exact(2)
            opcode = b1 & 0x0F
            is_masked = bool(b2 & 0x80)
            flen = b2 & 0x7F
            if flen == 126:
                (flen,) = struct.unpack("!H", recv_exact(2))
            elif flen == 127:
                (flen,) = struct.unpack("!Q", recv_exact(8))
            mkey = recv_exact(4) if is_masked else b""
            fdata = recv_exact(flen)
            if is_masked:
                fdata = bytes(b ^ mkey[i % 4] for i, b in enumerate(fdata))
            if opcode == 0x8:
                return None
            if opcode == 0x9:
                sock.sendall(struct.pack("!BB", 0x8A, 0x80) + os.urandom(4))
                continue
            if opcode == 0x1:
                msg = json.loads(fdata.decode("utf-8", errors="replace"))
                if msg.get("id") == 1:
                    return ((msg.get("result") or {}).get("result") or {}).get("value")
    finally:
        try:
            sock.close()
        except Exception:
            pass


def _get_myorder_access_token() -> str:
    # 1. Try reading live accessToken from Chrome CDP (port 9225)
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{MYORDER_CDP_PORT}/json")
        with urllib.request.urlopen(req, timeout=2.0) as resp:
            tabs = json.loads(resp.read().decode("utf-8"))
        ws_url = next(
            (
                t.get("webSocketDebuggerUrl")
                for t in tabs
                if t.get("type") == "page" and "myorder.ai" in str(t.get("url") or "") and t.get("webSocketDebuggerUrl")
            ),
            None,
        )
        if ws_url:
            tok = str(_ws_eval_js_cdp(ws_url, "localStorage.getItem('accessToken') || ''") or "").strip()
            if tok:
                try:
                    MYORDER_TOKEN_PATH.write_text(tok, encoding="utf-8")
                except Exception:
                    pass
                return tok
    except Exception:
        pass

    # 2. Fallback to cached token file
    if MYORDER_TOKEN_PATH.exists():
        try:
            tok = MYORDER_TOKEN_PATH.read_text(encoding="utf-8").strip()
            if tok:
                return tok
        except Exception:
            pass

    # 3. Fallback to scanning myorder-bot Chrome Local Storage LevelDB
    try:
        ldb_dir = BASE_DIR.parent / "myorder-bot" / "data" / "chrome-profile" / "Default" / "Local Storage" / "leveldb"
        if ldb_dir.exists():
            files = sorted(ldb_dir.glob("*.*"), key=lambda f: f.stat().st_mtime, reverse=True)
            for f in files:
                if f.suffix.lower() not in (".log", ".ldb"):
                    continue
                raw = f.read_bytes()
                hits = re.findall(rb"eyJ[A-Za-z0-9_-]{20,}\.eyJ[A-Za-z0-9_-]{20,}\.[A-Za-z0-9_-]{20,}", raw)
                if hits:
                    tok = hits[-1].decode("ascii", errors="ignore")
                    MYORDER_TOKEN_PATH.write_text(tok, encoding="utf-8")
                    return tok
    except Exception:
        pass
    return ""


def _map_myorder_carrier(raw_express: str) -> str:
    s = str(raw_express or "").strip().upper()
    if "THAI_POST" in s or "THAIPOST" in s or "EMS" in s:
        return "ไปรษณีย์ไทย"
    if "FLASH" in s:
        return "Flash Express"
    if "J&T" in s or "JANDT" in s or "JT" in s:
        return "J&T Express"
    if "KERRY" in s or "KEX" in s:
        return "Kerry Express"
    if "SHOPEE" in s or "SPX" in s:
        return "SPX Express"
    if "DHL" in s:
        return "DHL"
    if "NINJA" in s:
        return "Ninja Van"
    return raw_express or "ไปรษณีย์ไทย"


def _normalize_myorder_record(x: dict[str, Any], is_pending: bool = False) -> dict[str, Any]:
    cd = x.get("customerData") or {}
    ex = x.get("express") or {}
    raw_date = str(x.get("date") or x.get("createdAt") or "").strip()
    bkk_date = ""
    if raw_date:
        try:
            dt_utc = dt.datetime.fromisoformat(raw_date.replace("Z", "+00:00"))
            bkk_date = (dt_utc + dt.timedelta(hours=7)).strftime("%Y-%m-%d")
        except Exception:
            bkk_date = raw_date[:10]

    tel_digits = re.sub(r"\D+", "", str(cd.get("tel") or ""))
    if tel_digits.startswith("66") and len(tel_digits) >= 11:
        tel_digits = "0" + tel_digits[2:]
    tel = tel_digits[:10] if len(tel_digits) >= 9 else ""

    cname = str(cd.get("customerName") or "").strip()
    comment = str(cd.get("comment") or "").strip()
    tracking_no = str(ex.get("trackingNumber") or "").strip()
    carrier = _map_myorder_carrier(str(ex.get("expressName") or "")) if (ex.get("expressName") or tracking_no) else ""
    is_printed = bool(ex.get("isPrinted"))
    picked_up = bool(ex.get("pickedUpTimestamp"))

    st_obj = ex.get("shippingState") or {}
    state_code = str(st_obj.get("state") or "").strip()
    state_text = str(st_obj.get("stateText") or "").strip()

    loc_list = ex.get("shippingLocalStatus") or []
    last_step = ""
    last_step_time = ""
    if isinstance(loc_list, list) and loc_list:
        last_item = loc_list[-1] if isinstance(loc_list[-1], dict) else {}
        last_step = str(last_item.get("stateText") or "").strip()
        raw_ep = last_item.get("stateDate")
        if isinstance(raw_ep, (int, float)) and raw_ep > 0:
            try:
                ep_sec = float(raw_ep) / 1000.0 if raw_ep > 1e11 else float(raw_ep)
                dt_step = dt.datetime.fromtimestamp(ep_sec, dt.timezone(dt.timedelta(hours=7)))
                last_step_time = dt_step.strftime("%d/%m %H:%M")
            except Exception:
                pass

    if is_pending and not tracking_no:
        shipping_status = "ready_to_pack"
        myorder_badge = "📦 เปิดบิล MyOrder (รอออกเลข)"
    elif state_code in ("4", "6", "7") or "รับพัสดุ" in state_text or "นำจ่ายถึงผู้รับแล้ว" in last_step:
        shipping_status = "delivered"
        myorder_badge = "✅ รับพัสดุแล้ว (MyOrder)"
    elif state_code in ("5", "8", "9", "10", "11", "12") or any(
        w in state_text for w in ("ปัญหา", "ตีกลับ", "ไม่สำเร็จ", "ยกเลิก", "สูญหาย", "เสียหาย")
    ):
        shipping_status = "issue"
        myorder_badge = f"⚠️ {state_text or 'พัสดุมีปัญหา'} (MyOrder)"
    elif state_code == "3" or "ปลายทาง" in state_text or "ปลายทาง" in last_step:
        shipping_status = "shipped"
        myorder_badge = "🚚 ถึงสาขาปลายทาง (MyOrder)"
    elif state_code in ("1", "2") or last_step or picked_up:
        shipping_status = "shipped"
        myorder_badge = f"🚚 {state_text or 'กำลังขนส่ง'} (MyOrder)"
    elif tracking_no:
        shipping_status = "shipped" if is_printed else "packed"
        myorder_badge = "🖨️ พิมพ์ใบส่งของแล้ว (MyOrder)" if is_printed else "🏷️ ออกเลขพัสดุแล้ว (MyOrder)"
    else:
        shipping_status = "ready_to_pack"
        myorder_badge = "📦 รอออกเลขพัสดุ (MyOrder)"

    return {
        "myorder_id": str(x.get("_id") or ""),
        "date": bkk_date,
        "customer_name": cname,
        "tel": tel,
        "comment": comment,
        "carrier": carrier,
        "tracking_no": tracking_no,
        "is_printed": is_printed,
        "state_code": state_code,
        "state_text": state_text,
        "last_step": last_step,
        "last_step_time": last_step_time,
        "shipping_status": shipping_status,
        "myorder_badge": myorder_badge,
    }


def sync_myorder_shipping() -> dict[str, Any]:
    """Fetch complete & pending orders with tracking numbers and live courier states from MyOrder API."""
    tok = _get_myorder_access_token()
    if not tok:
        raise RuntimeError("ไม่พบโทเคนล็อกอิน MyOrder (กรุณาเปิดหน้า MyOrder ใน Chrome พอร์ต 9225)")

    headers = {
        "Authorization": f"Bearer {tok}",
        "Content-Type": "application/json",
        "Accept": "application/json, text/plain, */*",
        "Origin": "https://www.myorder.ai",
        "Referer": "https://www.myorder.ai/",
        "User-Agent": MYORDER_USER_AGENT,
    }

    normalized_orders: list[dict[str, Any]] = []
    seen_ids: set[str] = set()

    # 1. Fetch pending orders (คำสั่งซื้อรอดำเนินการ)
    try:
        req_p = urllib.request.Request(
            f"{MYORDER_OM_BASE}/order-management/pending/filter",
            data=json.dumps({"teamId": MYORDER_TEAM_ID, "type": "ALL", "page": 1, "limit": 200}).encode("utf-8"),
            method="POST",
            headers=headers,
        )
        with urllib.request.urlopen(req_p, timeout=15) as r:
            dp = json.loads(r.read().decode("utf-8"))
            rows_p = (dp.get("data") or {}).get("datas") or dp.get("datas") or []
            for x in rows_p:
                rec = _normalize_myorder_record(x, is_pending=True)
                mid = rec["myorder_id"]
                if mid and mid not in seen_ids:
                    seen_ids.add(mid)
                    normalized_orders.append(rec)
    except Exception:
        pass

    # 2. Fetch completed/shipped orders (คำสั่งซื้อรอจัดส่ง / ออกเลขพัสดุแล้ว)
    start_dt = (dt.date.today() - dt.timedelta(days=45)).isoformat() + "T00:00:00.000Z"
    end_dt = (dt.date.today() + dt.timedelta(days=2)).isoformat() + "T23:59:59.999Z"
    for pg in (1, 2, 3):
        payload = {
            "teamId": MYORDER_TEAM_ID,
            "type": "ALL",
            "page": pg,
            "limit": 800,
            "startDate": start_dt,
            "endDate": end_dt,
        }
        req_c = urllib.request.Request(
            f"{MYORDER_OM_BASE}/order-management/complete/filter",
            data=json.dumps(payload).encode("utf-8"),
            method="POST",
            headers=headers,
        )
        with urllib.request.urlopen(req_c, timeout=20) as r:
            dc = json.loads(r.read().decode("utf-8"))
            rows_c = (dc.get("data") or {}).get("datas") or dc.get("datas") or []
            if not rows_c:
                break
            for x in rows_c:
                rec = _normalize_myorder_record(x, is_pending=False)
                mid = rec["myorder_id"]
                if mid and mid not in seen_ids:
                    seen_ids.add(mid)
                    normalized_orders.append(rec)
            if len(rows_c) < 800:
                break

    cache_payload = {
        "synced_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "orders": normalized_orders,
    }
    MYORDER_CACHE_PATH.write_text(json.dumps(cache_payload, ensure_ascii=False), encoding="utf-8")
    return cache_payload


def get_cached_myorder_shipping() -> dict[str, Any]:
    if MYORDER_CACHE_PATH.exists():
        try:
            return json.loads(MYORDER_CACHE_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    try:
        return sync_myorder_shipping()
    except Exception as e:
        return {"synced_at": f"ยังไม่เชื่อมต่อ ({e})", "orders": []}


def _clean_match_str(s: str) -> str:
    return re.sub(r"[\s\-_•🔹()+]+", "", str(s or "")).lower()


def get_cached_sheet_data() -> dict[str, Any]:
    if SHEET_CACHE_PATH.exists():
        try:
            return json.loads(SHEET_CACHE_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    try:
        return sync_from_google_sheet(all_months=False)
    except Exception as e:
        return {"synced_at": f"ดึงข้อมูลไม่สำเร็จ ({e})", "orders": [], "incomes": []}


_META_ADS_LOCK = threading.Lock()
_THAI_MONTHS_SHORT = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]


def _empty_meta_ad_spend(err: str = "") -> dict[str, Any]:
    return {
        "synced_at": err or "",
        "synced_ts": 0.0,
        "year": dt.datetime.now(BKK).year,
        "months": [],
        "keys": [],
        "series": {},
        "grand_total": 0,
    }


def get_cached_meta_ad_spend() -> dict[str, Any]:
    if META_ADS_CACHE_PATH.exists():
        try:
            data = json.loads(META_ADS_CACHE_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict) and "series" in data:
                return data
        except Exception:
            pass
    return _empty_meta_ad_spend()


META_CHANNEL_TO_ERP_AD_PAGE: dict[str, str] = {
    "เพจ ST": "STprint",
    "เพจ PLP": "PLP",
    "เพจ ถูกดีจริง": "ถูกดีจริง",
    "เพจ โรงงาน25": "โรงงานสติ๊กเกอร์25",
    "เพจ ถูกเว้ย25": "ถูกเว้ย25",
    "พิมพ์สวยการพิมพ์": "พิมพ์สวยการพิมพ์",
    "เพจ ฉลาก25": "ฉลาก25",
    "ปริ้นฉลาก": "ปริ้นฉลาก",
}


def _auto_sync_ad_spend_overrides_from_meta(
    live_pages: list[dict[str, Any]],
    synced_at: str,
    today_str: str,
) -> bool:
    """Auto-sync ERP daily ad budget table (`ad_spend_overrides`) from live Meta active campaign budgets."""
    if not live_pages:
        return False
    live_map: dict[str, tuple[float, int]] = {}
    for lp in live_pages:
        ch = str(lp.get("channel") or "").strip()
        erp_page = META_CHANNEL_TO_ERP_AD_PAGE.get(ch)
        if not erp_page:
            continue
        live_map[erp_page] = (
            round(float(lp.get("active_daily_budget") or 0.0), 2),
            int(lp.get("active_campaigns") or 0),
        )
    if not live_map:
        return False

    changed = False
    with _LOCK:
        store = _load_store()
        ad_ov = store.setdefault("ad_spend_overrides", {})
        for erp_page, (new_bud, active_cnt) in live_map.items():
            cur = dict(ad_ov.get(erp_page) or {"page": erp_page})
            cur_base = float(cur.get("daily_budget") or 0.0)
            cur_adj_raw = cur.get("adjusted_budget")
            prev_adj = float(cur_adj_raw) if cur_adj_raw is not None else cur_base
            # If previous record stored daily_budget>0 with adjusted_budget=0 unintentionally, treat prev_adj cleanly
            if prev_adj == 0.0 and cur_base > 0.0 and str(cur.get("boost_pct") or "").upper() != "PAUSED":
                prev_adj = cur_base

            if abs(new_bud - prev_adj) >= 0.5:
                if new_bud <= 0.0:
                    cur["daily_budget"] = 0.0
                    cur["boost_pct"] = "PAUSED"
                    cur["adjusted_budget"] = 0.0
                    cur["boost_date"] = today_str
                elif prev_adj <= 0.0:
                    cur["daily_budget"] = new_bud
                    cur["boost_pct"] = "ACTIVE"
                    cur["adjusted_budget"] = new_bud
                    cur["boost_date"] = today_str
                else:
                    pct = round((new_bud - prev_adj) / prev_adj * 100.0)
                    if abs(pct) >= 1:
                        cur["daily_budget"] = round(prev_adj, 2)
                        cur["boost_pct"] = f"+{pct}%" if pct > 0 else f"{pct}%"
                        cur["adjusted_budget"] = new_bud
                        cur["boost_date"] = today_str
                    else:
                        # Minor <1% rounding alignment (e.g. 761.87 -> 760.00): keep original boost_date
                        if not str(cur.get("boost_pct") or "").strip():
                            cur["daily_budget"] = new_bud
                        cur["adjusted_budget"] = new_bud
                changed = True

            if cur.get("meta_synced_at") != synced_at or cur.get("meta_active_campaigns") != active_cnt:
                cur["meta_synced_at"] = synced_at
                cur["meta_active_campaigns"] = active_cnt
                cur["auto_synced"] = True
                changed = True
            cur["page"] = erp_page
            ad_ov[erp_page] = cur

        if changed:
            _save_store(store)
    return changed


def sync_meta_ad_spend(year: int | None = None, force: bool = False) -> dict[str, Any]:
    """Pull daily Meta Marketing API spend across all managed ad accounts and aggregate monthly OHLC + totals per Page."""
    import sqlite3

    cached = get_cached_meta_ad_spend()
    now_ts = time.time()
    if not force and cached.get("series") and (now_ts - float(cached.get("synced_ts") or 0)) < META_ADS_SYNC_INTERVAL_SEC:
        return cached

    if not _META_ADS_LOCK.acquire(blocking=force):
        return cached
    try:
        tok = os.environ.get("META_ACCESS_TOKEN", "").strip()
        api_ver = os.environ.get("META_API_VERSION", "").strip() or "v26.0"
        accounts: list[dict[str, Any]] = []
        mappings: list[dict[str, Any]] = []

        if META_ADS_STUDIO_DB.exists():
            conn = sqlite3.connect(str(META_ADS_STUDIO_DB), timeout=10)
            conn.row_factory = sqlite3.Row
            try:
                tok_row = conn.execute("SELECT value FROM app_settings WHERE key='meta_access_token'").fetchone()
                ver_row = conn.execute("SELECT value FROM app_settings WHERE key='meta_api_version'").fetchone()
                accounts = [dict(r) for r in conn.execute("SELECT id, name FROM ad_accounts ORDER BY id").fetchall()]
                mappings = [
                    dict(r)
                    for r in conn.execute(
                        "SELECT channel_name, ad_account_match, campaign_keywords, is_fallback, priority "
                        "FROM sheet_channel_mappings ORDER BY priority ASC"
                    ).fetchall()
                ]
            finally:
                conn.close()
            if not tok and tok_row:
                tok = str(tok_row["value"] or "").strip()
            if ver_row and str(ver_row["value"] or "").strip():
                api_ver = str(ver_row["value"]).strip()
            # Persist token-free account & channel mapping config for 24/7 Cloud Sync
            if accounts:
                try:
                    cfg_payload = {"api_version": api_ver, "accounts": accounts, "mappings": mappings}
                    cfg_tmp = META_ACCOUNTS_CONFIG_PATH.with_suffix(".tmp")
                    cfg_tmp.write_text(json.dumps(cfg_payload, ensure_ascii=False, indent=2), encoding="utf-8")
                    cfg_tmp.replace(META_ACCOUNTS_CONFIG_PATH)
                except Exception:
                    pass
        elif META_ACCOUNTS_CONFIG_PATH.exists():
            try:
                cfg_data = json.loads(META_ACCOUNTS_CONFIG_PATH.read_text(encoding="utf-8"))
                accounts = list(cfg_data.get("accounts") or [])
                mappings = list(cfg_data.get("mappings") or [])
                if cfg_data.get("api_version"):
                    api_ver = str(cfg_data["api_version"]).strip()
            except Exception:
                pass

        if not tok or not accounts:
            return cached if cached.get("series") else _empty_meta_ad_spend("ยังไม่ได้ตั้งค่า Meta Token / บัญชีโฆษณา")

        def _map_channel(acc_name: str, camp_name: str) -> str:
            c_low = (camp_name or "").lower()
            a_low = (acc_name or "").lower()
            fallback = acc_name
            for m in mappings:
                if (m.get("ad_account_match") or "").lower() != a_low:
                    continue
                if m.get("is_fallback"):
                    fallback = m.get("channel_name") or fallback
                kws = [k.strip().lower() for k in (m.get("campaign_keywords") or "").split(",") if k.strip()]
                if kws and any(k in c_low for k in kws):
                    return m.get("channel_name") or fallback
            return fallback

        now_bkk = dt.datetime.now(BKK)
        today_str = now_bkk.date().isoformat()
        target_year = int(year or now_bkk.year)
        end_date = today_str if target_year == now_bkk.year else f"{target_year}-12-31"
        mid_date = f"{target_year}-06-30"
        chunks: list[tuple[str, str]] = []
        if end_date <= mid_date:
            chunks.append((f"{target_year}-01-01", end_date))
        else:
            chunks.append((f"{target_year}-01-01", mid_date))
            chunks.append((f"{target_year}-07-01", end_date))

        api_base = f"https://graph.facebook.com/{api_ver}"
        daily_spend: dict[str, dict[str, float]] = {}
        daily_total: dict[str, float] = {}

        for acc in accounts:
            aid = str(acc.get("id") or "").strip()
            aname = str(acc.get("name") or "").strip()
            if not aid:
                continue
            for s_dt, e_dt in chunks:
                qs = urllib.parse.urlencode(
                    {
                        "access_token": tok,
                        "level": "campaign",
                        "time_increment": 1,
                        "time_range": json.dumps({"since": s_dt, "until": e_dt}),
                        "fields": "campaign_name,spend,date_start",
                        "limit": 500,
                    }
                )
                next_url: str | None = f"{api_base}/{aid}/insights?{qs}"
                while next_url:
                    req = urllib.request.Request(next_url, headers={"User-Agent": "stprint-erp/1.0"})
                    with urllib.request.urlopen(req, timeout=45) as resp:
                        d = json.loads(resp.read().decode("utf-8"))
                    if "error" in d:
                        break
                    for item in d.get("data") or []:
                        sp = float(item.get("spend") or 0)
                        d_str = str(item.get("date_start") or "")[:10]
                        if sp <= 0 or not d_str:
                            continue
                        ch = _map_channel(aname, str(item.get("campaign_name") or ""))
                        ch_map = daily_spend.setdefault(ch, {})
                        ch_map[d_str] = ch_map.get(d_str, 0.0) + sp
                        daily_total[d_str] = daily_total.get(d_str, 0.0) + sp
                    next_url = (d.get("paging") or {}).get("next")

        all_months = sorted({d_str[:7] for d_str in daily_total.keys()})
        cur_month_key = today_str[:7]
        month_labels: list[str] = []
        for mk in all_months:
            try:
                m_idx = int(mk.split("-")[1]) - 1
                lbl = _THAI_MONTHS_SHORT[m_idx]
            except Exception:
                lbl = mk
            if mk == cur_month_key and target_year == now_bkk.year:
                lbl += "*"
            month_labels.append(lbl)

        def _build_monthly(day_map: dict[str, float]) -> list[dict[str, Any] | None]:
            by_m: dict[str, list[tuple[str, float]]] = {}
            for d_str, sp in sorted(day_map.items()):
                if sp > 0:
                    by_m.setdefault(d_str[:7], []).append((d_str, sp))
            out: list[dict[str, Any] | None] = []
            for mk in all_months:
                pts = by_m.get(mk) or []
                if not pts:
                    out.append(None)
                    continue
                tot_all = sum(v for _, v in pts)
                is_partial = (mk == cur_month_key and target_year == now_bkk.year)
                full_pts = [(d_str, v) for d_str, v in pts if not (is_partial and d_str == today_str)]
                use_pts = full_pts if full_pts else pts
                vals = [v for _, v in use_pts]
                out.append(
                    {
                        "o": round(vals[0]),
                        "h": round(max(vals)),
                        "l": round(min(vals)),
                        "c": round(vals[-1]),
                        "t": round(tot_all),
                        "a": round(sum(vals) / len(vals)),
                        "d": len(use_pts),
                        "p": is_partial,
                    }
                )
            return out

        series: dict[str, list[dict[str, Any] | None]] = {"รวมทุกเพจ": _build_monthly(daily_total)}
        for ch in sorted(daily_spend.keys(), key=lambda c: -sum(daily_spend[c].values())):
            series[ch] = _build_monthly(daily_spend[ch])

        # Fetch live campaign statuses, daily budgets, today & last_7d spend/messages per account
        def _extract_msgs(actions: list[dict[str, Any]] | None) -> int:
            if not actions:
                return 0
            for target in (
                "onsite_conversion.messaging_conversation_started_7d",
                "onsite_conversion.messaging_first_reply",
                "onsite_conversion.total_messaging_connection",
            ):
                for act in actions:
                    if act.get("action_type") == target:
                        try:
                            return int(float(act.get("value") or 0))
                        except Exception:
                            return 0
            return 0

        def _fetch_insights_preset(aid_str: str, preset: str) -> dict[str, tuple[float, int]]:
            out_map: dict[str, tuple[float, int]] = {}
            try:
                qs_i = urllib.parse.urlencode(
                    {
                        "access_token": tok,
                        "level": "campaign",
                        "date_preset": preset,
                        "fields": "campaign_id,campaign_name,spend,actions",
                        "limit": 200,
                    }
                )
                req_i = urllib.request.Request(f"{api_base}/{aid_str}/insights?{qs_i}", headers={"User-Agent": "stprint-erp/1.0"})
                with urllib.request.urlopen(req_i, timeout=30) as resp_i:
                    di = json.loads(resp_i.read().decode("utf-8"))
                for row in di.get("data") or []:
                    cid_i = str(row.get("campaign_id") or "").strip()
                    if cid_i:
                        out_map[cid_i] = (float(row.get("spend") or 0.0), _extract_msgs(row.get("actions")))
            except Exception:
                pass
            return out_map

        live_campaigns: list[dict[str, Any]] = []
        page_agg: dict[str, dict[str, Any]] = {}
        for ch_k, day_m in daily_spend.items():
            mtd_sum = sum(v for d_k, v in day_m.items() if d_k.startswith(cur_month_key))
            page_agg[ch_k] = {
                "channel": ch_k,
                "active_campaigns": 0,
                "paused_campaigns": 0,
                "active_daily_budget": 0.0,
                "spend_today": 0.0,
                "msgs_today": 0,
                "spend_7d": 0.0,
                "msgs_7d": 0,
                "spend_mtd": round(mtd_sum, 2),
            }

        for acc in accounts:
            aid = str(acc.get("id") or "").strip()
            aname = str(acc.get("name") or "").strip()
            if not aid:
                continue
            today_map = _fetch_insights_preset(aid, "today")
            d7_map = _fetch_insights_preset(aid, "last_7d")
            try:
                qs_c = urllib.parse.urlencode(
                    {
                        "access_token": tok,
                        "fields": "id,name,status,effective_status,daily_budget,objective,adsets.limit(50){daily_budget,effective_status}",
                        "effective_status": json.dumps(["ACTIVE", "PAUSED", "CAMPAIGN_PAUSED", "IN_PROCESS", "WITH_ISSUES"]),
                        "limit": 100,
                    }
                )
                req_c = urllib.request.Request(f"{api_base}/{aid}/campaigns?{qs_c}", headers={"User-Agent": "stprint-erp/1.0"})
                with urllib.request.urlopen(req_c, timeout=30) as resp_c:
                    dc = json.loads(resp_c.read().decode("utf-8"))
                for camp in dc.get("data") or []:
                    cid = str(camp.get("id") or "").strip()
                    cname = str(camp.get("name") or "").strip()
                    eff_st = str(camp.get("effective_status") or camp.get("status") or "").upper()
                    c_budget = float(camp.get("daily_budget") or 0) / 100.0
                    adsets_data = ((camp.get("adsets") or {}).get("data")) or []
                    if c_budget <= 0 and adsets_data:
                        act_b = sum(
                            float(a.get("daily_budget") or 0) / 100.0
                            for a in adsets_data
                            if str(a.get("effective_status") or "").upper() == "ACTIVE"
                        )
                        c_budget = act_b if act_b > 0 else sum(float(a.get("daily_budget") or 0) / 100.0 for a in adsets_data)
                    sp_today, msgs_today = today_map.get(cid, (0.0, 0))
                    sp_7d, msgs_7d = d7_map.get(cid, (0.0, 0))
                    is_active = eff_st == "ACTIVE"
                    if not is_active and sp_7d <= 0 and sp_today <= 0:
                        continue
                    ch = _map_channel(aname, cname)
                    rec_c = {
                        "id": cid,
                        "account": aname,
                        "channel": ch,
                        "name": cname,
                        "status": eff_st,
                        "daily_budget": round(c_budget, 2),
                        "spend_today": round(sp_today, 2),
                        "msgs_today": msgs_today,
                        "spend_7d": round(sp_7d, 2),
                        "msgs_7d": msgs_7d,
                        "cost_per_msg_7d": round(sp_7d / msgs_7d, 1) if msgs_7d > 0 else 0.0,
                    }
                    live_campaigns.append(rec_c)
                    pa = page_agg.setdefault(
                        ch,
                        {
                            "channel": ch,
                            "active_campaigns": 0,
                            "paused_campaigns": 0,
                            "active_daily_budget": 0.0,
                            "spend_today": 0.0,
                            "msgs_today": 0,
                            "spend_7d": 0.0,
                            "msgs_7d": 0,
                            "spend_mtd": 0.0,
                        },
                    )
                    if is_active:
                        pa["active_campaigns"] += 1
                        pa["active_daily_budget"] += c_budget
                    else:
                        pa["paused_campaigns"] += 1
                    pa["spend_today"] += sp_today
                    pa["msgs_today"] += msgs_today
                    pa["spend_7d"] += sp_7d
                    pa["msgs_7d"] += msgs_7d
            except Exception:
                pass

        live_campaigns.sort(key=lambda x: (0 if x["status"] == "ACTIVE" else 1, -x["spend_7d"], -x["daily_budget"]))
        live_pages: list[dict[str, Any]] = []
        for pa in page_agg.values():
            pa["active_daily_budget"] = round(pa["active_daily_budget"], 2)
            pa["spend_today"] = round(pa["spend_today"], 2)
            pa["spend_7d"] = round(pa["spend_7d"], 2)
            pa["cost_per_msg_7d"] = round(pa["spend_7d"] / pa["msgs_7d"], 1) if pa["msgs_7d"] > 0 else 0.0
            live_pages.append(pa)
        live_pages.sort(key=lambda x: (-x["active_daily_budget"], -x["spend_7d"], -x["spend_mtd"]))

        payload = {
            "synced_at": now_bkk.strftime("%d/%m/%Y %H:%M"),
            "synced_ts": now_ts,
            "year": target_year,
            "year_th": target_year + 543,
            "today": today_str,
            "months": month_labels,
            "keys": all_months,
            "series": series,
            "grand_total": round(sum(daily_total.values())),
            "live_campaigns": live_campaigns,
            "live_pages": live_pages,
        }
        tmp_path = META_ADS_CACHE_PATH.with_suffix(".tmp")
        tmp_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp_path.replace(META_ADS_CACHE_PATH)
        try:
            _auto_sync_ad_spend_overrides_from_meta(live_pages, payload["synced_at"], today_str)
        except Exception:
            pass
        return payload
    except Exception as e:
        return cached if cached.get("series") else _empty_meta_ad_spend(f"ดึงค่าแอด Meta ไม่สำเร็จ ({e})")
    finally:
        _META_ADS_LOCK.release()


def build_full_state() -> dict[str, Any]:
    with _LOCK:
        store = _load_store()
    sheet_data = get_cached_sheet_data()
    myorder_data = get_cached_myorder_shipping()
    overrides = store.get("order_overrides") or {}

    # Build fast lookup indices for MyOrder orders
    mo_list = myorder_data.get("orders") or []
    mo_by_tel: dict[str, list[dict[str, Any]]] = {}
    mo_by_name: dict[str, list[dict[str, Any]]] = {}
    mo_by_job: dict[str, list[dict[str, Any]]] = {}
    for m in mo_list:
        t = str(m.get("tel") or "")
        if len(t) >= 9:
            mo_by_tel.setdefault(t[:10], []).append(m)
        cn = _clean_match_str(m.get("customer_name") or "")
        if len(cn) >= 2:
            mo_by_name.setdefault(cn, []).append(m)
        cm = _clean_match_str(m.get("comment") or "")
        if len(cm) >= 3:
            mo_by_job.setdefault(cm, []).append(m)

    def find_best_myorder(o_rec: dict[str, Any]) -> dict[str, Any] | None:
        # Deposit-only row without full payment, phone, or printed status should not prematurely claim a shipment
        is_deposit_only = (
            float(o_rec.get("dep_amt") or 0) > 0
            and float(o_rec.get("full_amt") or 0) <= 0
            and not o_rec.get("is_sub_row")
            and not o_rec.get("phone")
            and o_rec.get("prep_status_code") != "printed"
        )
        if is_deposit_only:
            return None

        tel_d = re.sub(r"\D+", "", str(o_rec.get("phone") or ""))
        if tel_d.startswith("66") and len(tel_d) >= 11:
            tel_d = "0" + tel_d[2:]
        tel_key = tel_d[:10] if len(tel_d) >= 9 else ""
        rec_key = _clean_match_str(o_rec.get("recipient") or "")
        fb_key = _clean_match_str(o_rec.get("fb") or "")
        job_key = _clean_match_str(o_rec.get("job") or "")

        candidates: list[dict[str, Any]] = []
        seen_c: set[str] = set()
        for src in (
            mo_by_tel.get(tel_key, []) if tel_key else [],
            mo_by_name.get(rec_key, []) if len(rec_key) >= 2 else [],
            mo_by_name.get(fb_key, []) if len(fb_key) >= 2 else [],
            mo_by_job.get(job_key, []) if len(job_key) >= 3 else [],
        ):
            for c in src:
                cid = c.get("myorder_id") or id(c)
                if cid not in seen_c:
                    seen_c.add(cid)
                    candidates.append(c)
        if not candidates:
            return None

        o_dt: dt.date | None = None
        try:
            o_dt = dt.date.fromisoformat(str(o_rec.get("date") or "")[:10])
        except Exception:
            pass

        best_c: dict[str, Any] | None = None
        best_score = -1e9
        for c in candidates:
            score = 0.0
            if tel_key and c.get("tel") == tel_key:
                score += 100.0
            c_name = _clean_match_str(c.get("customer_name") or "")
            if rec_key and c_name and (rec_key == c_name or rec_key in c_name or c_name in rec_key):
                score += 60.0
            elif fb_key and c_name and (fb_key == c_name or fb_key in c_name or c_name in fb_key):
                score += 50.0
            c_job = _clean_match_str(c.get("comment") or "")
            if job_key and c_job and (job_key == c_job or job_key in c_job or c_job in job_key):
                score += 80.0
            if o_dt and c.get("date"):
                try:
                    c_dt = dt.date.fromisoformat(str(c["date"])[:10])
                    diff_days = (c_dt - o_dt).days
                    # Usually shipped 0 to 5 days after order date
                    if -2 <= diff_days <= 7:
                        score += 40.0 - abs(diff_days) * 3.0
                    else:
                        score -= abs(diff_days) * 4.0
                except Exception:
                    pass
            if c.get("tracking_no"):
                score += 10.0
            if score > best_score:
                best_score = score
                best_c = c
        return best_c if best_score >= 40.0 else None

    orders: list[dict[str, Any]] = []
    myorder_matched_count = 0
    for o in sheet_data.get("orders", []):
        oc = dict(o)
        ov = overrides.get(oc["id"]) or {}
        mo = find_best_myorder(oc)
        if mo:
            myorder_matched_count += 1
            oc["myorder_matched"] = True
            oc["myorder_id"] = mo.get("myorder_id") or ""
            oc["myorder_badge"] = mo.get("myorder_badge") or ""
            oc["myorder_state_text"] = mo.get("state_text") or ""
            oc["myorder_step"] = mo.get("last_step") or ""
            oc["myorder_step_time"] = mo.get("last_step_time") or ""
            default_ship_status = mo.get("shipping_status") or "shipped"
            default_tracking = mo.get("tracking_no") or ""
            default_carrier = mo.get("carrier") or ""
            if not oc.get("phone") and mo.get("tel"):
                oc["phone"] = mo["tel"]
            if not oc.get("recipient") and mo.get("customer_name"):
                oc["recipient"] = mo["customer_name"]
        else:
            oc["myorder_matched"] = False
            oc["myorder_id"] = ""
            oc["myorder_badge"] = ""
            oc["myorder_state_text"] = ""
            oc["myorder_step"] = ""
            oc["myorder_step_time"] = ""
            default_ship_status = "ready_to_pack" if oc["prep_status_code"] == "printed" else "waiting_prod"
            default_tracking = ""
            default_carrier = ""

        oc["shipping_status"] = ov.get("shipping_status") or default_ship_status
        oc["tracking_no"] = ov.get("tracking_no") or default_tracking
        oc["carrier"] = ov.get("carrier") or default_carrier
        if ov.get("prep_status_override"):
            oc["prep_status_code"] = ov["prep_status_override"]
            oc["prep_status_label"] = ov.get("prep_status_label") or oc["prep_status_label"]
        if ov.get("admin_note"):
            oc["admin_note"] = ov["admin_note"]
        else:
            oc["admin_note"] = ""
        orders.append(oc)

    # Combine sheet transfer incomes + manual incomes
    manual_incomes = store.get("manual_incomes") or []
    all_incomes = list(sheet_data.get("incomes", [])) + list(manual_incomes)
    all_incomes.sort(key=lambda x: (str(x.get("date") or ""), str(x.get("time") or ""), int(x.get("row") or 0)), reverse=True)

    # Calculate stock usage from orders
    mat_sheets_used: dict[str, float] = {}
    primary_orders_count = 0
    for o in orders:
        if not o.get("is_sub_row") and (o.get("total_amt", 0) > 0 or o.get("total_sheets", 0) > 0):
            primary_orders_count += 1
        mat = str(o.get("material") or "").strip()
        sh = float(o.get("total_sheets") or 0.0)
        if mat and sh > 0:
            mat_sheets_used[mat] = mat_sheets_used.get(mat, 0.0) + sh

    movements = store.get("stock_movements") or []
    mov_by_item: dict[str, dict[str, float]] = {}
    for m in movements:
        iid = str(m.get("item_id") or "")
        mtype = str(m.get("type") or "in")
        qty = float(m.get("qty") or 0.0)
        rec = mov_by_item.setdefault(iid, {"in": 0.0, "out": 0.0})
        if mtype == "in":
            rec["in"] += qty
        else:
            rec["out"] += qty

    stock_items_computed: list[dict[str, Any]] = []
    for item in store.get("stock_items") or []:
        ic = dict(item)
        iid = ic["id"]
        init_q = float(ic.get("initial_qty") or 0.0)
        mv = mov_by_item.get(iid, {"in": 0.0, "out": 0.0})
        auto_used = 0.0
        for m_match in ic.get("material_match") or []:
            if m_match == "__ORDER_COUNT__":
                auto_used += float(primary_orders_count)
            else:
                auto_used += float(mat_sheets_used.get(m_match, 0.0))
        total_in = init_q + mv["in"]
        total_out = auto_used + mv["out"]
        remain = total_in - total_out
        ic["stock_in_added"] = mv["in"]
        ic["manual_out"] = mv["out"]
        ic["auto_used_from_orders"] = auto_used
        ic["total_used"] = total_out
        ic["remaining_qty"] = remain
        ic["low_stock"] = remain <= float(ic.get("min_qty") or 0.0)
        stock_items_computed.append(ic)

    # Build Customer CRM aggregation
    cust_map: dict[str, dict[str, Any]] = {}
    for o in orders:
        ckey = o.get("customer_key") or "unknown"
        if ckey == "unknown" and not o.get("fb"):
            continue
        o_ch_raw = re.sub(r"ู+", "ู", str(o.get("channel") or "").strip())
        o_ch = re.sub(r"^LINE\s+", "Line ", o_ch_raw) if o_ch_raw else ""
        o_date = str(o.get("date") or "")
        o_job = str(o.get("job") or "").strip()
        o_size = str(o.get("size") or "").strip()
        c = cust_map.get(ckey)
        if c is None:
            c = {
                "customer_key": ckey,
                "fb": o.get("fb") or o.get("recipient") or "ไม่ระบุชื่อ",
                "recipient": o.get("recipient") or "",
                "phone": o.get("phone") or "",
                "address": o.get("address") or "",
                "channel": o_ch,
                "sales": o.get("sales") or "",
                "order_count": 0,
                "design_count": 0,
                "total_deposit": 0.0,
                "total_full": 0.0,
                "total_spent": 0.0,
                "total_sheets": 0.0,
                "last_order_date": "",
                "last_job": o_job,
                "last_size": o_size,
                "orders": [],
            }
            cust_map[ckey] = c
        if o.get("fb") and (not c["fb"] or c["fb"] == "ไม่ระบุชื่อ"):
            c["fb"] = o["fb"]
        if o.get("recipient") and not c["recipient"]:
            c["recipient"] = o["recipient"]
        if o.get("phone") and not c["phone"]:
            c["phone"] = o["phone"]
        if o.get("address") and not c["address"]:
            c["address"] = o["address"]
        if o_ch and not c["channel"]:
            c["channel"] = o_ch
        if not o.get("is_sub_row"):
            c["order_count"] += 1
        c["design_count"] += 1
        c["total_deposit"] += float(o.get("dep_amt") or 0.0)
        c["total_full"] += float(o.get("full_amt") or 0.0)
        c["total_spent"] += float(o.get("total_amt") or 0.0)
        c["total_sheets"] += float(o.get("total_sheets") or 0.0)
        if o_date > c["last_order_date"]:
            c["last_order_date"] = o_date
            if o_ch:
                c["channel"] = o_ch
            if o_job:
                c["last_job"] = o_job
            if o_size:
                c["last_size"] = o_size
        elif o_date == c["last_order_date"]:
            if o_job and not c["last_job"]:
                c["last_job"] = o_job
            if o_size and not c["last_size"]:
                c["last_size"] = o_size
        elif o_job and not c["last_job"]:
            c["last_job"] = o_job
        c["orders"].append(o)

    customers = sorted(cust_map.values(), key=lambda x: (x["last_order_date"], x["total_spent"]), reverse=True)
    admin_board = build_admin_board_state(store, orders=orders)

    exp_sheet_data = get_cached_expense_sheet()
    deleted_exp_ids = set(store.get("deleted_expense_ids") or [])
    exp_by_id: dict[str, dict[str, Any]] = {}
    for gs_e in exp_sheet_data.get("expenses") or []:
        eid = str(gs_e.get("id") or "")
        if eid and eid not in deleted_exp_ids:
            exp_by_id[eid] = _normalize_expense_record(gs_e)
    for st_e in store.get("expenses") or []:
        eid = str(st_e.get("id") or "")
        if not eid or eid in deleted_exp_ids:
            continue
        # Skip legacy pre-13-column Oct 2026 imports if Oct 2026 Google Sheet rows are already loaded
        if (
            str(st_e.get("date") or "").startswith("2026-10")
            and "price_before_vat" not in st_e
            and "seq" not in st_e
            and any(x.get("sheet_tab") == "ต.ค.26" for x in exp_by_id.values())
        ):
            continue
        exp_by_id[eid] = _normalize_expense_record(st_e)

    def _exp_sort_key(x: dict[str, Any]) -> tuple[str, int, str]:
        sq = str(x.get("seq") or "").strip()
        sq_num = int(sq) if sq.isdigit() else 999999
        return (str(x.get("date") or ""), sq_num, str(x.get("bill_date") or ""))

    merged_expenses = sorted(exp_by_id.values(), key=_exp_sort_key)
    exp_tabs_seen: list[str] = []
    cur_tab = _infer_sheet_tab_from_date(dt.date.today().isoformat())
    for t in [cur_tab] + list(reversed(exp_sheet_data.get("tabs") or [])) + [str(x.get("sheet_tab") or "") for x in merged_expenses]:
        if t and t not in exp_tabs_seen:
            exp_tabs_seen.append(t)

    return {
        "synced_at": sheet_data.get("synced_at") or "",
        "expense_sheet_info": {
            "synced_at": exp_sheet_data.get("synced_at") or "",
            "tabs": exp_tabs_seen,
        },
        "myorder_info": {
            "synced_at": myorder_data.get("synced_at") or "",
            "total_orders": len(mo_list),
            "matched_count": myorder_matched_count,
        },
        "mobile_info": {
            "lan_url": f"http://{_get_lan_ip()}:{PORT}",
            "public_url": _PUBLIC_TUNNEL_URL,
            "permanent_url": PERMANENT_GATEWAY_URL,
        },
        "orders": orders,
        "incomes": all_incomes,
        "expenses": merged_expenses,
        "stock_items": stock_items_computed,
        "stock_movements": sorted(movements, key=lambda x: str(x.get("ts") or ""), reverse=True),
        "customers": customers,
        "reorder_contacted": store.get("reorder_contacted") or {},
        "material_breakdown": mat_sheets_used,
        "admin_board": admin_board,
        "meta_ad_spend": get_cached_meta_ad_spend(),
        "users": store.get("users") or DEFAULT_USERS,
    }


class DashboardHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt: str, *args: Any) -> None:
        return

    def _send_cors_headers(self) -> None:
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, Authorization")

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self._send_cors_headers()
        self.end_headers()

    def _send_json(self, data: Any, status: int = 200) -> None:
        raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self._send_cors_headers()
        self.end_headers()
        self.wfile.write(raw)

    def _read_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path in ("/", "/index.html"):
            html_path = BASE_DIR / "index.html"
            raw = html_path.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Cache-Control", "no-store")
            self._send_cors_headers()
            self.end_headers()
            self.wfile.write(raw)
            return

        if parsed.path == "/api/ping":
            self._send_json({"ok": True, "ts": time.time()})
            return

        if parsed.path == "/api/state":
            self._send_json(build_full_state())
            return

        self._send_json({"error": "Not found"}, status=404)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        body = self._read_body()

        if parsed.path == "/api/sync":
            all_months = bool(body.get("all_months"))
            try:
                sync_from_google_sheet(all_months=all_months)
                try:
                    sync_admin_page_sheet()
                except Exception:
                    pass
                try:
                    sync_expense_sheet()
                except Exception:
                    pass
                try:
                    sync_myorder_shipping()
                except Exception:
                    pass
                try:
                    sync_meta_ad_spend(force=False)
                except Exception:
                    pass
                self._send_json({"ok": True, "state": build_full_state()})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=500)
            return

        if parsed.path == "/api/meta_ads/sync":
            try:
                year_val = body.get("year")
                sync_meta_ad_spend(year=int(year_val) if year_val else None, force=True)
                _publish_cloud_state_async()
                self._send_json({"ok": True, "state": build_full_state()})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=500)
            return

        if parsed.path == "/api/expense/sync":
            try:
                sync_expense_sheet()
                self._send_json({"ok": True, "state": build_full_state()})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=500)
            return

        if parsed.path == "/api/myorder/sync":
            try:
                sync_myorder_shipping()
                self._send_json({"ok": True, "state": build_full_state()})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=500)
            return

        if parsed.path == "/api/income/add":
            with _LOCK:
                store = _load_store()
                rec = {
                    "id": "inc-man-" + uuid.uuid4().hex[:8],
                    "source": "manual",
                    "transfer_type": str(body.get("transfer_type") or "other"),
                    "transfer_type_label": str(body.get("transfer_type_label") or "รายรับโอนอื่นๆ"),
                    "date": str(body.get("date") or dt.date.today().isoformat()),
                    "time": str(body.get("time") or dt.datetime.now().strftime("%H:%M")),
                    "amount": _parse_float(body.get("amount")),
                    "method": str(body.get("method") or "โอนเงิน"),
                    "verified": True,
                    "fb": str(body.get("fb") or "").strip(),
                    "recipient": str(body.get("recipient") or "").strip(),
                    "job": str(body.get("job") or "").strip(),
                    "channel": str(body.get("channel") or "").strip(),
                    "sales": str(body.get("sales") or "").strip(),
                    "note": str(body.get("note") or "").strip(),
                }
                store.setdefault("manual_incomes", []).append(rec)
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/income/delete":
            inc_id = str(body.get("id") or "")
            with _LOCK:
                store = _load_store()
                store["manual_incomes"] = [x for x in store.get("manual_incomes", []) if x.get("id") != inc_id]
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/expense/save":
            with _LOCK:
                store = _load_store()
                exps = store.setdefault("expenses", [])
                exp_id = str(body.get("id") or "").strip()
                bill_date = str(body.get("bill_date") or body.get("date") or dt.date.today().isoformat()).strip()
                sheet_tab = str(body.get("sheet_tab") or "").strip() or _infer_sheet_tab_from_date(bill_date)
                acct_date = str(body.get("date") or bill_date).strip()
                sheet_ym = _infer_sheet_ym_from_tab(sheet_tab)
                if exp_id.startswith("exp-gs-") and sheet_ym and not bill_date.startswith(sheet_ym):
                    acct_date = f"{sheet_ym}-01"
                else:
                    acct_date = bill_date

                rec = _normalize_expense_record({
                    "id": exp_id or ("exp-" + uuid.uuid4().hex[:8]),
                    "source": "gsheet" if exp_id.startswith("exp-gs-") else "manual",
                    "sheet_tab": sheet_tab,
                    "seq": body.get("seq"),
                    "date": acct_date,
                    "bill_date": bill_date,
                    "doc_no": body.get("doc_no"),
                    "tax_inv_date": body.get("tax_inv_date"),
                    "tax_inv_no": body.get("tax_inv_no"),
                    "tax_id": body.get("tax_id"),
                    "branch": body.get("branch"),
                    "vendor": body.get("vendor"),
                    "title": body.get("title"),
                    "price_before_vat": body.get("price_before_vat"),
                    "vat_7": body.get("vat_7"),
                    "wht": body.get("wht"),
                    "amount": body.get("amount"),
                    "due_date": body.get("due_date"),
                    "category": body.get("category"),
                    "paid_amount": body.get("paid_amount"),
                    "status": body.get("status") or "paid",
                    "payment_method": body.get("payment_method") or "โอนเงิน",
                    "note": body.get("note"),
                })
                idx = next((i for i, x in enumerate(exps) if x.get("id") == rec["id"]), None)
                if idx is not None:
                    exps[idx] = rec
                else:
                    exps.append(rec)
                if exp_id and exp_id in (store.get("deleted_expense_ids") or []):
                    store["deleted_expense_ids"] = [x for x in store["deleted_expense_ids"] if x != exp_id]
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/expense/mark_paid":
            exp_id = str(body.get("id") or "")
            with _LOCK:
                store = _load_store()
                found = False
                for x in store.get("expenses", []):
                    if x.get("id") == exp_id:
                        x["status"] = "paid"
                        x["paid_amount"] = float(x.get("amount") or 0.0)
                        found = True
                if not found and exp_id.startswith("exp-gs-"):
                    gs_match = next((g for g in (get_cached_expense_sheet().get("expenses") or []) if g.get("id") == exp_id), None)
                    if gs_match:
                        cp = dict(gs_match)
                        cp["status"] = "paid"
                        cp["paid_amount"] = float(cp.get("amount") or 0.0)
                        store.setdefault("expenses", []).append(cp)
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/expense/delete":
            exp_id = str(body.get("id") or "")
            with _LOCK:
                store = _load_store()
                store["expenses"] = [x for x in store.get("expenses", []) if x.get("id") != exp_id]
                if exp_id.startswith("exp-gs-"):
                    del_list = store.setdefault("deleted_expense_ids", [])
                    if exp_id not in del_list:
                        del_list.append(exp_id)
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/stock/item/save":
            with _LOCK:
                store = _load_store()
                items = store.setdefault("stock_items", [])
                iid = str(body.get("id") or "").strip()
                existing = next((x for x in items if x.get("id") == iid), None)
                rec = {
                    "id": iid or ("stk-" + uuid.uuid4().hex[:8]),
                    "code": str(body.get("code") or "STK-NEW").strip(),
                    "name": str(body.get("name") or "").strip(),
                    "category": str(body.get("category") or "สติ๊กเกอร์").strip(),
                    "material_match": existing.get("material_match", []) if existing else (
                        [str(body.get("material_key")).strip()] if body.get("material_key") else []
                    ),
                    "unit": str(body.get("unit") or "แผ่น").strip(),
                    "initial_qty": _parse_float(body.get("initial_qty")),
                    "min_qty": _parse_float(body.get("min_qty")),
                    "cost_per_unit": _parse_float(body.get("cost_per_unit")),
                    "note": str(body.get("note") or "").strip(),
                }
                if existing:
                    idx = items.index(existing)
                    items[idx] = rec
                else:
                    items.append(rec)
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/stock/movement":
            mtype = str(body.get("type") or "in")
            iid = str(body.get("item_id") or "")
            qty = _parse_float(body.get("qty"))
            if mtype == "set_balance":
                curr_state = build_full_state()
                curr_item = next((x for x in curr_state.get("stock_items", []) if x.get("id") == iid), None)
                with _LOCK:
                    store = _load_store()
                    item = next((x for x in store.get("stock_items", []) if x.get("id") == iid), None)
                    if item and curr_item:
                        auto_u = float(curr_item.get("auto_used_from_orders") or 0.0)
                        mv_in = float(curr_item.get("stock_in_added") or 0.0)
                        mv_out = float(curr_item.get("manual_out") or 0.0)
                        item["initial_qty"] = qty + auto_u + mv_out - mv_in
                        mov = {
                            "id": "mov-" + uuid.uuid4().hex[:8],
                            "ts": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "date": str(body.get("date") or dt.date.today().isoformat()),
                            "item_id": iid,
                            "item_name": item.get("name") or iid,
                            "type": "set_balance",
                            "qty": 0.0,
                            "note": f"ตั้งยอดคงเหลือจริงตามนับสต๊อก = {int(qty):,} {item.get('unit','')} ({str(body.get('note') or '').strip()})".strip(" ()"),
                        }
                        store.setdefault("stock_movements", []).append(mov)
                        _save_store(store)
            else:
                with _LOCK:
                    store = _load_store()
                    item = next((x for x in store.get("stock_items", []) if x.get("id") == iid), None)
                    mov = {
                        "id": "mov-" + uuid.uuid4().hex[:8],
                        "ts": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "date": str(body.get("date") or dt.date.today().isoformat()),
                        "item_id": iid,
                        "item_name": item.get("name") if item else iid,
                        "type": mtype,  # in | out
                        "qty": qty,
                        "note": str(body.get("note") or "").strip(),
                    }
                    store.setdefault("stock_movements", []).append(mov)
                    _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/order/update":
            order_id = str(body.get("id") or "").strip()
            if order_id:
                with _LOCK:
                    store = _load_store()
                    ov = store.setdefault("order_overrides", {}).setdefault(order_id, {})
                    if "shipping_status" in body:
                        ov["shipping_status"] = str(body["shipping_status"])
                    if "tracking_no" in body:
                        ov["tracking_no"] = str(body["tracking_no"]).strip()
                    if "carrier" in body:
                        ov["carrier"] = str(body["carrier"]).strip()
                    if "prep_status_override" in body:
                        ov["prep_status_override"] = str(body["prep_status_override"]).strip()
                    if "prep_status_label" in body:
                        ov["prep_status_label"] = str(body["prep_status_label"]).strip()
                    if "admin_note" in body:
                        ov["admin_note"] = str(body["admin_note"]).strip()
                    _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/customer/reorder_mark":
            ckey = str(body.get("customer_key") or "").strip()
            contacted = bool(body.get("contacted", True))
            by_user = str(body.get("by") or "").strip()
            note = str(body.get("note") or "").strip()
            if ckey:
                with _LOCK:
                    store = _load_store()
                    rmap = store.setdefault("reorder_contacted", {})
                    if contacted:
                        rmap[ckey] = {
                            "date": dt.datetime.now(BKK).date().isoformat(),
                            "ts": dt.datetime.now(BKK).strftime("%Y-%m-%d %H:%M"),
                            "by": by_user,
                            "note": note,
                        }
                    else:
                        rmap.pop(ckey, None)
                    _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/admin_board/save_day":
            d_str = str(body.get("date") or dt.date.today().isoformat()).strip()
            adm = str(body.get("admin") or "จูน").strip()
            pages_payload = body.get("pages") or {}
            with _LOCK:
                store = _load_store()
                day_ov = store.setdefault("admin_daily_overrides", {}).setdefault(d_str, {}).setdefault(adm, {})
                for p_name, vals in pages_payload.items():
                    day_ov[p_name] = {
                        "print_amt": _parse_float(vals.get("print_amt")),
                        "print_cust": int(_parse_float(vals.get("print_cust"))),
                        "dep_amt": _parse_float(vals.get("dep_amt")),
                        "dep_cust": int(_parse_float(vals.get("dep_cust"))),
                    }
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/admin_board/save_ads":
            ads_payload = body.get("ads") or []
            with _LOCK:
                store = _load_store()
                ad_ov = store.setdefault("ad_spend_overrides", {})
                for row in ads_payload:
                    p_name = re.sub(r"ู+", "ู", str(row.get("page") or "")).strip()
                    if p_name:
                        ad_ov[p_name] = {
                            "page": p_name,
                            "daily_budget": _parse_float(row.get("daily_budget")),
                            "boost_pct": str(row.get("boost_pct") or "").strip(),
                            "adjusted_budget": _parse_float(row.get("adjusted_budget")),
                            "boost_date": str(row.get("boost_date") or "").strip(),
                            "monthly_total": _parse_float(row.get("monthly_total")),
                        }
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        if parsed.path == "/api/auth/login":
            uname = str(body.get("username") or "").strip().lower()
            pwd = str(body.get("password") or "").strip()
            store = _load_store()
            users = store.get("users") or DEFAULT_USERS
            matched = next(
                (
                    u
                    for u in users
                    if str(u.get("username") or "").strip().lower() == uname
                    and str(u.get("password") or "").strip() == pwd
                ),
                None,
            )
            if not matched:
                self._send_json({"ok": False, "error": "ชื่อผู้ใช้ หรือ รหัสผ่านไม่ถูกต้อง"}, status=401)
                return
            self._send_json({"ok": True, "user": matched})
            return

        if parsed.path == "/api/users/save":
            users_payload = body.get("users") or []
            cleaned: list[dict[str, Any]] = []
            for u in users_payload:
                uname = str(u.get("username") or "").strip()
                if not uname:
                    continue
                cleaned.append({
                    "id": str(u.get("id") or ("usr-" + uuid.uuid4().hex[:8])),
                    "username": uname,
                    "password": str(u.get("password") or "1234").strip() or "1234",
                    "display_name": str(u.get("display_name") or uname).strip(),
                    "tabs": list(u.get("tabs") or ["stock"]),
                    "can_edit": bool(u.get("can_edit", True)),
                    "hide_money": bool(u.get("hide_money", False)),
                    "can_manage_users": bool(u.get("can_manage_users", False)),
                })
            if not any(x.get("can_manage_users") for x in cleaned):
                if cleaned:
                    cleaned[0]["can_manage_users"] = True
                    cleaned[0]["tabs"] = ["overview", "income", "expense", "stock", "customer", "adminboard"]
                else:
                    cleaned = list(DEFAULT_USERS)
            with _LOCK:
                store = _load_store()
                store["users"] = cleaned
                _save_store(store)
            self._send_json({"ok": True, "state": build_full_state()})
            return

        self._send_json({"error": "Unknown endpoint"}, status=404)


_PUBLIC_TUNNEL_URL = ""
PERMANENT_GATEWAY_URL = "https://theearththailand3-crypto.github.io/erp/"
CLOUD_WORKER_URL = os.environ.get("STPRINT_CLOUD_WORKER_URL", "https://stprint-erp-cloud.toomhewa123.workers.dev").rstrip("/")
_WORKER_SYNC_LOCK = threading.Lock()


def _sync_store_with_cloud_worker(force_push: bool = False) -> None:
    if not CLOUD_WORKER_URL:
        return
    if not _WORKER_SYNC_LOCK.acquire(blocking=False):
        return
    try:
        with _LOCK:
            local_store = _load_store()
        local_ts = int(local_store.get("updated_ts") or 0)
        meta_cfg = None
        if META_ACCOUNTS_CONFIG_PATH.exists():
            try:
                meta_cfg = json.loads(META_ACCOUNTS_CONFIG_PATH.read_text(encoding="utf-8"))
            except Exception:
                meta_cfg = None
        payload: dict[str, Any] = {
            "store": local_store,
            "updated_ts": local_ts,
            "force_push": bool(force_push),
        }
        if meta_cfg:
            payload["meta_accounts_config"] = meta_cfg
        req = urllib.request.Request(
            f"{CLOUD_WORKER_URL}/api/store/sync",
            data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "User-Agent": "stprint-erp-pc/1.0",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=15) as resp:
            res = json.loads(resp.read().decode("utf-8"))
        if res.get("ok") and res.get("action") == "pull" and isinstance(res.get("store"), dict):
            cloud_store = res["store"]
            cloud_ts = int(res.get("store_updated_ts") or cloud_store.get("updated_ts") or 0)
            if cloud_ts > local_ts:
                with _LOCK:
                    merged = _load_store()
                    if cloud_ts > int(merged.get("updated_ts") or 0):
                        merged.update(cloud_store)
                        merged["updated_ts"] = cloud_ts
                        _save_store(merged, sync_cloud=False)
    except Exception:
        pass
    finally:
        _WORKER_SYNC_LOCK.release()


def _sync_store_with_cloud_worker_async(force_push: bool = False) -> None:
    threading.Thread(target=_sync_store_with_cloud_worker, args=(force_push,), daemon=True).start()


def _get_lan_ip() -> str:
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


def _get_github_token() -> str:
    tok = os.environ.get("GITHUB_TOKEN", "").strip()
    if tok:
        return tok
    try:
        import win32cred

        cred = win32cred.CredRead("git:https://github.com", win32cred.CRED_TYPE_GENERIC)
        return cred["CredentialBlob"].decode("utf-16le").strip()
    except Exception:
        pass
    try:
        import ctypes
        from ctypes import wintypes

        class _CREDENTIALW(ctypes.Structure):
            _fields_ = [
                ("Flags", wintypes.DWORD),
                ("Type", wintypes.DWORD),
                ("TargetName", wintypes.LPWSTR),
                ("Comment", wintypes.LPWSTR),
                ("LastWritten", wintypes.FILETIME),
                ("CredentialBlobSize", wintypes.DWORD),
                ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)),
                ("Persist", wintypes.DWORD),
                ("AttributeCount", wintypes.DWORD),
                ("Attributes", ctypes.c_void_p),
                ("TargetAlias", wintypes.LPWSTR),
                ("UserName", wintypes.LPWSTR),
            ]

        pcred = ctypes.POINTER(_CREDENTIALW)()
        if ctypes.windll.advapi32.CredReadW("git:https://github.com", 1, 0, ctypes.byref(pcred)):
            try:
                c = pcred.contents
                raw = ctypes.string_at(c.CredentialBlob, c.CredentialBlobSize)
                return raw.decode("utf-16le").strip()
            finally:
                ctypes.windll.advapi32.CredFree(pcred)
    except Exception:
        pass
    return ""


def _github_put_file(repo_path: str, content_bytes: bytes, msg: str) -> None:
    import base64

    tok = _get_github_token()
    if not tok:
        return
    headers = {
        "Authorization": f"Bearer {tok}",
        "User-Agent": "stprint-erp",
        "Accept": "application/vnd.github+json",
        "Content-Type": "application/json",
    }
    api_url = f"https://api.github.com/repos/theearththailand3-crypto/erp/contents/{repo_path}"
    sha = None
    try:
        r0 = urllib.request.Request(api_url, headers=headers)
        with urllib.request.urlopen(r0, timeout=12) as resp:
            sha = json.loads(resp.read().decode("utf-8")).get("sha")
    except Exception:
        pass
    body: dict[str, Any] = {
        "message": msg,
        "content": base64.b64encode(content_bytes).decode("ascii"),
    }
    if sha:
        body["sha"] = sha
    req = urllib.request.Request(api_url, data=json.dumps(body).encode("utf-8"), headers=headers, method="PUT")
    with urllib.request.urlopen(req, timeout=25):
        pass


def build_compact_cloud_state_b64() -> str:
    import base64
    import gzip

    st = build_full_state()
    for c in st.get("customers") or []:
        c.pop("orders", None)
    raw = json.dumps(st, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    gz = gzip.compress(raw)
    return base64.b64encode(gz).decode("ascii")


_CLOUD_SYNC_LOCK = threading.Lock()


def _publish_cloud_state() -> None:
    if not _CLOUD_SYNC_LOCK.acquire(blocking=False):
        return
    try:
        try:
            _sync_store_with_cloud_worker(force_push=False)
        except Exception:
            pass
        b64_str = build_compact_cloud_state_b64()
        (DATA_DIR / "cloud_state.b64").write_text(b64_str, encoding="ascii")
        _github_put_file("cloud_state.b64", b64_str.encode("ascii"), "Sync cloud_state.b64")
        if STORE_PATH.exists():
            store_bytes = STORE_PATH.read_bytes()
            _github_put_file("data/erp_store.json", store_bytes, "Sync data/erp_store.json")
            _github_put_file("data/store.json", store_bytes, "Sync data/store.json")
        if META_ADS_CACHE_PATH.exists():
            _github_put_file("data/meta_ad_spend_cache.json", META_ADS_CACHE_PATH.read_bytes(), "Sync data/meta_ad_spend_cache.json")
        if META_ACCOUNTS_CONFIG_PATH.exists():
            _github_put_file("data/meta_accounts_config.json", META_ACCOUNTS_CONFIG_PATH.read_bytes(), "Sync data/meta_accounts_config.json")
    except Exception:
        pass
    finally:
        _CLOUD_SYNC_LOCK.release()


def _publish_cloud_state_async() -> None:
    threading.Thread(target=_publish_cloud_state, daemon=True).start()


def _publish_permanent_gateway(tunnel_url: str) -> None:
    if not tunnel_url:
        return
    try:
        payload = {
            "url": tunnel_url,
            "lan": f"http://{_get_lan_ip()}:{PORT}",
            "updated_at": dt.datetime.now(BKK).isoformat(),
        }
        raw_bytes = json.dumps(payload, indent=2).encode("utf-8")
        try:
            (BASE_DIR / "live.json").write_bytes(raw_bytes)
        except Exception:
            pass
        _github_put_file(
            "live.json",
            raw_bytes,
            f"Auto-update live ERP tunnel: {tunnel_url}",
        )
    except Exception:
        pass


def _write_mobile_url_file(tunnel_url: str) -> None:
    try:
        (DATA_DIR / "mobile_url.txt").write_text(
            f"ลิงก์ออนไลน์ถาวร (เซฟเก็บไว้ใช้ได้ตลอดชีพ แม้รีสตาร์ทคอม):\n{PERMANENT_GATEWAY_URL}\n\n"
            f"ลิงก์ตรงเซิร์ฟเวอร์รอบนี้ (4G/5G และ Wi-Fi):\n{tunnel_url}\n\n"
            f"ลิงก์ Wi-Fi วงเดียวกัน:\nhttp://{_get_lan_ip()}:{PORT}\n",
            encoding="utf-8",
        )
    except Exception:
        pass


class _ExclusiveHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = False


def _start_cloudflare_tunnel() -> None:
    global _PUBLIC_TUNNEL_URL
    cf_bin = shutil.which("cloudflared")
    if not cf_bin:
        return
    creationflags = 0x08000000 if os.name == "nt" else 0
    sinfo = None
    if os.name == "nt":
        sinfo = subprocess.STARTUPINFO()
        sinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        sinfo.wShowWindow = 0
    while True:
        try:
            proc = subprocess.Popen(
                [cf_bin, "tunnel", "--url", f"http://127.0.0.1:{PORT}"],
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                stdin=subprocess.DEVNULL,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=creationflags,
                startupinfo=sinfo,
            )
            if proc.stdout:
                for line in proc.stdout:
                    m = re.search(r"https://[a-zA-Z0-9\-]+\.trycloudflare\.com", line)
                    if m:
                        _PUBLIC_TUNNEL_URL = m.group(0)
                        _write_mobile_url_file(_PUBLIC_TUNNEL_URL)
                        _publish_permanent_gateway(_PUBLIC_TUNNEL_URL)
            proc.wait()
        except Exception:
            pass
        time.sleep(10)


def _auto_sync_loop() -> None:
    try:
        _sync_store_with_cloud_worker(force_push=False)
    except Exception:
        pass
    try:
        sync_from_google_sheet(all_months=False)
    except Exception:
        pass
    try:
        sync_admin_page_sheet()
    except Exception:
        pass
    try:
        sync_expense_sheet()
    except Exception:
        pass
    try:
        sync_myorder_shipping()
    except Exception:
        pass
    try:
        sync_meta_ad_spend(force=False)
    except Exception:
        pass
    try:
        _publish_cloud_state()
    except Exception:
        pass
    while True:
        time.sleep(180)
        try:
            sync_from_google_sheet(all_months=False)
        except Exception:
            pass
        try:
            sync_admin_page_sheet()
        except Exception:
            pass
        try:
            sync_expense_sheet()
        except Exception:
            pass
        try:
            sync_myorder_shipping()
        except Exception:
            pass
        try:
            sync_meta_ad_spend(force=False)
        except Exception:
            pass
        try:
            _publish_cloud_state()
        except Exception:
            pass


def main() -> None:
    if "--cloud-build" in sys.argv:
        try:
            _sync_store_with_cloud_worker(force_push=False)
        except Exception as e:
            print("cloud worker store sync err:", e)
        try:
            sync_from_google_sheet(all_months=False)
        except Exception as e:
            print("sheet sync err:", e)
        try:
            sync_admin_page_sheet()
        except Exception as e:
            print("admin sheet sync err:", e)
        try:
            sync_expense_sheet()
        except Exception as e:
            print("expense sheet sync err:", e)
        try:
            sync_myorder_shipping()
        except Exception as e:
            print("myorder sync err:", e)
        try:
            sync_meta_ad_spend(force=True)
        except Exception as e:
            print("meta ads sync err:", e)
        b64_str = build_compact_cloud_state_b64()
        (BASE_DIR / "cloud_state.b64").write_text(b64_str, encoding="ascii")
        print("Built cloud_state.b64:", len(b64_str), "bytes")
        return
    if sys.stdout is None or sys.stderr is None:
        log_fp = open(DATA_DIR / "server.log", "a", encoding="utf-8", errors="replace")
        if sys.stdout is None:
            sys.stdout = log_fp
        if sys.stderr is None:
            sys.stderr = log_fp
    else:
        for stream in (sys.stdout, sys.stderr):
            if hasattr(stream, "reconfigure"):
                try:
                    stream.reconfigure(encoding="utf-8", errors="replace")
                except Exception:
                    pass
    print("========================================================")
    print("ST Print - ระบบเช็คข้อมูลร้าน (รายรับ / รายจ่าย / สต๊อก / ลูกค้า)")
    print(f"เปิดหน้าเว็บในคอมที่: http://localhost:{PORT}")
    print(f"เปิดหน้าเว็บในมือถือ (Wi-Fi เดียวกัน): http://{_get_lan_ip()}:{PORT}")
    print("========================================================")
    if not SHEET_CACHE_PATH.exists():
        try:
            print("กำลังซิงก์ข้อมูลล่าสุดจาก Google Sheet ครั้งแรก...")
            sync_from_google_sheet(all_months=False)
            print("ซิงก์ข้อมูล Google Sheet เรียบร้อย!")
        except Exception as e:
            print(f"ซิงก์ครั้งแรกไม่สำเร็จ ({e}) — สามารถกดซิงก์ในหน้าเว็บได้")
    try:
        server = _ExclusiveHTTPServer(("0.0.0.0", PORT), DashboardHandler)
    except OSError:
        print(f"เซิร์ฟเวอร์ทำงานอยู่แล้วที่ http://localhost:{PORT}")
        return
    threading.Thread(target=_auto_sync_loop, daemon=True).start()
    threading.Thread(target=_start_cloudflare_tunnel, daemon=True).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
