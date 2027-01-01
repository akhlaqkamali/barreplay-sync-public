#!/usr/bin/env python3
"""
BarReplay Open Interest Automated Sync (CME Group FTP + ICE Futures U.S. DXY)
-----------------------------------------------------------------------------
- Completely isolated under the Cloudflare R2 `oi/` prefix via Worker `/api/oi/*`
- Merge-safe: downloads existing `oi/history/{ID}.json` from Worker before updating
  so multi-year Excel baseline history (2016-2026+) is never overwritten or lost.
- CME Group (25 futures contracts):
    * Uses official anonymous FTP (`ftp.cmegroup.com/pub/daily_volume/`)
    * Bypasses cmegroup.com Akamai 403 blocks with zero scraping fragility
    * Matches strictly by permanent Commodity Indicator + Future/Option == 'F'
    * Repairs Iron Ore (TIO), E-mini Dow (YM), E-mini Russell 2000 (RTY),
      and adds 3-Month SOFR (SR3) in place of retired Eurodollar
    * Supports both daily rolling sync (re-checks last N weekdays so Preliminary -> Final
      OI updates overwrite cleanly) and full date-range backfill (`OI_START_DATE`..`OI_END_DATE`)
- ICE Futures U.S. (DXY / US Dollar Index Futures, Product ID 194):
    * Runs completely isolated from CME (a temporary ICE delay never blocks CME updates)
    * Uses headless Chromium (Playwright) to load ICE's official DXY Data page,
      intercepting `/api/sites/ice/proxy` JSON responses with DOM table fallback,
      summing Volume & Open Interest across all active DX futures contract months
- Auto-Generated Master Excel Workbook (`oi/Open_Interest_Master.xlsx`):
    * Rebuilds a clean, macro-free `.xlsx` with a color-coded Dashboard + all 26 history tabs
      (with native 30-day OI charts) so you can download & open in Excel anytime.

Environment Variables:
  BARREPLAY_API_URL   Worker base URL (default: https://api.barreplay.online)
  SYNC_SECRET         Worker X-Sync-Secret (required for --upload / default cloud mode)
  OI_MODE             "daily" (default) | "backfill"
  OI_DAYS_BACK        Number of past calendar days to check in daily mode (default: 7)
  OI_START_DATE       Optional YYYY-MM-DD start date (used in backfill mode)
  OI_END_DATE         Optional YYYY-MM-DD end date (default: today UTC)
  OI_SKIP_ICE         "1" to skip ICE DXY Playwright fetch (default: "0")
  OI_SKIP_CME         "1" to skip CME FTP fetch (default: "0")
  OI_SKIP_EXCEL       "1" to skip generating Open_Interest_Master.xlsx (default: "0")
"""

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import datetime
import ftplib
import io
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    import openpyxl
    from openpyxl.chart import LineChart, Reference
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
CME_FTP_HOST = "ftp.cmegroup.com"
CME_FTP_DIR = "/pub/daily_volume"
ICE_REPORT_114_URL = "https://www.ice.com/report/114"
ICE_DXY_URL = "https://www.ice.com/products/194/US-Dollar-Index-Futures/data"
# Clean continuous DXY history start date (drops legacy 2024 Excel gap rows)
DXY_MIN_DATE = (os.environ.get("OI_DXY_MIN_DATE") or "2026-12-01").strip()
# Max calendar-day gap allowed when computing fallback OI delta (prevents multi-month gap spikes)
MAX_FALLBACK_DELTA_GAP_DAYS = 14
EXCEL_TEMPLATE_VERSION = 3  # Bump whenever Excel layout/styling changes (v3: compact E:F 30D table + chart at G1)

# 25 Active Contracts (1 ICE + 24 CME Futures)
# Matches migrate_oi_excel.py IDs & metadata exactly.
CONTRACTS: List[Dict[str, Any]] = [
    # Dollar Index (ICE Futures U.S.)
    {"id": "DXY", "name": "US Dollar Index Futures", "category": "DOLLAR", "exchange": "ICE", "code": "DX", "chart_symbol": "DXY"},
    # Metals (CME / COMEX / NYMEX)
    {"id": "GOLD", "name": "Gold Futures", "category": "METALS", "exchange": "CME", "code": "GC", "chart_symbol": "XAUUSD"},
    {"id": "SILVER", "name": "Silver Futures", "category": "METALS", "exchange": "CME", "code": "SI", "chart_symbol": "XAGUSD"},
    {"id": "COPPER", "name": "High Grade Copper Futures", "category": "METALS", "exchange": "CME", "code": "HG", "chart_symbol": "COPPER"},
    {"id": "PALLADIUM", "name": "Palladium Futures", "category": "METALS", "exchange": "CME", "code": "PA", "chart_symbol": ""},
    {"id": "PLATINUM", "name": "Platinum Futures", "category": "METALS", "exchange": "CME", "code": "PL", "chart_symbol": ""},
    # Energy (CME / NYMEX)
    {"id": "CRUDE_OIL", "name": "Crude Oil Light Sweet Futures", "category": "ENERGY", "exchange": "CME", "code": "CL", "chart_symbol": "USOIL"},
    {"id": "NAT_GAS", "name": "Natural Gas Futures", "category": "ENERGY", "exchange": "CME", "code": "NG", "chart_symbol": "NATGAS"},
    # Forex (CME)
    {"id": "EUR", "name": "Euro FX Futures", "category": "FOREX", "exchange": "CME", "code": "EC", "chart_symbol": "EURUSD"},
    {"id": "GBP", "name": "British Pound Futures", "category": "FOREX", "exchange": "CME", "code": "BP", "chart_symbol": "GBPUSD"},
    {"id": "JPY", "name": "Japanese Yen Futures", "category": "FOREX", "exchange": "CME", "code": "J1", "chart_symbol": "USDJPY"},
    {"id": "CHF", "name": "Swiss Franc Futures", "category": "FOREX", "exchange": "CME", "code": "E1", "chart_symbol": "USDCHF"},
    {"id": "AUD", "name": "Australian Dollar Futures", "category": "FOREX", "exchange": "CME", "code": "AD", "chart_symbol": "AUDUSD"},
    {"id": "NZD", "name": "New Zealand Dollar Futures", "category": "FOREX", "exchange": "CME", "code": "NE", "chart_symbol": "NZDUSD"},
    {"id": "CAD", "name": "Canadian Dollar Futures", "category": "FOREX", "exchange": "CME", "code": "C1", "chart_symbol": "USDCAD"},
    # Equity Indices (CME / CBOT)
    {"id": "SP500", "name": "E-mini S&P 500 Futures", "category": "INDICES", "exchange": "CME", "code": "ES", "chart_symbol": "US500"},
    {"id": "NASDAQ100", "name": "E-mini Nasdaq-100 Futures", "category": "INDICES", "exchange": "CME", "code": "NQ", "chart_symbol": "US100"},
    {"id": "DOW", "name": "E-mini Dow ($5) Futures", "category": "INDICES", "exchange": "CME", "code": "YM", "chart_symbol": "US30"},
    {"id": "RUSSELL2000", "name": "E-mini Russell 2000 Futures", "category": "INDICES", "exchange": "CME", "code": "RTY", "chart_symbol": "US2000"},
    # Interest Rates (CME / CBOT — 3M SOFR replaces retired Eurodollar)
    {"id": "SOFR3M", "name": "3-Month SOFR Futures", "category": "RATES", "exchange": "CME", "code": "SR3", "chart_symbol": ""},
    {"id": "US2Y", "name": "2-Year T-Note Futures", "category": "RATES", "exchange": "CME", "code": "26", "chart_symbol": ""},
    {"id": "US5Y", "name": "5-Year T-Note Futures", "category": "RATES", "exchange": "CME", "code": "25", "chart_symbol": ""},
    {"id": "US10Y", "name": "10-Year T-Note Futures", "category": "RATES", "exchange": "CME", "code": "21", "chart_symbol": ""},
    {"id": "US30Y", "name": "U.S. Treasury Bond Futures", "category": "RATES", "exchange": "CME", "code": "17", "chart_symbol": ""},
    {"id": "ULTRA_BOND", "name": "Ultra U.S. Treasury Bond Futures", "category": "RATES", "exchange": "CME", "code": "UBE", "chart_symbol": ""},
]

CME_CODE_TO_ID: Dict[str, str] = {
    c["code"].upper(): c["id"] for c in CONTRACTS if c["exchange"] == "CME"
}
CONTRACT_BY_ID: Dict[str, Dict[str, Any]] = {c["id"]: c for c in CONTRACTS}

# Active CME clearing codes mapped directly via CME_CODE_TO_ID


# ---------------------------------------------------------------------------
# Worker R2 API Helpers (Isolated /api/oi/*)
# ---------------------------------------------------------------------------
def worker_download_json(api_base: str, sync_secret: str, contract_id: str) -> Optional[Dict[str, Any]]:
    url = f"{api_base.rstrip('/')}/api/oi/history/{urllib.parse.quote(contract_id)}"
    headers = {"User-Agent": "BarReplay-OI-Sync/1.0", "Accept": "application/json"}
    if sync_secret:
        headers["X-Sync-Secret"] = sync_secret  # ensures Cache-Control: no-store on Worker
    req = urllib.request.Request(url, headers=headers, method="GET")
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            if exc.code == 404:
                return None
            if attempt < 3 and exc.code in (429, 500, 502, 503, 504):
                time.sleep(1.5 * (attempt + 1))
                continue
            raise RuntimeError(f"HTTP {exc.code} downloading history/{contract_id}.json") from exc
        except Exception as exc:
            if attempt < 3:
                time.sleep(1.5 * (attempt + 1))
                continue
            raise RuntimeError(f"Network error downloading history/{contract_id}.json: {exc}") from exc
    return None


def worker_download_status(api_base: str, sync_secret: str) -> Optional[Dict[str, Any]]:
    url = f"{api_base.rstrip('/')}/api/oi/status"
    headers = {"User-Agent": "BarReplay-OI-Sync/1.0", "Accept": "application/json"}
    if sync_secret:
        headers["X-Sync-Secret"] = sync_secret
    req = urllib.request.Request(url, headers=headers, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None


def worker_upload_bytes(api_base: str, sync_secret: str, r2_key: str, raw_bytes: bytes, content_type: str) -> None:
    url = f"{api_base.rstrip('/')}/api/oi/upload?key={urllib.parse.quote(r2_key, safe='/')}"
    req = urllib.request.Request(
        url,
        data=raw_bytes,
        method="POST",
        headers={
            "X-Sync-Secret": sync_secret,
            "Content-Type": content_type,
            "User-Agent": "BarReplay-OI-Sync/1.0",
        },
    )
    last_err = ""
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                if resp.status >= 300:
                    raise RuntimeError(f"HTTP {resp.status}")
                return
        except urllib.error.HTTPError as exc:
            body = exc.read().decode("utf-8", errors="replace")
            last_err = f"HTTP {exc.code}: {body}"
            if attempt < 3 and exc.code in (429, 500, 502, 503, 504):
                time.sleep(1.5 * (attempt + 1))
                continue
            raise RuntimeError(f"Upload failed for {r2_key}: {last_err}") from exc
        except Exception as exc:
            last_err = str(exc)
            if attempt < 3:
                time.sleep(1.5 * (attempt + 1))
                continue
            raise RuntimeError(f"Upload failed for {r2_key}: {last_err}") from exc


# ---------------------------------------------------------------------------
# CME Group Anonymous FTP Collector & Zero-Dependency XLSX Parser
# ---------------------------------------------------------------------------
def _parse_int_safe(raw: Any) -> Optional[int]:
    if raw is None:
        return None
    s = str(raw).strip().replace(",", "")
    if not s or s in ("-", "N/A", "NA", "—", ""):
        return None
    try:
        return int(round(float(s)))
    except ValueError:
        return None


def _parse_trade_date_str(text: str) -> Optional[str]:
    """Parses dates like 'Trade Date:  12/24/2026', '2026-12-24', '24 Dec 2026', 'Dec 24, 2026'."""
    s = (text or "").strip()
    if not s:
        return None
    m_iso = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m_iso:
        try:
            return datetime.date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))).isoformat()
        except ValueError:
            pass
    m_us = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m_us:
        mo, dy, yr = int(m_us.group(1)), int(m_us.group(2)), int(m_us.group(3))
        if 1 <= mo <= 12 and 1 <= dy <= 31:
            try:
                return datetime.date(yr, mo, dy).isoformat()
            except ValueError:
                pass
    m_txt = re.search(
        r"([A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}|\d{1,2}[\s/\-][A-Za-z]{3,9}[\s/\-]\d{2,4}|\d{1,2}/\d{1,2}/\d{2})",
        s,
    )
    if m_txt:
        cand = re.sub(r"\s+", " ", m_txt.group(1).replace(",", "").strip())
        for fmt in (
            "%b %d %Y",
            "%B %d %Y",
            "%d %b %Y",
            "%d %B %Y",
            "%d-%b-%Y",
            "%d/%b/%Y",
            "%d-%B-%Y",
            "%d-%b-%y",
            "%d/%b/%y",
            "%m/%d/%y",
        ):
            try:
                return datetime.datetime.strptime(cand, fmt).date().isoformat()
            except ValueError:
                continue
    return None


def _col_letter_to_idx(col: str) -> int:
    idx = 0
    for ch in col.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _idx_to_col_letter(idx: int) -> str:
    out = []
    n = max(1, int(idx))
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def parse_cme_daily_volume_xlsx(
    xlsx_bytes: bytes, fallback_date: Optional[str] = None
) -> Tuple[Optional[str], Dict[str, Tuple[int, int, Optional[int]]]]:
    """
    Parses CME FTP `daily_volume[_YYYYMMDD].xlsx` Sheet 2 (`Vol and OI by Product`).
    Returns (trade_date_iso, {contract_id: (total_volume, open_interest, official_oi_change_or_None)}).
    Reads CME's official Change column directly so Preliminary -> Final clearing adjustments
    match cmegroup.com down to the exact contract.
    """
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zf:
        names = set(zf.namelist())
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(f"{{{NS_MAIN}}}si"):
                shared_strings.append("".join(si.itertext()))

        # Locate Sheet 2 ("by Product") dynamically via workbook.xml, fallback to sheet2.xml
        target_sheet = "xl/worksheets/sheet2.xml"
        if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rel_map = {}
            for r in rels_root:
                rid = r.attrib.get("Id")
                tgt = r.attrib.get("Target", "").lstrip("/")
                if rid and tgt:
                    rel_map[rid] = tgt if tgt.startswith("xl/") else f"xl/{tgt}"
            ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            sheets_el = wb_root.find(f"{{{NS_MAIN}}}sheets")
            if sheets_el is not None:
                for sh in sheets_el.findall(f"{{{NS_MAIN}}}sheet"):
                    sh_name = (sh.attrib.get("name") or "").lower()
                    rid = sh.attrib.get(f"{{{ns_rel}}}id", "")
                    if "product" in sh_name and rid in rel_map:
                        target_sheet = rel_map[rid]
                        break

        if target_sheet not in names:
            raise ValueError(f"Expected CME product sheet {target_sheet} not found in workbook")

        s_root = ET.fromstring(zf.read(target_sheet))
        sheet_data = s_root.find(f"{{{NS_MAIN}}}sheetData")
        if sheet_data is None:
            return fallback_date, {}

        trade_date: Optional[str] = None
        col_code = "C"
        col_desc = "D"
        col_fo = "E"
        col_vol = "J"
        col_oi = "L"
        col_oi_chg: Optional[str] = "M"

        results: Dict[str, Tuple[int, int, Optional[int]]] = {}
        header_accum: Dict[str, List[str]] = {}
        headers_locked = False

        for row_el in sheet_data.findall(f"{{{NS_MAIN}}}row"):
            r_num = int(row_el.attrib.get("r", "0") or 0)
            cols: Dict[str, str] = {}
            for c_el in row_el.findall(f"{{{NS_MAIN}}}c"):
                ref = c_el.attrib.get("r", "")
                letter = re.sub(r"\d+", "", ref)
                if not letter:
                    continue
                c_type = c_el.attrib.get("t", "")
                v_el = c_el.find(f"{{{NS_MAIN}}}v")
                if c_type == "inlineStr":
                    is_el = c_el.find(f"{{{NS_MAIN}}}is")
                    val = "".join(is_el.itertext()) if is_el is not None else ""
                elif v_el is not None and v_el.text is not None:
                    raw_v = v_el.text
                    if c_type == "s":
                        idx = int(raw_v)
                        val = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                    else:
                        val = raw_v
                else:
                    val = ""
                if val != "":
                    cols[letter] = val

            if not cols:
                continue

            # Rows 1-15: detect Trade Date & accumulate multi-row CME column headers dynamically
            if r_num <= 15:
                for val in cols.values():
                    if "trade date" in val.lower():
                        parsed_dt = _parse_trade_date_str(val)
                        if parsed_dt:
                            trade_date = parsed_dt

                row_vals_lower = {k: " ".join(v.lower().replace("\n", " ").split()) for k, v in cols.items()}
                is_data_row = (cols.get(col_fo) or "").strip().upper() in ("F", "O") and _parse_int_safe(cols.get(col_oi)) is not None
                if not is_data_row:
                    for k, v_clean in row_vals_lower.items():
                        if v_clean and "trade date" not in v_clean:
                            header_accum.setdefault(k, []).append(v_clean)
                    merged_hdrs = {k: " ".join(parts) for k, parts in header_accum.items()}
                    if any("commodity indicator" in v for v in merged_hdrs.values()):
                        detected_chg: Optional[str] = None
                        for k, v_clean in merged_hdrs.items():
                            if "commodity indicator" in v_clean:
                                col_code = k
                            elif "product description" in v_clean:
                                col_desc = k
                            elif "future/option" in v_clean:
                                col_fo = k
                            elif "total" in v_clean and "volume" in v_clean:
                                col_vol = k
                            elif ("open" in v_clean and "interest" in v_clean) and ("change" not in v_clean and "chg" not in v_clean):
                                col_oi = k
                        for k, v_clean in merged_hdrs.items():
                            if k == col_oi:
                                continue
                            if (
                                ("open" in v_clean and "interest" in v_clean and ("change" in v_clean or "chg" in v_clean))
                                or ("oi" in v_clean and ("change" in v_clean or "chg" in v_clean))
                                or v_clean in ("change", "chg", "oi change", "oi chg", "net change", "change in open interest", "open interest diff", "oi diff")
                            ):
                                detected_chg = k
                                break
                        if detected_chg is None and col_oi:
                            next_col = _idx_to_col_letter(_col_letter_to_idx(col_oi) + 1)
                            nxt_hdr = merged_hdrs.get(next_col, "")
                            if any(tok in nxt_hdr for tok in ("change", "chg", "diff", "+/-", "net")):
                                detected_chg = next_col
                        col_oi_chg = detected_chg
                        headers_locked = True
                        continue

            fo = (cols.get(col_fo) or "").strip().upper()
            if fo != "F":
                continue

            code = (cols.get(col_code) or "").strip().upper()
            vol = _parse_int_safe(cols.get(col_vol))
            oi = _parse_int_safe(cols.get(col_oi))
            if oi is None or oi < 0:
                continue
            vol_val = max(0, vol) if vol is not None else 0
            oi_chg_val: Optional[int] = _parse_int_safe(cols.get(col_oi_chg)) if (col_oi_chg and headers_locked) else None

            # Primary exact Commodity Indicator match
            cid = CME_CODE_TO_ID.get(code)
            if cid:
                prev = results.get(cid)
                if prev is None or oi > prev[1]:
                    results[cid] = (vol_val, oi, oi_chg_val)
                continue

        return (trade_date or fallback_date), results


class CmeFtpClient:
    """Reusable anonymous FTP client with auto-reconnect for fast single & backfill fetches."""

    def __init__(self, timeout: int = 25) -> None:
        self.timeout = timeout
        self.ftp: Optional[ftplib.FTP] = None

    def connect(self) -> ftplib.FTP:
        self.close()
        ftp = ftplib.FTP(CME_FTP_HOST, timeout=self.timeout)
        ftp.login("anonymous", "barreplay@barreplay.online")
        ftp.set_pasv(True)
        ftp.cwd(CME_FTP_DIR)
        self.ftp = ftp
        return ftp

    def close(self) -> None:
        if self.ftp is not None:
            try:
                self.ftp.quit()
            except Exception:
                try:
                    self.ftp.close()
                except Exception:
                    pass
            self.ftp = None

    def download_file(self, filename: str) -> Tuple[Optional[bytes], str]:
        """Returns (bytes_or_None, status_tag: 'ok'|'missing'|'error')."""
        for attempt in range(3):
            try:
                if self.ftp is None:
                    self.connect()
                buf = io.BytesIO()
                assert self.ftp is not None
                self.ftp.retrbinary(f"RETR {filename}", buf.write)
                data = buf.getvalue()
                return (data, "ok") if data else (None, "missing")
            except ftplib.error_perm as exc:
                msg = str(exc)
                if msg.startswith("550"):
                    return None, "missing"
                if attempt < 2:
                    self.close()
                    time.sleep(1.5 * (attempt + 1))
                    continue
                return None, f"perm_error: {msg}"
            except Exception as exc:
                self.close()
                if attempt < 2:
                    time.sleep(1.5 * (attempt + 1))
                    continue
                return None, f"net_error: {exc}"
        return None, "error"


def iter_weekdays(start_d: datetime.date, end_d: datetime.date) -> List[datetime.date]:
    out: List[datetime.date] = []
    cur = start_d
    while cur <= end_d:
        if cur.weekday() < 5:
            out.append(cur)
        cur += datetime.timedelta(days=1)
    return out


def fetch_cme_updates(
    mode: str,
    days_back: int,
    start_date_str: str,
    end_date_str: str,
) -> Tuple[Dict[str, Dict[str, Tuple[int, int, Optional[int]]]], Dict[str, Any]]:
    """
    Fetches CME daily_volume workbooks via anonymous FTP.
    Returns (updates_by_cid_date: {cid: {date_iso: (vol, oi, official_oi_chg)}}, stats_dict).
    """
    today_utc = datetime.datetime.now(datetime.timezone.utc).date()
    end_d = datetime.date.fromisoformat(end_date_str) if end_date_str else today_utc

    if mode == "backfill" and start_date_str:
        start_d = datetime.date.fromisoformat(start_date_str)
    else:
        start_d = end_d - datetime.timedelta(days=max(1, days_back))

    weekdays = iter_weekdays(start_d, end_d)
    updates: Dict[str, Dict[str, Tuple[int, int, Optional[int]]]] = {}
    stats: Dict[str, Any] = {
        "files_checked": 0,
        "files_ok": 0,
        "files_missing": 0,
        "files_failed": 0,
        "latest_trade_date": "",
        "errors": [],
    }

    client = CmeFtpClient(timeout=30)
    try:
        # 1. Fetch dated archives `daily_volume_YYYYMMDD.xlsx` for target weekdays first
        for d in weekdays:
            fname = f"daily_volume_{d.strftime('%Y%m%d')}.xlsx"
            stats["files_checked"] += 1
            raw_bytes, st = client.download_file(fname)
            if st == "missing":
                stats["files_missing"] += 1
                continue
            if st != "ok" or not raw_bytes:
                stats["files_failed"] += 1
                stats["errors"].append(f"{fname}: {st}")
                print(f"  [cme-warn] {fname} -> {st}", file=sys.stderr)
                continue
            try:
                t_date, parsed = parse_cme_daily_volume_xlsx(raw_bytes, fallback_date=d.isoformat())
                if t_date and parsed:
                    stats["files_ok"] += 1
                    stats["latest_trade_date"] = max(stats["latest_trade_date"], t_date)
                    for cid, pair in parsed.items():
                        updates.setdefault(cid, {})[t_date] = pair
                    off_chg_cnt = sum(1 for v in parsed.values() if v[2] is not None)
                    print(f"  [cme-ftp] {fname} -> trade_date={t_date}, contracts={len(parsed)}, official_chg={off_chg_cnt}")
            except Exception as exc:
                stats["files_failed"] += 1
                stats["errors"].append(f"{fname} parse: {exc}")
                print(f"  [cme-warn] Failed parsing {fname}: {exc}", file=sys.stderr)

        # 2. Fetch rolling `daily_volume.xlsx` LAST so the freshest official Final release always wins
        latest_bytes, latest_status = client.download_file("daily_volume.xlsx")
        stats["files_checked"] += 1
        if latest_status == "ok" and latest_bytes:
            try:
                t_date, parsed = parse_cme_daily_volume_xlsx(latest_bytes)
                if t_date and parsed:
                    stats["files_ok"] += 1
                    stats["latest_trade_date"] = max(stats["latest_trade_date"], t_date)
                    for cid, pair in parsed.items():
                        updates.setdefault(cid, {})[t_date] = pair
                    off_chg_cnt = sum(1 for v in parsed.values() if v[2] is not None)
                    print(f"  [cme-ftp] daily_volume.xlsx -> trade_date={t_date}, contracts={len(parsed)}, official_chg={off_chg_cnt}")
            except Exception as exc:
                stats["files_failed"] += 1
                stats["errors"].append(f"daily_volume.xlsx parse: {exc}")
                print(f"  [cme-warn] Failed parsing daily_volume.xlsx: {exc}", file=sys.stderr)
        elif latest_status != "missing":
            stats["files_failed"] += 1
            stats["errors"].append(f"daily_volume.xlsx: {latest_status}")
            print(f"  [cme-warn] daily_volume.xlsx -> {latest_status}", file=sys.stderr)
    finally:
        client.close()

    print(
        f"[CME FTP] Done: ok={stats['files_ok']}, missing/holiday={stats['files_missing']}, "
        f"failed={stats['files_failed']}, latest={stats['latest_trade_date'] or '-'}"
    )
    return updates, stats


# ---------------------------------------------------------------------------
# ICE Futures U.S. DXY Collector (Multi-Source Playwright — Isolated)
# Tier 1: ICE Official Product Data Page (with OneTrust consent handling)
# Tier 2: Barchart ICE/US All-Contracts Futures Table (DX*0/futures-prices)
# Tier 3: Barchart ICE/US Front-Month Overview (DX*0)
# ---------------------------------------------------------------------------
BARCHART_DX_ALL_URL = "https://www.barchart.com/futures/quotes/DX*0/futures-prices"
BARCHART_DX_OVERVIEW_URL = "https://www.barchart.com/futures/quotes/DX*0"


def _extract_ice_from_json_payloads(payloads: List[Any]) -> Optional[Tuple[Optional[str], int, int, int]]:
    """
    Scans captured ICE proxy JSON responses for US Dollar Index Futures contract rows.
    Sums Volume & Open Interest across all active DX futures expiry months.
    Returns (trade_date_or_None, total_volume, total_oi, contract_count) if found.
    """
    best: Optional[Tuple[Optional[str], int, int, int]] = None

    def walk(node: Any) -> None:
        nonlocal best
        if isinstance(node, list):
            if node and all(isinstance(x, dict) for x in node):
                vol_sum = 0
                oi_sum = 0
                matched_rows = 0
                found_date: Optional[str] = None
                for item in node:
                    oi_val = None
                    for k in ("openInterest", "open_interest", "oi", "OI", "priorOpenInterest", "prevOpenInterest"):
                        if k in item:
                            oi_val = _parse_int_safe(item.get(k))
                            if oi_val is not None:
                                break
                    if oi_val is None:
                        continue

                    vol_val = 0
                    for k in ("volume", "totalVolume", "total_volume", "vol", "Volume"):
                        if k in item:
                            pv = _parse_int_safe(item.get(k))
                            if pv is not None:
                                vol_val = max(0, pv)
                                break

                    ctype = str(item.get("contractType") or item.get("putCall") or item.get("marketType") or "").upper()
                    if any(x in ctype for x in ("CALL", "PUT", "OPTION")):
                        continue

                    if oi_val >= 0:
                        oi_sum += oi_val
                        vol_sum += vol_val
                        matched_rows += 1
                        if not found_date:
                            for dk in ("oiDate", "openInterestDate", "tradeDate", "endDate", "marketDate", "asOfDate", "date", "settlementDate"):
                                if item.get(dk):
                                    dt_p = _parse_trade_date_str(str(item.get(dk)))
                                    if dt_p:
                                        found_date = dt_p
                                        break
                if matched_rows >= 1 and oi_sum >= 5000:
                    if best is None or oi_sum > best[2]:
                        best = (found_date, vol_sum, oi_sum, matched_rows)
            for el in node:
                walk(el)
        elif isinstance(node, dict):
            for v in node.values():
                walk(v)

    for p in payloads:
        walk(p)
    return best


def _extract_barchart_dx_json(payloads: List[Any]) -> Optional[Tuple[Optional[str], int, int, int]]:
    """
    Parses Barchart core-api `/proxies/core-api/v1/quotes/get` payloads for ICE/US DX futures.
    Excludes Cash (`DXY00`, `$DXY`) and options; sums Volume & Open Interest across active DX contracts.
    """
    best: Optional[Tuple[Optional[str], int, int, int]] = None
    dx_fut_re = re.compile(r"^DX[FGHJKMNQUVXZ]\d{2}$", re.IGNORECASE)

    for payload in payloads:
        rows = payload.get("data") if isinstance(payload, dict) else (payload if isinstance(payload, list) else None)
        if not isinstance(rows, list):
            continue
        vol_sum = 0
        oi_sum = 0
        cnt = 0
        found_date: Optional[str] = None
        seen_syms = set()

        for row in rows:
            if not isinstance(row, dict):
                continue
            raw_obj = row.get("raw") if isinstance(row.get("raw"), dict) else row
            sym = str(raw_obj.get("symbol") or row.get("symbol") or "").strip().upper()
            if not dx_fut_re.match(sym) or sym in seen_syms:
                continue

            oi_val = _parse_int_safe(raw_obj.get("openInterest") if "openInterest" in raw_obj else row.get("openInterest"))
            vol_val = _parse_int_safe(raw_obj.get("volume") if "volume" in raw_obj else row.get("volume"))
            if oi_val is None or oi_val < 0:
                continue

            seen_syms.add(sym)
            oi_sum += oi_val
            vol_sum += max(0, vol_val or 0)
            cnt += 1

            if not found_date:
                for dk in ("tradeTime", "dailyLastPriceDate", "lastPriceDate", "date"):
                    cand = raw_obj.get(dk) or row.get(dk)
                    if cand:
                        # Handle Unix timestamp or date string
                        if isinstance(cand, (int, float)) and cand > 1_500_000_000:
                            found_date = datetime.datetime.fromtimestamp(int(cand), tz=datetime.timezone.utc).date().isoformat()
                            break
                        dt_p = _parse_trade_date_str(str(cand))
                        if dt_p:
                            found_date = dt_p
                            break

        if cnt >= 1 and oi_sum >= 5000:
            if best is None or oi_sum > best[2]:
                best = (found_date, vol_sum, oi_sum, cnt)

    return best


# ---------------------------------------------------------------------------
# ICE Report 114 Collector (https://www.ice.com/report/114)
# Authoritative ICE Futures U.S. Preliminary Open Interest Report PDF/HTML:
#   Section: DX-US DOLLAR INDEX FUTURES -> "Totals for DX" -> (OI, OI Change)
# Uses pypdf if installed, with a pure-Python stdlib FlateDecode PDF parser
# fallback so it works with zero extra pip dependencies in GitHub Actions.
# ---------------------------------------------------------------------------
def _unescape_pdf_literal(raw: bytes) -> str:
    out = bytearray()
    i = 0
    n = len(raw)
    while i < n:
        b = raw[i]
        if b == 92 and i + 1 < n:  # backslash
            nxt = raw[i + 1]
            if nxt in (40, 41, 92):  # (, ), \
                out.append(nxt)
                i += 2
            elif nxt == 110:  # n
                out.append(10)
                i += 2
            elif nxt == 114:  # r
                out.append(13)
                i += 2
            elif nxt == 116:  # t
                out.append(9)
                i += 2
            elif nxt in (10, 13):  # line continuation
                i += 2
            elif 48 <= nxt <= 55:  # octal escape
                oct_digits = raw[i + 1:i + 4]
                m = re.match(rb"[0-7]{1,3}", oct_digits)
                if m:
                    out.append(int(m.group(0), 8) & 0xFF)
                    i += 1 + len(m.group(0))
                else:
                    out.append(nxt)
                    i += 2
            else:
                out.append(nxt)
                i += 2
        else:
            out.append(b)
            i += 1
    return out.decode("latin-1", errors="ignore")


def _extract_pdf_text_tokens_stdlib(pdf_bytes: bytes) -> List[str]:
    """
    Pure-Python stdlib PDF text extractor for FlateDecode content streams.
    Scans decompressed streams for text operators (Tj, TJ) and returns per-stream
    joined text blocks. Fast enough for 273-page ICE Report 114 (<0.5s).
    """
    chunks: List[str] = []
    try:
        from pypdf import PdfReader  # type: ignore
        reader = PdfReader(io.BytesIO(pdf_bytes))
        pypdf_chunks: List[str] = []
        found_dx = False
        for idx, pg in enumerate(reader.pages):
            txt = pg.extract_text() or ""
            txt_u = txt.upper()
            is_dx_page = ("TOTALS FOR DX" in txt_u) or ("US DOLLAR INDEX" in txt_u)
            if is_dx_page:
                found_dx = True
            if idx < 3 or is_dx_page:
                pypdf_chunks.append(txt)
        if found_dx and pypdf_chunks:
            return pypdf_chunks
    except Exception:
        pass

    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", pdf_bytes, re.DOTALL):
        raw_stream = m.group(1)
        data: Optional[bytes] = None
        if b"BT" in raw_stream and (b"Tj" in raw_stream or b"TJ" in raw_stream):
            data = raw_stream
        else:
            try:
                dec = zlib.decompress(raw_stream)
                if b"BT" in dec and (b"Tj" in dec or b"TJ" in dec):
                    data = dec
            except Exception:
                try:
                    dec = zlib.decompress(raw_stream, -zlib.MAX_WBITS)
                    if b"BT" in dec and (b"Tj" in dec or b"TJ" in dec):
                        data = dec
                except Exception:
                    continue
        if not data:
            continue

        is_relevant = (
            len(chunks) < 3
            or b"Totals for DX" in data
            or b"US DOLLAR INDEX" in data
            or b"DX-" in data
            or b"Trade Date" in data
            or b"TRADE DATE" in data
        )
        if not is_relevant:
            continue

        parts: List[str] = []
        for tok in re.finditer(rb"\((?:\\.|[^\\()])*\)|\[(?:[^\[\]]|\((?:\\.|[^\\()])*\))*\]\s*TJ", data):
            seg = tok.group(0)
            if seg.startswith(b"["):
                inner = []
                for lit in re.finditer(rb"\(((?:\\.|[^\\()])*)\)", seg):
                    inner.append(_unescape_pdf_literal(lit.group(1)))
                if inner:
                    parts.append("".join(inner))
            else:
                parts.append(_unescape_pdf_literal(seg[1:-1]))
        if parts:
            chunks.append(" ".join(parts))

    return chunks


def parse_ice_report_114_bytes(
    raw_bytes: bytes, content_type: str = ""
) -> Optional[Tuple[Optional[str], int, int, int]]:
    """
    Parses ICE Report 114 (`https://www.ice.com/report/114`) PDF or HTML response.
    Extracts:
      - trade_date_iso (if found in report header)
      - total_oi (from `Totals for DX` row, or sum of `DX <MONYY>` expiry rows)
      - oi_change (exact `Open Interest Change` from `Totals for DX` row, or sum of expiry rows)
      - contract_count (number of DX expiry rows found)
    Returns (trade_date_iso_or_None, total_oi, oi_change, contract_count) or None.
    """
    if not raw_bytes:
        return None

    is_pdf = raw_bytes[:5] == b"%PDF-" or "pdf" in (content_type or "").lower()
    if is_pdf:
        text_blocks = _extract_pdf_text_tokens_stdlib(raw_bytes)
        full_text = "\n".join(text_blocks)
    else:
        html_txt = raw_bytes.decode("utf-8", errors="ignore")
        full_text = re.sub(r"<[^>]+>", " ", html_txt)

    if not full_text:
        return None

    dt_iso: Optional[str] = None
    for pat in (
        r"(?:Trade\s*Date|Report\s*Date|As\s*of\s*Date|Business\s*Date)\s*[:\-]?\s*([A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}|\d{1,2}[/\-][A-Za-z]{3}[/\-]\d{2,4}|\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2})",
        r"Preliminary\s+Open\s+Interest[^\n]{0,80}?(\d{1,2}[/\-][A-Za-z]{3}[/\-]\d{2,4}|[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}|\d{1,2}/\d{1,2}/\d{4})",
    ):
        m_dt = re.search(pat, full_text[:12000], re.IGNORECASE)
        if m_dt:
            dt_iso = _parse_trade_date_str(m_dt.group(1))
            if dt_iso:
                break

    norm = re.sub(r"[ \t\r\n]+", " ", full_text)

    sec_m = re.search(
        r"DX\s*-\s*US\s+DOLLAR\s+INDEX\s+FUTURES(.{0,3500}?)Totals\s+for\s+DX\s+([\d,]+)\s+([+\-\(\)\d,]+)",
        norm,
        re.IGNORECASE,
    )
    if sec_m:
        body_block = sec_m.group(1)
        tot_oi = _parse_int_safe(sec_m.group(2))
        tot_chg = _parse_int_safe(sec_m.group(3))
        exp_matches = re.findall(r"\bDX\s+(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\d{2}\b", body_block, re.IGNORECASE)
        if tot_oi is not None and tot_oi > 0 and tot_chg is not None:
            return (dt_iso, tot_oi, tot_chg, max(1, len(exp_matches)))

    tot_m = re.search(r"Totals\s+for\s+DX\s+([\d,]+)\s+([+\-\(\)\d,]+)", norm, re.IGNORECASE)
    if tot_m:
        tot_oi = _parse_int_safe(tot_m.group(1))
        tot_chg = _parse_int_safe(tot_m.group(2))
        if tot_oi is not None and tot_oi > 0 and tot_chg is not None:
            return (dt_iso, tot_oi, tot_chg, 1)

    row_matches = re.findall(
        r"\bDX\s+(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\d{2}\s+([\d,]+)\s+([+\-\(\)\d,]+)",
        norm,
        re.IGNORECASE,
    )
    if row_matches:
        sum_oi = 0
        sum_chg = 0
        valid_cnt = 0
        for oi_s, chg_s in row_matches:
            oi_v = _parse_int_safe(oi_s)
            chg_v = _parse_int_safe(chg_s)
            if oi_v is not None and oi_v >= 0:
                sum_oi += oi_v
                sum_chg += (chg_v if chg_v is not None else 0)
                valid_cnt += 1
        if sum_oi > 0 and valid_cnt > 0:
            return (dt_iso, sum_oi, sum_chg, valid_cnt)

    return None


def _try_ice_report_114(
    context: Any = None,
) -> Tuple[Optional[Tuple[Optional[str], int, int, int, str]], str]:
    """
    Tier 1: Authoritative ICE Futures U.S. Report 114 (`https://www.ice.com/report/114`).
    Returns ((trade_date_iso_or_None, total_oi, official_oi_change, contract_count, method), err_msg).
    Tries direct HTTP first, then Playwright browser context request (inherits Akamai/session cookies).
    """
    errors: List[str] = []

    try:
        req = urllib.request.Request(
            ICE_REPORT_114_URL,
            headers={
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
                ),
                "Accept": "application/pdf,text/html,application/xhtml+xml,*/*;q=0.8",
                "Accept-Language": "en-US,en;q=0.9",
                "Referer": "https://www.ice.com/marketdata/reports/114",
            },
        )
        with urllib.request.urlopen(req, timeout=35) as resp:
            ctype = resp.headers.get("Content-Type", "")
            raw = resp.read()
            parsed = parse_ice_report_114_bytes(raw, ctype)
            if parsed:
                dt_iso, tot_oi, tot_chg, cnt = parsed
                return (dt_iso, tot_oi, tot_chg, cnt, "ice_report_114_http"), ""
            errors.append(f"direct HTTP parsed 0 DX rows (bytes={len(raw)}, ctype={ctype})")
    except Exception as exc:
        errors.append(f"direct HTTP error: {exc}")

    if context is not None:
        page = None
        try:
            resp = context.request.get(
                ICE_REPORT_114_URL,
                headers={
                    "Accept": "application/pdf,text/html,application/xhtml+xml,*/*;q=0.8",
                    "Referer": "https://www.ice.com/marketdata/reports/114",
                },
                timeout=35000,
            )
            if resp.ok:
                ctype = resp.headers.get("content-type", "")
                raw = resp.body()
                parsed = parse_ice_report_114_bytes(raw, ctype)
                if parsed:
                    dt_iso, tot_oi, tot_chg, cnt = parsed
                    return (dt_iso, tot_oi, tot_chg, cnt, "ice_report_114_pw_req"), ""
                errors.append(f"pw request parsed 0 DX rows (bytes={len(raw)}, ctype={ctype})")
            else:
                errors.append(f"pw request HTTP {resp.status}")

            page = context.new_page()
            captured_pdf: List[Tuple[bytes, str]] = []

            def on_resp(r: Any) -> None:
                try:
                    u = r.url.lower()
                    ct = (r.headers.get("content-type") or "").lower()
                    if ("report/114" in u or "pdf" in ct) and r.status == 200:
                        body = r.body()
                        if body and len(body) > 1000:
                            captured_pdf.append((body, ct))
                except Exception:
                    pass

            page.on("response", on_resp)
            page.goto("https://www.ice.com/marketdata/reports/114", wait_until="domcontentloaded", timeout=30000)
            page.wait_for_timeout(3000)
            for sel in ("#onetrust-accept-btn-handler", "button:has-text('Accept All')"):
                try:
                    loc = page.locator(sel).first
                    if loc.is_visible(timeout=1000):
                        loc.click(timeout=1500)
                        page.wait_for_timeout(1000)
                        break
                except Exception:
                    pass

            resp2 = context.request.get(ICE_REPORT_114_URL, timeout=35000)
            if resp2.ok:
                parsed2 = parse_ice_report_114_bytes(resp2.body(), resp2.headers.get("content-type", ""))
                if parsed2:
                    dt_iso, tot_oi, tot_chg, cnt = parsed2
                    return (dt_iso, tot_oi, tot_chg, cnt, "ice_report_114_pw_cookie"), ""

            for body, ct in captured_pdf:
                parsed3 = parse_ice_report_114_bytes(body, ct)
                if parsed3:
                    dt_iso, tot_oi, tot_chg, cnt = parsed3
                    return (dt_iso, tot_oi, tot_chg, cnt, "ice_report_114_pw_capture"), ""
        except Exception as exc:
            errors.append(f"pw report/114 error: {exc}")
        finally:
            if page is not None:
                try:
                    page.close()
                except Exception:
                    pass

    return None, "; ".join(errors)


def _try_ice_official_page(context: Any) -> Tuple[Optional[Tuple[Optional[str], int, int, int, str]], str]:
    """Tier 1: ICE official US Dollar Index Futures data page."""
    page = context.new_page()
    captured_json: List[Any] = []

    def on_response(resp: Any) -> None:
        try:
            u = resp.url.lower()
            if resp.status == 200 and (
                "ice/proxy" in u or "delayedmarkets" in u or "marketdata" in u or "194" in u
            ):
                ct = (resp.headers.get("content-type") or "").lower()
                if "json" in ct or "text/plain" in ct:
                    data = resp.json()
                    if data:
                        captured_json.append(data)
        except Exception:
            pass

    page.on("response", on_response)
    try:
        page.goto(ICE_DXY_URL, wait_until="domcontentloaded", timeout=35000)
        # Dismiss OneTrust cookie banner if shown so ICE proxy XHR fires cleanly
        for sel in ("#onetrust-accept-btn-handler", "button:has-text('Accept All')", "button:has-text('Accept Cookies')"):
            try:
                btn = page.locator(sel).first
                if btn.is_visible(timeout=2500):
                    btn.click(timeout=2500)
                    break
            except Exception:
                pass
        try:
            page.wait_for_selector("table tbody tr", timeout=15000)
        except Exception:
            pass
        page.wait_for_timeout(3500)

        dom_result = page.evaluate(
            """() => {
                const tables = Array.from(document.querySelectorAll('table'));
                let best = null;
                for (const tbl of tables) {
                    const hdrs = Array.from(tbl.querySelectorAll('thead th, tr th')).map(th => (th.innerText || '').trim().toLowerCase());
                    if (!hdrs.length) continue;
                    const oiIdx = hdrs.findIndex(h => h === 'oi' || h.includes('open interest') || h.includes('open int'));
                    if (oiIdx < 0) continue;
                    const volIdx = hdrs.findIndex(h => h.includes('vol'));
                    const rows = Array.from(tbl.querySelectorAll('tbody tr'));
                    let volSum = 0, oiSum = 0, cnt = 0;
                    for (const tr of rows) {
                        const tds = Array.from(tr.querySelectorAll('td')).map(td => (td.innerText || '').trim());
                        if (tds.length <= oiIdx) continue;
                        const firstCell = (tds[0] || '').toLowerCase();
                        if (firstCell.includes('total')) continue;
                        const oiRaw = (tds[oiIdx] || '').replace(/,/g, '').trim();
                        const oiNum = Number(oiRaw);
                        if (!Number.isFinite(oiNum) || oiNum < 0 || oiRaw === '' || oiRaw === '-') continue;
                        const volRaw = volIdx >= 0 && tds[volIdx] ? tds[volIdx].replace(/,/g, '').trim() : '0';
                        const volNum = Number(volRaw);
                        oiSum += Math.round(oiNum);
                        if (Number.isFinite(volNum) && volNum > 0) volSum += Math.round(volNum);
                        cnt++;
                    }
                    if (cnt > 0 && oiSum >= 5000 && (!best || oiSum > best.oiSum)) {
                        best = { volSum, oiSum, cnt };
                    }
                }
                const pageText = (document.body && document.body.innerText) ? document.body.innerText.slice(0, 6000) : '';
                return { best, pageText };
            }"""
        )

        json_hit = _extract_ice_from_json_payloads(captured_json)
        if json_hit:
            dt_iso, vol_t, oi_t, cnt = json_hit
            return (dt_iso, vol_t, oi_t, cnt, "ice_proxy_json"), ""

        if dom_result and dom_result.get("best"):
            b = dom_result["best"]
            dt_iso = None
            ptxt = str(dom_result.get("pageText") or "")
            for m in re.finditer(r"(?:as of|trade date|end of day|prior day|updated)[^\n]{0,45}", ptxt, flags=re.IGNORECASE):
                parsed = _parse_trade_date_str(m.group(0))
                if parsed:
                    dt_iso = parsed
                    break
            return (dt_iso, int(b["volSum"]), int(b["oiSum"]), int(b["cnt"]), "ice_dom_table"), ""

        return None, f"ice.com returned no valid OI rows (captured_json={len(captured_json)})"
    except Exception as exc:
        return None, f"ice.com error: {exc}"
    finally:
        try:
            page.close()
        except Exception:
            pass


def _try_barchart_dx_pages(context: Any) -> Tuple[Optional[Tuple[Optional[str], int, int, int, str]], str]:
    """
    Tier 2 & 3: Barchart ICE/US U.S. Dollar Index Futures (`DX*0/futures-prices` + `DX*0`).
    Captures `/proxies/core-api/v1/quotes/get` JSON first, then falls back to DOM table / overview text.
    """
    errors: List[str] = []

    # Tier 2: All Active DX Futures Contracts Table
    page = context.new_page()
    captured_json: List[Any] = []

    def on_response(resp: Any) -> None:
        try:
            u = resp.url.lower()
            if resp.status == 200 and ("core-api/v1/quotes" in u or "quotes/get" in u):
                ct = (resp.headers.get("content-type") or "").lower()
                if "json" in ct:
                    data = resp.json()
                    if data:
                        captured_json.append(data)
        except Exception:
            pass

    page.on("response", on_response)
    try:
        page.goto(BARCHART_DX_ALL_URL, wait_until="domcontentloaded", timeout=40000)
        try:
            page.wait_for_selector("table tbody tr, bc-data-grid", timeout=18000)
        except Exception:
            pass
        page.wait_for_timeout(4500)

        json_hit = _extract_barchart_dx_json(captured_json)
        if json_hit:
            dt_iso, vol_t, oi_t, cnt = json_hit
            return (dt_iso, vol_t, oi_t, cnt, "barchart_dx_all_json"), ""

        # DOM extraction (also traverses open shadow DOM inside Barchart bc-data-grid)
        dom_res = page.evaluate(
            """() => {
                function collectTables(root, out) {
                    if (!root) return;
                    const tbls = root.querySelectorAll ? root.querySelectorAll('table') : [];
                    for (const t of tbls) out.push(t);
                    const all = root.querySelectorAll ? root.querySelectorAll('*') : [];
                    for (const el of all) {
                        if (el.shadowRoot) collectTables(el.shadowRoot, out);
                    }
                }
                const tables = [];
                collectTables(document, tables);
                const dxRe = /\\bDX[FGHJKMNQUVXZ]\\d{2}\\b/i;
                let best = null;
                for (const tbl of tables) {
                    const hdrs = Array.from(tbl.querySelectorAll('thead th, tr th')).map(th => (th.innerText || th.textContent || '').trim().toLowerCase());
                    if (!hdrs.length) continue;
                    const oiIdx = hdrs.findIndex(h => h.includes('open int') || h === 'oi');
                    if (oiIdx < 0) continue;
                    const volIdx = hdrs.findIndex(h => h.includes('vol'));
                    const rows = Array.from(tbl.querySelectorAll('tbody tr, tr'));
                    let volSum = 0, oiSum = 0, cnt = 0;
                    for (const tr of rows) {
                        const tds = Array.from(tr.querySelectorAll('td')).map(td => (td.innerText || td.textContent || '').trim());
                        if (tds.length <= oiIdx) continue;
                        const rowTxt = tds.join(' ');
                        if (!dxRe.test(rowTxt)) continue;
                        const oiNum = Number((tds[oiIdx] || '').replace(/,/g, '').trim());
                        if (!Number.isFinite(oiNum) || oiNum < 0) continue;
                        const volNum = volIdx >= 0 ? Number((tds[volIdx] || '').replace(/,/g, '').trim()) : 0;
                        oiSum += Math.round(oiNum);
                        if (Number.isFinite(volNum) && volNum > 0) volSum += Math.round(volNum);
                        cnt++;
                    }
                    if (cnt > 0 && oiSum >= 5000 && (!best || oiSum > best.oiSum)) {
                        best = { volSum, oiSum, cnt };
                    }
                }
                const bodyTxt = (document.body && document.body.innerText) ? document.body.innerText.slice(0, 8000) : '';
                return { best, bodyTxt };
            }"""
        )

        if dom_res and dom_res.get("best"):
            b = dom_res["best"]
            dt_iso = None
            btxt = str(dom_res.get("bodyTxt") or "")
            m_hdr = re.search(r"Prices for\s+[A-Za-z]{3},?\s+([A-Za-z]{3,9}\s+\d{1,2}(?:st|nd|rd|th)?,?\s+\d{4})", btxt)
            if m_hdr:
                clean_dt = re.sub(r"(\d+)(?:st|nd|rd|th)", r"\1", m_hdr.group(1))
                dt_iso = _parse_trade_date_str(clean_dt)
            if not dt_iso:
                m_short = re.search(r"(\d{2}/\d{2}/\d{2})\s*\[ICE/US\]", btxt)
                if m_short and m_short.group(1):
                    dt_iso = _parse_trade_date_str(m_short.group(1))
            return (dt_iso, int(b["volSum"]), int(b["oiSum"]), int(b["cnt"]), "barchart_dx_all_dom"), ""

        errors.append(f"barchart futures-prices had no OI rows (captured_json={len(captured_json)})")
    except Exception as exc:
        errors.append(f"barchart futures-prices error: {exc}")
    finally:
        try:
            page.close()
        except Exception:
            pass

    # Tier 3: Barchart Front-Month Overview Page (`DX*0`)
    page2 = context.new_page()
    try:
        page2.goto(BARCHART_DX_OVERVIEW_URL, wait_until="domcontentloaded", timeout=35000)
        page2.wait_for_timeout(3500)
        txt = page2.evaluate("() => (document.body && document.body.innerText) ? document.body.innerText.slice(0, 12000) : ''") or ""
        m_oi = re.search(r"Open Interest\s+([\d,]+)", txt, flags=re.IGNORECASE)
        m_vol = re.search(r"\bVolume\s+([\d,]+)", txt, flags=re.IGNORECASE)
        oi_v = _parse_int_safe(m_oi.group(1)) if m_oi else None
        vol_v = _parse_int_safe(m_vol.group(1)) if m_vol else 0
        if oi_v and oi_v >= 5000:
            dt_iso = None
            m_dt = re.search(r"(\d{2}/\d{2}/\d{2})\s*\[ICE/US\]", txt)
            if m_dt:
                dt_iso = _parse_trade_date_str(m_dt.group(1))
            return (dt_iso, max(0, vol_v or 0), oi_v, 1, "barchart_dx_front_overview"), ""
        errors.append("barchart overview page had no Open Interest match")
    except Exception as exc:
        errors.append(f"barchart overview error: {exc}")
    finally:
        try:
            page2.close()
        except Exception:
            pass

    return None, "; ".join(errors)


def fetch_ice_dxy_playwright(
    fallback_trade_date: str,
) -> Tuple[Optional[Tuple[str, int, int, Optional[int]]], Dict[str, Any]]:
    """
    Fetches ICE Futures U.S. Dollar Index (DX) Open Interest, official OI Change & Daily Volume:
      1) ICE Report 114 (`https://www.ice.com/report/114`) — Authoritative `Totals for DX` OI & OI Change
      2) ICE Official Data Page (`ice.com/products/194/US-Dollar-Index-Futures/data`) — Volume enrichment / fallback
      3) Barchart ICE/US All-Contracts Table (`barchart.com/futures/quotes/DX*0/futures-prices`) — Volume enrichment / fallback
    Returns ((trade_date_iso, total_volume, total_oi, official_oi_change_or_None) or None, stats_dict).
    """
    stats: Dict[str, Any] = {
        "ok": False,
        "method": "",
        "date": "",
        "volume": 0,
        "oi": 0,
        "oi_change": None,
        "contracts": 0,
        "attempts": [],
        "error": "",
    }

    report114_hit: Optional[Tuple[Optional[str], int, int, int, str]] = None
    vol_fallback_hit: Optional[Tuple[Optional[str], int, int, int, str]] = None
    attempt_errors: List[str] = []

    has_playwright = True
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        has_playwright = False

    if not has_playwright:
        report114_hit, err0 = _try_ice_report_114(context=None)
        stats["attempts"].append({"source": "ice_report_114_http", "ok": bool(report114_hit), "error": err0})
        if err0:
            attempt_errors.append(err0)
        if not report114_hit:
            stats["error"] = " | ".join(attempt_errors) or "playwright not installed and direct ICE Report 114 failed"
            print(f"  [ice-skip] {stats['error']}", file=sys.stderr)
            return None, stats
    else:
        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(
                    headless=True,
                    args=[
                        "--disable-blink-features=AutomationControlled",
                        "--no-sandbox",
                        "--disable-dev-shm-usage",
                    ],
                )
                context = browser.new_context(
                    user_agent=(
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                        "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
                    ),
                    viewport={"width": 1440, "height": 900},
                    locale="en-US",
                )
                context.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined});")

                report114_hit, err114 = _try_ice_report_114(context)
                stats["attempts"].append({"source": "ice_report_114", "ok": bool(report114_hit), "error": err114})
                if err114:
                    attempt_errors.append(err114)

                vol_fallback_hit, err1 = _try_ice_official_page(context)
                stats["attempts"].append({"source": "ice_official", "ok": bool(vol_fallback_hit), "error": err1})
                if err1 and not report114_hit:
                    attempt_errors.append(err1)

                if not vol_fallback_hit:
                    vol_fallback_hit, err2 = _try_barchart_dx_pages(context)
                    stats["attempts"].append({"source": "barchart_ice_us", "ok": bool(vol_fallback_hit), "error": err2})
                    if err2 and not report114_hit:
                        attempt_errors.append(err2)

                browser.close()
        except Exception as exc:
            err_msg = f"playwright launch/runtime error: {exc}"
            attempt_errors.append(err_msg)
            if not report114_hit:
                stats["error"] = " | ".join(attempt_errors)
                print(f"  [ice-warn] {stats['error']}", file=sys.stderr)
                return None, stats

    dt_iso: Optional[str] = None
    vol_total = 0
    oi_total = 0
    oi_chg_official: Optional[int] = None
    row_cnt = 0
    method = ""

    if report114_hit:
        dt_iso, oi_total, oi_chg_official, row_cnt, method = report114_hit
        if vol_fallback_hit:
            fb_dt, fb_vol, _fb_oi, _fb_cnt, fb_method = vol_fallback_hit
            if fb_vol > 0:
                vol_total = fb_vol
                method = f"{method}+{fb_method}_vol"
            if not dt_iso and fb_dt:
                dt_iso = fb_dt

        # Mathematical sanity guard: a single day's DXY OI change cannot plausibly exceed
        # 25% of total OI or > 1.5x daily volume (prevents PDF column misalignment spikes like +14,610 on 5,821 vol)
        if oi_chg_official is not None:
            implausible_vs_oi = oi_total > 0 and abs(oi_chg_official) > int(oi_total * 0.25)
            implausible_vs_vol = vol_total > 0 and abs(oi_chg_official) > max(int(vol_total * 1.5), 2500)
            if implausible_vs_oi or implausible_vs_vol:
                print(
                    f"  [ice-sanity] Rejecting implausible ICE Report 114 oi_change={oi_chg_official:+,} "
                    f"(vol={vol_total:,}, oi={oi_total:,}); using OI delta fallback instead.",
                    file=sys.stderr,
                )
                oi_chg_official = None
    elif vol_fallback_hit:
        dt_iso, vol_total, oi_total, row_cnt, method = vol_fallback_hit
    else:
        stats["error"] = " | ".join(attempt_errors) or "All ICE DXY sources returned no valid OI rows"
        print(f"  [ice-warn] {stats['error']}", file=sys.stderr)
        return None, stats

    used_fallback_date = False
    if not dt_iso:
        used_fallback_date = True
        if fallback_trade_date:
            dt_iso = fallback_trade_date
        else:
            d = datetime.datetime.now(datetime.timezone.utc).date() - datetime.timedelta(days=1)
            while d.weekday() >= 5:
                d -= datetime.timedelta(days=1)
            dt_iso = d.isoformat()

    stats.update({
        "ok": True,
        "method": method,
        "date": dt_iso,
        "used_fallback_date": used_fallback_date,
        "volume": vol_total,
        "oi": oi_total,
        "oi_change": oi_chg_official,
        "contracts": row_cnt,
        "error": "",
    })
    chg_lbl = f"{oi_chg_official:+,}" if oi_chg_official is not None else "computed"
    print(f"  [ice-dxy] {method} -> date={dt_iso}, vol={vol_total:,}, oi={oi_total:,}, oi_chg={chg_lbl} ({row_cnt} expiries)")
    return (dt_iso, vol_total, oi_total, oi_chg_official), stats


# ---------------------------------------------------------------------------
# History Merge, OI Change Recalculation & Latest Summary Builder
# ---------------------------------------------------------------------------
def _days_between_iso(d1: str, d2: str) -> int:
    try:
        return abs((datetime.date.fromisoformat(d2) - datetime.date.fromisoformat(d1)).days)
    except Exception:
        return 9999


def merge_contract_history(
    existing_rows: List[List[Any]],
    incoming_by_date: Dict[str, Tuple[int, int, Optional[int]]],
) -> Tuple[List[List[Any]], int]:
    """
    Merge-safe upsert of [date_iso, volume, oi, oi_change] rows sorted chronologically.
    - Uses exchange-published official `oi_change` directly whenever available (matches
      CME Group & ICE Report 114 exactly, including clearing adjustments).
    - Preserves historical Excel OI change values for untouched baseline dates.
    - Guards fallback `oi - prev_oi` calculation against multi-week calendar gaps so
      missing history can never create fake OI change spikes.
    Returns (merged_rows, changed_count).
    """
    by_date: Dict[str, List[Any]] = {}
    for r in existing_rows:
        if isinstance(r, list) and len(r) >= 4:
            dt_iso = str(r[0]).strip()
            if re.match(r"^\d{4}-\d{2}-\d{2}$", dt_iso):
                by_date[dt_iso] = [dt_iso, int(r[1]), int(r[2]), int(r[3]), False, False]

    changed = 0
    for dt_iso, item in incoming_by_date.items():
        if len(item) == 3:
            vol, oi, official_chg = item
        else:
            vol, oi = item[0], item[1]
            official_chg = None
        if oi <= 0:
            continue
        prev = by_date.get(dt_iso)
        eff_vol = int(vol) if int(vol) > 0 else (int(prev[1]) if prev is not None else 0)
        needs_update = (
            prev is None
            or prev[1] != eff_vol
            or prev[2] != int(oi)
            or (official_chg is not None and prev[3] != int(official_chg))
        )
        if needs_update:
            by_date[dt_iso] = [
                dt_iso,
                eff_vol,
                int(oi),
                int(official_chg) if official_chg is not None else (int(prev[3]) if prev is not None else 0),
                True,
                official_chg is not None,
            ]
            changed += 1

    sorted_dates = sorted(by_date.keys())
    out: List[List[Any]] = []
    prev_oi: Optional[int] = None
    prev_dt: Optional[str] = None
    prev_touched = False

    for dt_iso in sorted_dates:
        _d, vol, oi, orig_chg, is_touched, has_official = by_date[dt_iso]
        if has_official:
            chg = orig_chg
        elif is_touched or prev_touched:
            if prev_oi is not None and prev_dt is not None and _days_between_iso(prev_dt, dt_iso) <= MAX_FALLBACK_DELTA_GAP_DAYS:
                chg = oi - prev_oi
            else:
                chg = 0
        else:
            chg = orig_chg
        out.append([dt_iso, vol, oi, chg])
        prev_oi = oi
        prev_dt = dt_iso
        prev_touched = is_touched

    return out, changed


def build_latest_summary(
    histories: Dict[str, List[List[Any]]],
    now_iso: str,
    sync_source: str,
) -> Dict[str, Any]:
    items: List[Dict[str, Any]] = []
    latest_dates: List[str] = []

    for meta in CONTRACTS:
        cid = meta["id"]
        rows = histories.get(cid, [])
        if rows:
            last = rows[-1]
            dt_iso, vol, oi, chg = last[0], int(last[1]), int(last[2]), int(last[3])
            prev_oi = (oi - chg) if (oi - chg) > 0 else (int(rows[-2][2]) if len(rows) >= 2 else 0)
            chg_pct = round((chg / prev_oi) * 100.0, 2) if prev_oi > 0 else 0.0
            oi_5d_chg = int(sum(int(r[3]) for r in rows[-5:]))
            spark = [int(r[2]) for r in rows[-11:]]
            latest_dates.append(dt_iso)
        else:
            dt_iso, vol, oi, chg, chg_pct, oi_5d_chg, spark = "", 0, 0, 0, 0.0, 0, []

        items.append({
            "id": cid,
            "name": meta["name"],
            "category": meta["category"],
            "exchange": meta["exchange"],
            "code": meta["code"],
            "chart_symbol": meta["chart_symbol"],
            "date": dt_iso,
            "volume": vol,
            "oi": oi,
            "oi_change": chg,
            "oi_change_pct": chg_pct,
            "oi_5d_change": oi_5d_chg,
            "rows": len(rows),
            "sparkline_11d": spark,
        })

    return {
        "version": 1,
        "updated_at": now_iso,
        "trade_date": max(latest_dates) if latest_dates else "",
        "source": sync_source,
        "contracts": items,
    }


# ---------------------------------------------------------------------------
# Auto-Generated Downloadable Master Excel Workbook (Macro-Free .xlsx)
# ---------------------------------------------------------------------------
def _iso_to_excel_date(dt_iso: Any) -> Any:
    s = str(dt_iso or "").strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        try:
            return datetime.date.fromisoformat(s)
        except ValueError:
            pass
    return s


def _fmt_dd_mmm_yyyy(dt_iso: Any) -> str:
    s = str(dt_iso or "").strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        try:
            return datetime.date.fromisoformat(s).strftime("%d-%b-%Y")
        except ValueError:
            pass
    return s or "-"


def build_master_excel_bytes(
    latest_payload: Dict[str, Any],
    histories: Dict[str, List[List[Any]]],
) -> Optional[bytes]:
    if not HAS_OPENPYXL:
        print("  [excel-skip] openpyxl not installed; skipping Open_Interest_Master.xlsx generation", file=sys.stderr)
        return None

    wb = openpyxl.Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.views.sheetView[0].showGridLines = True

    fill_title = PatternFill("solid", fgColor="0F172A")
    fill_pos = PatternFill("solid", fgColor="DCFCE7")
    fill_neg = PatternFill("solid", fgColor="FEE2E2")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

    # 4-Color Sequential Category Heading Palette (Top Category Banner, Sub-Header Fill) — matched to COT Excel
    cat_palette = [
        (PatternFill("solid", fgColor="1E3A8A"), PatternFill("solid", fgColor="2B4C9E")),  # Deep Navy / Indigo
        (PatternFill("solid", fgColor="0F766E"), PatternFill("solid", fgColor="148F84")),  # Deep Teal
        (PatternFill("solid", fgColor="5B21B6"), PatternFill("solid", fgColor="6D28D9")),  # Royal Purple
        (PatternFill("solid", fgColor="9A3412"), PatternFill("solid", fgColor="B45309")),  # Warm Amber-Brown
    ]

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, color="CBD5E1")
    font_cat = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_reg = Font(name="Calibri", size=10, color="1E293B")
    font_pos = Font(name="Calibri", size=10, bold=True, color="166534")
    font_neg = Font(name="Calibri", size=10, bold=True, color="991B1B")

    thin_side = Side(style="thin", color="CBD5E1")
    thin_hdr = Side(style="thin", color="94A3B8")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_hdr = Border(left=thin_hdr, right=thin_hdr, top=thin_hdr, bottom=thin_hdr)

    ws_dash.merge_cells("A1:J1")
    ws_dash["A1"] = "BarReplay — Futures Open Interest & Daily Volume Master (CME Group + ICE DXY)"
    ws_dash["A1"].font = font_title
    ws_dash["A1"].fill = fill_title
    ws_dash["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[1].height = 28

    ws_dash.merge_cells("A2:J2")
    ws_dash["A2"] = (
        f"Latest Trade Date: {_fmt_dd_mmm_yyyy(latest_payload.get('trade_date'))}   |   "
        f"Contracts: {len(CONTRACTS)} (1 ICE + {len(CONTRACTS) - 1} CME)   |   Auto-Synced UTC: {latest_payload.get('updated_at')}"
    )
    ws_dash["A2"].font = font_sub
    ws_dash["A2"].fill = fill_title
    ws_dash["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 20

    headers = [
        "Contract", "ID", "Exchange", "Code", "Trade Date",
        "Daily Volume", "Open Interest", "Daily OI Change", "OI Change %", "5D OI Change",
    ]
    col_widths = [34, 14, 10, 8, 14, 15, 16, 16, 13, 15]
    for idx, width in enumerate(col_widths, start=1):
        ws_dash.column_dimensions[get_column_letter(idx)].width = width

    row_idx = 4
    cat_order = ["DOLLAR", "METALS", "ENERGY", "FOREX", "INDICES", "RATES"]
    cat_labels = {
        "DOLLAR": "DOLLAR INDEX (ICE FUTURES U.S.)",
        "METALS": "METALS (CME / COMEX / NYMEX)",
        "ENERGY": "ENERGY (CME / NYMEX)",
        "FOREX": "FOREX FUTURES (CME)",
        "INDICES": "EQUITY INDICES (CME / CBOT)",
        "RATES": "INTEREST RATES (CME / CBOT)",
    }
    cat_fill_map: Dict[str, Tuple[PatternFill, PatternFill]] = {
        cat: cat_palette[i % len(cat_palette)] for i, cat in enumerate(cat_order)
    }

    by_cat: Dict[str, List[Dict[str, Any]]] = {c: [] for c in cat_order}
    for item in latest_payload.get("contracts", []):
        by_cat.setdefault(item["category"], []).append(item)

    for cat in cat_order:
        group = by_cat.get(cat, [])
        if not group:
            continue
        top_fill, sub_fill = cat_fill_map[cat]
        ws_dash.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=10)
        for ci in range(1, 11):
            ws_dash.cell(row=row_idx, column=ci).fill = top_fill
            ws_dash.cell(row=row_idx, column=ci).border = border_hdr
        c_cell = ws_dash.cell(row=row_idx, column=1, value=cat_labels.get(cat, cat))
        c_cell.font = font_cat
        c_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash.row_dimensions[row_idx].height = 22
        row_idx += 1

        for col_i, h_txt in enumerate(headers, start=1):
            hc = ws_dash.cell(row=row_idx, column=col_i, value=h_txt)
            hc.font = font_hdr
            hc.fill = sub_fill
            hc.alignment = Alignment(horizontal="left" if col_i == 1 else "center", vertical="center")
            hc.border = border_hdr
        ws_dash.row_dimensions[row_idx].height = 20
        row_idx += 1

        for z_i, item in enumerate(group):
            dt_val = _iso_to_excel_date(item["date"]) if item["date"] else "-"
            vals = [
                item["name"],
                item["id"],
                item["exchange"],
                item["code"],
                dt_val,
                item["volume"],
                item["oi"],
                item["oi_change"],
                (item["oi_change_pct"] / 100.0) if item["date"] else 0.0,
                item["oi_5d_change"],
            ]
            for col_i, val in enumerate(vals, start=1):
                cell = ws_dash.cell(row=row_idx, column=col_i, value=val)
                cell.border = border_cell
                if z_i % 2 == 1:
                    cell.fill = fill_zebra
                if col_i == 1:
                    cell.font = font_bold
                elif col_i in (8, 9, 10) and item["date"]:
                    num_val = item["oi_change"] if col_i in (8, 9) else item["oi_5d_change"]
                    if num_val > 0:
                        cell.font = font_pos
                        cell.fill = fill_pos
                    elif num_val < 0:
                        cell.font = font_neg
                        cell.fill = fill_neg
                    else:
                        cell.font = font_reg
                else:
                    cell.font = font_reg

                if col_i == 5:
                    cell.number_format = "dd-mmm-yyyy"
                elif col_i in (6, 7):
                    cell.number_format = "#,##0"
                elif col_i in (8, 10):
                    cell.number_format = "+#,##0;-#,##0;0"
                elif col_i == 9:
                    cell.number_format = "+0.00%;-0.00%;0.00%"
                cell.alignment = Alignment(horizontal="left" if col_i == 1 else "center", vertical="center")
            ws_dash.row_dimensions[row_idx].height = 19
            row_idx += 1
        row_idx += 1

    ws_dash.freeze_panes = "A4"

    # Individual Contract History Sheets (Newest Date on Row 2, dd-mmm-yyyy dates, category-matched headers)
    for meta in CONTRACTS:
        cid = meta["id"]
        rows = histories.get(cid, [])
        tab_name = cid[:31]
        ws = wb.create_sheet(title=tab_name)
        top_fill, sub_fill = cat_fill_map.get(meta["category"], cat_palette[0])
        ws.append(["Date", "Daily Volume", "Futures Open Interest", "Change in Futures Open Interest"])
        for col_i in range(1, 5):
            hc = ws.cell(row=1, column=col_i)
            hc.font = font_hdr
            hc.fill = top_fill if col_i in (1, 3) else sub_fill
            hc.alignment = Alignment(horizontal="center", vertical="center")
            hc.border = border_hdr
        ws.row_dimensions[1].height = 22

        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 15
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 28

        # Write descending (newest at row 2)
        desc_rows = list(reversed(rows))
        align_center = Alignment(horizontal="center", vertical="center")
        for r_i, r in enumerate(desc_rows, start=2):
            c_dt = ws.cell(row=r_i, column=1, value=_iso_to_excel_date(r[0]))
            c_dt.number_format = "dd-mmm-yyyy"
            c_dt.alignment = align_center
            c_vol = ws.cell(row=r_i, column=2, value=int(r[1]))
            c_oi = ws.cell(row=r_i, column=3, value=int(r[2]))
            c_chg = ws.cell(row=r_i, column=4, value=int(r[3]))
            c_vol.number_format = "#,##0"
            c_oi.number_format = "#,##0"
            c_chg.number_format = "+#,##0;-#,##0;0"
            c_vol.alignment = align_center
            c_oi.alignment = align_center
            c_chg.alignment = align_center

        # Add clean 30-day chronological helper range in E:F (no blank spacer col) + native LineChart anchored at G1
        chart_rows = rows[-30:]
        if len(chart_rows) >= 2:
            c_fd = ws.cell(row=1, column=5, value="Chart Date")
            c_fd.font = font_hdr
            c_fd.fill = top_fill
            c_fd.alignment = Alignment(horizontal="center", vertical="center")
            c_fd.border = border_hdr
            c_fo = ws.cell(row=1, column=6, value="Open Interest (30D)")
            c_fo.font = font_hdr
            c_fo.fill = sub_fill
            c_fo.alignment = Alignment(horizontal="center", vertical="center")
            c_fo.border = border_hdr
            ws.column_dimensions["E"].width = 14
            ws.column_dimensions["F"].width = 20
            for c_i, cr in enumerate(chart_rows, start=2):
                cd = ws.cell(row=c_i, column=5, value=_iso_to_excel_date(cr[0]))
                cd.number_format = "dd-mmm-yyyy"
                cd.alignment = align_center
                coi = ws.cell(row=c_i, column=6, value=int(cr[2]))
                coi.number_format = "#,##0"
                coi.alignment = align_center

            chart = LineChart()
            chart.title = f"{meta['name']} — Open Interest (Last {len(chart_rows)} Trading Days)"
            chart.style = 10
            chart.y_axis.title = "Open Interest"
            chart.x_axis.title = "Date"
            chart.legend = None
            data_ref = Reference(ws, min_col=6, min_row=1, max_row=1 + len(chart_rows))
            cats_ref = Reference(ws, min_col=5, min_row=2, max_row=1 + len(chart_rows))
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.width = 19
            chart.height = 11.5
            ws.add_chart(chart, "G1")

        ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def append_step_summary(status_payload: Dict[str, Any], latest_payload: Dict[str, Any]) -> None:
    gh_sum = (os.environ.get("GITHUB_STEP_SUMMARY") or "").strip()
    if not gh_sum:
        return
    try:
        with open(gh_sum, "a", encoding="utf-8") as f:
            f.write(f"### Open Interest Sync (`{status_payload['status'].upper()}`)\n\n")
            f.write(f"- **Updated UTC:** `{status_payload['updated_at']}`\n")
            f.write(f"- **Mode:** `{status_payload['mode']}`\n")
            f.write(f"- **CME FTP:** ok=`{status_payload['cme'].get('files_ok', 0)}`, latest=`{status_payload['cme'].get('latest_trade_date', '-')}`\n")
            f.write(f"- **ICE DXY:** ok=`{status_payload['ice'].get('ok', False)}`, date=`{status_payload['ice'].get('date', '-')}`, oi=`{status_payload['ice'].get('oi', 0):,}`\n")
            f.write(f"- **Contracts Modified:** `{status_payload['contracts_updated']}` | **Excel Rebuilt:** `{status_payload['excel_uploaded']}`\n\n")
            f.write("| ID | Exch | Trade Date | Volume | Open Interest | Daily OI Chg |\n")
            f.write("|---|---|---|---:|---:|---:|\n")
            for c in latest_payload.get("contracts", []):
                f.write(
                    f"| `{c['id']}` | {c['exchange']} | {_fmt_dd_mmm_yyyy(c['date'])} | "
                    f"{c['volume']:,} | {c['oi']:,} | {c['oi_change']:+,} ({c['oi_change_pct']:+.2f}%) |\n"
                )
    except Exception:
        pass


def main() -> int:
    parser = argparse.ArgumentParser(description="Automated CME Group FTP + ICE DXY Open Interest Sync -> R2")
    parser.add_argument("--api", default=os.environ.get("BARREPLAY_API_URL", "https://api.barreplay.online"))
    parser.add_argument("--secret", default=os.environ.get("SYNC_SECRET", ""))
    parser.add_argument("--mode", default=os.environ.get("OI_MODE", "daily"), choices=["daily", "backfill"])
    parser.add_argument("--days-back", type=int, default=int(os.environ.get("OI_DAYS_BACK") or "7"))
    parser.add_argument("--start-date", default=(os.environ.get("OI_START_DATE") or "").strip())
    parser.add_argument("--end-date", default=(os.environ.get("OI_END_DATE") or "").strip())
    parser.add_argument("--skip-ice", action="store_true", default=(os.environ.get("OI_SKIP_ICE") == "1"))
    parser.add_argument("--skip-cme", action="store_true", default=(os.environ.get("OI_SKIP_CME") == "1"))
    parser.add_argument("--skip-excel", action="store_true", default=(os.environ.get("OI_SKIP_EXCEL") == "1"))
    parser.add_argument("--force-excel", action="store_true", default=(os.environ.get("OI_FORCE_EXCEL") == "1"), help="Force rebuilding Open_Interest_Master.xlsx even if 0 contracts changed")
    parser.add_argument("--dry-run", action="store_true", help="Fetch and merge without uploading to Worker")
    parser.add_argument("--out-local", default="", help="Optional local folder to save JSON & .xlsx outputs")
    args = parser.parse_args()

    api_base = args.api.strip().rstrip("/")
    sync_secret = args.secret.strip()
    if not args.dry_run and not sync_secret:
        print("ERROR: SYNC_SECRET is required unless --dry-run is set.", file=sys.stderr)
        return 1

    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    print(
        f"[BarReplay OI Sync] mode={args.mode}, days_back={args.days_back}, "
        f"start={args.start_date or '-'}, end={args.end_date or 'today'}, api={api_base}"
    )

    # 1. Load existing histories from R2 via Worker in parallel (merge-safe baseline preservation)
    histories: Dict[str, List[List[Any]]] = {meta["id"]: [] for meta in CONTRACTS}
    pre_modified_ids: set = set()

    def _dl_one(contract_id: str) -> Tuple[str, List[List[Any]]]:
        existing_obj = worker_download_json(api_base, sync_secret, contract_id)
        return contract_id, (list(existing_obj.get("rows", [])) if isinstance(existing_obj, dict) else [])

    with ThreadPoolExecutor(max_workers=8) as pool:
        futs = [pool.submit(_dl_one, m["id"]) for m in CONTRACTS]
        for fut in as_completed(futs):
            cid, loaded_rows = fut.result()
            histories[cid] = loaded_rows

    for meta in CONTRACTS:
        cid = meta["id"]
        rows = histories[cid]
        # Clean continuous DXY history starting from DXY_MIN_DATE (drops legacy 2024 Excel gap rows)
        if cid == "DXY" and DXY_MIN_DATE and rows:
            cleaned = [r for r in rows if isinstance(r, list) and len(r) >= 4 and str(r[0]).strip() >= DXY_MIN_DATE]
            if len(cleaned) != len(rows):
                pruned = len(rows) - len(cleaned)
                print(f"[OI Sync] Pruned {pruned} legacy pre-{DXY_MIN_DATE} DXY rows for clean continuous ICE history.")
                rows = cleaned
                pre_modified_ids.add("DXY")
            # Self-heal any previously stored implausible DXY OI change spike (e.g. +14,610 on 5,821 vol)
            healed = False
            prev_dxy_oi: Optional[int] = None
            prev_dxy_dt: Optional[str] = None
            for r in rows:
                r_dt, r_vol, r_oi, r_chg = str(r[0]), int(r[1]), int(r[2]), int(r[3])
                bad_oi = r_oi > 0 and abs(r_chg) > int(r_oi * 0.25)
                bad_vol = r_vol > 0 and abs(r_chg) > max(int(r_vol * 1.5), 2500)
                if bad_oi or bad_vol:
                    if prev_dxy_oi is not None and prev_dxy_dt is not None and _days_between_iso(prev_dxy_dt, r_dt) <= MAX_FALLBACK_DELTA_GAP_DAYS:
                        r[3] = r_oi - prev_dxy_oi
                    else:
                        r[3] = 0
                    healed = True
                prev_dxy_oi = r_oi
                prev_dxy_dt = r_dt
            if healed:
                print("[OI Sync] Self-healed implausible historical DXY OI change row(s).")
                pre_modified_ids.add("DXY")
        histories[cid] = rows
    print(f"[OI Sync] Loaded existing R2 baseline: {sum(len(v) for v in histories.values()):,} total rows across {len(CONTRACTS)} contracts")

    # 2. Fetch CME Group updates (FTP)
    incoming_by_cid: Dict[str, Dict[str, Tuple[int, int, Optional[int]]]] = {}
    cme_stats: Dict[str, Any] = {"skipped": True, "files_ok": 0, "latest_trade_date": ""}
    if not args.skip_cme:
        cme_updates, cme_stats = fetch_cme_updates(args.mode, args.days_back, args.start_date, args.end_date)
        for cid, dt_map in cme_updates.items():
            incoming_by_cid.setdefault(cid, {}).update(dt_map)

    # 3. Fetch ICE DXY update (ICE Report 114 + Volume Enrichment / Fallback)
    ice_stats: Dict[str, Any] = {"skipped": True, "ok": False}
    if not args.skip_ice:
        ice_hit, ice_stats = fetch_ice_dxy_playwright(cme_stats.get("latest_trade_date", ""))
        if ice_hit:
            dxy_dt, dxy_vol, dxy_oi, dxy_chg = ice_hit
            # Guard against stamping yesterday's unchanged ICE data onto a newer fallback date during ICE holidays/delays
            dxy_existing = histories.get("DXY", [])
            is_stale_fallback_dup = (
                bool(ice_stats.get("used_fallback_date"))
                and bool(dxy_existing)
                and dxy_dt > str(dxy_existing[-1][0])
                and int(dxy_existing[-1][2]) == int(dxy_oi)
                and (dxy_chg is None or int(dxy_existing[-1][3]) == int(dxy_chg))
            )
            if is_stale_fallback_dup:
                ice_stats["skipped_duplicate_fallback"] = True
                print(
                    f"  [ice-skip] Unchanged DXY (vol={dxy_vol:,}, oi={dxy_oi:,}) with fallback date {dxy_dt} "
                    f"matches prior row {dxy_existing[-1][0]}; skipping duplicate insert."
                )
            else:
                incoming_by_cid.setdefault("DXY", {})[dxy_dt] = (dxy_vol, dxy_oi, dxy_chg)

    # 4. Merge histories & track modified contracts
    modified_ids: List[str] = []
    for meta in CONTRACTS:
        cid = meta["id"]
        inc = incoming_by_cid.get(cid)
        if inc:
            merged_rows, changed_cnt = merge_contract_history(histories[cid], inc)
            if changed_cnt > 0:
                histories[cid] = merged_rows
                modified_ids.append(cid)
            elif cid in pre_modified_ids:
                modified_ids.append(cid)
        elif cid in pre_modified_ids:
            modified_ids.append(cid)

    latest_payload = build_latest_summary(histories, now_iso, f"auto_sync_{args.mode}")

    # 5. Master Excel Workbook rebuild (auto-rebuilds when rows change OR template version bumps)
    xlsx_bytes: Optional[bytes] = None
    prev_tpl_ver = 0
    if not args.dry_run:
        prev_status = worker_download_status(api_base, sync_secret)
        if isinstance(prev_status, dict):
            prev_tpl_ver = int(prev_status.get("excel_template_version") or 0)
    if not args.skip_excel:
        need_excel = bool(modified_ids) or bool(args.force_excel) or bool(args.out_local)
        if not need_excel and not args.dry_run and prev_tpl_ver < EXCEL_TEMPLATE_VERSION:
            print(f"[OI Sync] Excel template upgraded (v{prev_tpl_ver} -> v{EXCEL_TEMPLATE_VERSION}); rebuilding Open_Interest_Master.xlsx.")
            need_excel = True
        if need_excel:
            xlsx_bytes = build_master_excel_bytes(latest_payload, histories)
        else:
            print("[OI Sync] No contract rows changed and Excel template up-to-date; skipping Open_Interest_Master.xlsx rebuild.")

    # 6. Optional local dump
    if args.out_local:
        out_p = Path(args.out_local)
        (out_p / "history").mkdir(parents=True, exist_ok=True)
        for meta in CONTRACTS:
            cid = meta["id"]
            payload = {
                "version": 1,
                "id": cid,
                "name": meta["name"],
                "category": meta["category"],
                "exchange": meta["exchange"],
                "code": meta["code"],
                "chart_symbol": meta["chart_symbol"],
                "updated_at": now_iso,
                "columns": ["date", "volume", "oi", "oi_change"],
                "rows": histories[cid],
            }
            (out_p / "history" / f"{cid}.json").write_text(
                json.dumps(payload, separators=(",", ":"), ensure_ascii=False),
                encoding="utf-8",
            )
        (out_p / "latest.json").write_text(
            json.dumps(latest_payload, separators=(",", ":"), ensure_ascii=False),
            encoding="utf-8",
        )
        if xlsx_bytes:
            (out_p / "Open_Interest_Master.xlsx").write_bytes(xlsx_bytes)
        print(f"[OI Sync] Wrote local export -> {out_p.resolve()}")

    # 7. Upload modified histories, latest.json, Open_Interest_Master.xlsx & sync_status.json to R2 (parallel history uploads)
    excel_uploaded = False
    if not args.dry_run:
        def _ul_one(contract_id: str) -> None:
            meta = CONTRACT_BY_ID[contract_id]
            hist_payload = {
                "version": 1,
                "id": contract_id,
                "name": meta["name"],
                "category": meta["category"],
                "exchange": meta["exchange"],
                "code": meta["code"],
                "chart_symbol": meta["chart_symbol"],
                "updated_at": now_iso,
                "columns": ["date", "volume", "oi", "oi_change"],
                "rows": histories[contract_id],
            }
            raw_hist = json.dumps(hist_payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
            worker_upload_bytes(api_base, sync_secret, f"oi/history/{contract_id}.json", raw_hist, "application/json")

        if modified_ids:
            with ThreadPoolExecutor(max_workers=6) as pool:
                futs = [pool.submit(_ul_one, cid) for cid in modified_ids]
                for fut in as_completed(futs):
                    fut.result()

        raw_latest = json.dumps(latest_payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
        worker_upload_bytes(api_base, sync_secret, "oi/latest.json", raw_latest, "application/json")

        if xlsx_bytes:
            worker_upload_bytes(
                api_base,
                sync_secret,
                "oi/Open_Interest_Master.xlsx",
                xlsx_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            excel_uploaded = True

    cme_ok = args.skip_cme or cme_stats.get("files_ok", 0) > 0
    ice_ok = args.skip_ice or bool(ice_stats.get("ok"))
    overall_status = "ok" if (cme_ok and ice_ok) else ("partial" if (cme_ok or ice_ok) else "failed")

    status_payload = {
        "status": overall_status,
        "mode": args.mode,
        "updated_at": now_iso,
        "trade_date": latest_payload.get("trade_date", ""),
        "contracts_updated": len(modified_ids),
        "modified_ids": modified_ids,
        "excel_uploaded": excel_uploaded,
        "excel_template_version": EXCEL_TEMPLATE_VERSION if excel_uploaded else prev_tpl_ver,
        "cme": cme_stats,
        "ice": ice_stats,
    }

    if not args.dry_run:
        raw_status = json.dumps(status_payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
        worker_upload_bytes(api_base, sync_secret, "oi/sync_status.json", raw_status, "application/json")

    append_step_summary(status_payload, latest_payload)

    print(
        f"[BarReplay OI Sync] DONE -> status={overall_status.upper()}, "
        f"contracts_updated={len(modified_ids)}, latest_date={latest_payload.get('trade_date') or '-'}, "
        f"excel={excel_uploaded}"
    )

    # Succeed cleanly if CME succeeded even if ICE had a temporary holiday/delay (fault-tolerant)
    return 0 if (cme_ok or ice_ok) else 1


if __name__ == "__main__":
    sys.exit(main())
