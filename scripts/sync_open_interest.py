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
ICE_DXY_URL = "https://www.ice.com/products/194/US-Dollar-Index-Futures/data"

# 26 Active Contracts (1 ICE + 25 CME Futures)
# Matches migrate_oi_excel.py IDs & metadata exactly.
CONTRACTS: List[Dict[str, Any]] = [
    # Dollar Index (ICE Futures U.S.)
    {"id": "DXY", "name": "US Dollar Index Futures", "category": "DOLLAR", "exchange": "ICE", "code": "DX", "chart_symbol": "DXY"},
    # Metals (CME / COMEX / NYMEX)
    {"id": "GOLD", "name": "Gold Futures", "category": "METALS", "exchange": "CME", "code": "GC", "chart_symbol": "XAUUSD"},
    {"id": "SILVER", "name": "Silver Futures", "category": "METALS", "exchange": "CME", "code": "SI", "chart_symbol": "XAGUSD"},
    {"id": "COPPER", "name": "High Grade Copper Futures", "category": "METALS", "exchange": "CME", "code": "HG", "chart_symbol": "COPPER"},
    {"id": "IRON_ORE", "name": "Iron Ore 62% Fe CFR China Futures", "category": "METALS", "exchange": "CME", "code": "TIO", "chart_symbol": ""},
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

# Secondary description fallbacks for CME contracts whose clearing code may vary
CME_IRON_ORE_CODES = {"TIO", "ICT", "IOE", "FE"}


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
    for fmt in ("%b %d, %Y", "%B %d, %Y", "%d %b %Y", "%d %B %Y", "%m/%d/%y"):
        m_txt = re.search(r"([A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}|\d{1,2}/\d{1,2}/\d{2})", s)
        if m_txt:
            cand = m_txt.group(1).replace(",", "")
            try:
                return datetime.datetime.strptime(cand, fmt.replace(",", "")).date().isoformat()
            except ValueError:
                continue
    return None


def parse_cme_daily_volume_xlsx(xlsx_bytes: bytes, fallback_date: Optional[str] = None) -> Tuple[Optional[str], Dict[str, Tuple[int, int]]]:
    """
    Parses CME FTP `daily_volume[_YYYYMMDD].xlsx` Sheet 2 (`Vol and OI by Product`).
    Returns (trade_date_iso, {contract_id: (total_volume, open_interest)}).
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

        results: Dict[str, Tuple[int, int]] = {}
        iron_ore_candidates: List[Tuple[int, int, str]] = []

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

            # Row 1-3: detect Trade Date & column letters dynamically
            if r_num <= 5:
                for val in cols.values():
                    if "trade date" in val.lower():
                        parsed_dt = _parse_trade_date_str(val)
                        if parsed_dt:
                            trade_date = parsed_dt
                row_vals_lower = {k: v.lower().replace("\n", " ") for k, v in cols.items()}
                if any("commodity indicator" in v for v in row_vals_lower.values()):
                    for k, v in row_vals_lower.items():
                        if "commodity indicator" in v:
                            col_code = k
                        elif "product description" in v:
                            col_desc = k
                        elif "future/option" in v:
                            col_fo = k
                        elif "total" in v and "volume" in v:
                            col_vol = k
                        elif "open" in v and "interest" in v:
                            col_oi = k
                    continue

            fo = (cols.get(col_fo) or "").strip().upper()
            if fo != "F":
                continue

            code = (cols.get(col_code) or "").strip().upper()
            desc = (cols.get(col_desc) or "").strip().upper()
            vol = _parse_int_safe(cols.get(col_vol))
            oi = _parse_int_safe(cols.get(col_oi))
            if oi is None or oi < 0:
                continue
            vol_val = max(0, vol) if vol is not None else 0

            # Primary exact Commodity Indicator match
            cid = CME_CODE_TO_ID.get(code)
            if cid:
                # If duplicate code ever appears, keep the row with larger OI
                prev = results.get(cid)
                if prev is None or oi > prev[1]:
                    results[cid] = (vol_val, oi)
                continue

            # Fallback Iron Ore detector (handles TIO / ICT / 62% Fe CFR China Platts/TSI)
            if code in CME_IRON_ORE_CODES or ("IRON ORE" in desc and "62%" in desc and "SPREAD" not in desc and "SWAP" not in desc):
                iron_ore_candidates.append((oi, vol_val, f"{code}:{desc}"))

        if "IRON_ORE" not in results and iron_ore_candidates:
            iron_ore_candidates.sort(key=lambda x: x[0], reverse=True)
            best_oi, best_vol, _lbl = iron_ore_candidates[0]
            if best_oi > 0:
                results["IRON_ORE"] = (best_vol, best_oi)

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
) -> Tuple[Dict[str, Dict[str, Tuple[int, int]]], Dict[str, Any]]:
    """
    Fetches CME daily_volume workbooks via anonymous FTP.
    Returns (updates_by_cid_date: {cid: {date_iso: (vol, oi)}}, stats_dict).
    """
    today_utc = datetime.datetime.now(datetime.timezone.utc).date()
    end_d = datetime.date.fromisoformat(end_date_str) if end_date_str else today_utc

    if mode == "backfill" and start_date_str:
        start_d = datetime.date.fromisoformat(start_date_str)
    else:
        start_d = end_d - datetime.timedelta(days=max(1, days_back))

    weekdays = iter_weekdays(start_d, end_d)
    updates: Dict[str, Dict[str, Tuple[int, int]]] = {}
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
        # 1. Always fetch rolling `daily_volume.xlsx` first (latest published day)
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
                    print(f"  [cme-ftp] daily_volume.xlsx -> trade_date={t_date}, contracts={len(parsed)}")
            except Exception as exc:
                stats["files_failed"] += 1
                stats["errors"].append(f"daily_volume.xlsx parse: {exc}")
                print(f"  [cme-warn] Failed parsing daily_volume.xlsx: {exc}", file=sys.stderr)
        elif latest_status != "missing":
            stats["files_failed"] += 1
            stats["errors"].append(f"daily_volume.xlsx: {latest_status}")
            print(f"  [cme-warn] daily_volume.xlsx -> {latest_status}", file=sys.stderr)

        # 2. Fetch dated archives `daily_volume_YYYYMMDD.xlsx` for target weekdays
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
            except Exception as exc:
                stats["files_failed"] += 1
                stats["errors"].append(f"{fname} parse: {exc}")
                print(f"  [cme-warn] Failed parsing {fname}: {exc}", file=sys.stderr)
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


def fetch_ice_dxy_playwright(fallback_trade_date: str) -> Tuple[Optional[Tuple[str, int, int]], Dict[str, Any]]:
    """
    Fetches ICE Futures U.S. Dollar Index (DX) Volume & Open Interest with automatic fallback:
      1) ICE Official Data Page (`ice.com/products/194/US-Dollar-Index-Futures/data`)
      2) Barchart ICE/US All-Contracts Table (`barchart.com/futures/quotes/DX*0/futures-prices`)
      3) Barchart ICE/US Front-Month Overview (`barchart.com/futures/quotes/DX*0`)
    Returns ((trade_date_iso, total_volume, total_oi) or None, stats_dict).
    """
    stats: Dict[str, Any] = {
        "ok": False,
        "method": "",
        "date": "",
        "volume": 0,
        "oi": 0,
        "contracts": 0,
        "attempts": [],
        "error": "",
    }
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        stats["error"] = "playwright not installed (install playwright + chromium for ICE DXY)"
        print(f"  [ice-skip] {stats['error']}", file=sys.stderr)
        return None, stats

    hit: Optional[Tuple[Optional[str], int, int, int, str]] = None
    attempt_errors: List[str] = []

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

            # Tier 1: ICE Official
            hit, err1 = _try_ice_official_page(context)
            stats["attempts"].append({"source": "ice_official", "ok": bool(hit), "error": err1})
            if err1:
                attempt_errors.append(err1)

            # Tier 2 & 3: Barchart ICE/US Fallback
            if not hit:
                hit, err2 = _try_barchart_dx_pages(context)
                stats["attempts"].append({"source": "barchart_ice_us", "ok": bool(hit), "error": err2})
                if err2:
                    attempt_errors.append(err2)

            browser.close()
    except Exception as exc:
        err_msg = f"playwright launch/runtime error: {exc}"
        attempt_errors.append(err_msg)
        stats["error"] = " | ".join(attempt_errors)
        print(f"  [ice-warn] {stats['error']}", file=sys.stderr)
        return None, stats

    if not hit:
        stats["error"] = " | ".join(attempt_errors) or "All ICE DXY sources returned no valid OI rows"
        print(f"  [ice-warn] {stats['error']}", file=sys.stderr)
        return None, stats

    dt_iso, vol_total, oi_total, row_cnt, method = hit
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
        "contracts": row_cnt,
        "error": "",
    })
    print(f"  [ice-dxy] {method} -> date={dt_iso}, vol={vol_total:,}, oi={oi_total:,} ({row_cnt} expiries)")
    return (dt_iso, vol_total, oi_total), stats


# ---------------------------------------------------------------------------
# History Merge, OI Change Recalculation & Latest Summary Builder
# ---------------------------------------------------------------------------
def merge_contract_history(
    existing_rows: List[List[Any]],
    incoming_by_date: Dict[str, Tuple[int, int]],
) -> Tuple[List[List[Any]], int]:
    """
    Merge-safe upsert of [date_iso, volume, oi, oi_change] rows sorted chronologically.
    Preserves historical Excel OI change values for untouched baseline dates while
    recomputing exact daily OI delta for all newly added or updated dates.
    Returns (merged_rows, changed_count).
    """
    by_date: Dict[str, List[Any]] = {}
    for r in existing_rows:
        if isinstance(r, list) and len(r) >= 4:
            dt_iso = str(r[0]).strip()
            if re.match(r"^\d{4}-\d{2}-\d{2}$", dt_iso):
                by_date[dt_iso] = [dt_iso, int(r[1]), int(r[2]), int(r[3]), False]  # last flag = is_touched

    changed = 0
    for dt_iso, (vol, oi) in incoming_by_date.items():
        if oi <= 0:
            continue
        prev = by_date.get(dt_iso)
        if prev is None or prev[1] != vol or prev[2] != oi:
            by_date[dt_iso] = [dt_iso, int(vol), int(oi), 0, True]
            changed += 1

    sorted_dates = sorted(by_date.keys())
    out: List[List[Any]] = []
    prev_oi: Optional[int] = None
    prev_touched = False

    for dt_iso in sorted_dates:
        _d, vol, oi, orig_chg, is_touched = by_date[dt_iso]
        if is_touched or prev_touched:
            chg = (oi - prev_oi) if prev_oi is not None else 0
        else:
            chg = orig_chg
        out.append([dt_iso, vol, oi, chg])
        prev_oi = oi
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
            prev_oi = int(rows[-2][2]) if len(rows) >= 2 else (oi - chg)
            chg_pct = round((chg / prev_oi) * 100.0, 2) if prev_oi > 0 else 0.0
            oi_5d_base = int(rows[-6][2]) if len(rows) >= 6 else int(rows[0][2])
            oi_5d_chg = int(oi - oi_5d_base)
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
    fill_cat = PatternFill("solid", fgColor="1E293B")
    fill_hdr = PatternFill("solid", fgColor="334155")
    fill_pos = PatternFill("solid", fgColor="DCFCE7")
    fill_neg = PatternFill("solid", fgColor="FEE2E2")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, color="CBD5E1")
    font_cat = Font(name="Calibri", size=11, bold=True, color="F87171")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_reg = Font(name="Calibri", size=10, color="1E293B")
    font_pos = Font(name="Calibri", size=10, bold=True, color="166534")
    font_neg = Font(name="Calibri", size=10, bold=True, color="991B1B")

    thin_side = Side(style="thin", color="E2E8F0")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws_dash.merge_cells("A1:J1")
    ws_dash["A1"] = "BarReplay — Futures Open Interest & Daily Volume Master (CME Group + ICE DXY)"
    ws_dash["A1"].font = font_title
    ws_dash["A1"].fill = fill_title
    ws_dash["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[1].height = 28

    ws_dash.merge_cells("A2:J2")
    ws_dash["A2"] = f"Latest Trade Date: {latest_payload.get('trade_date') or '-'}   |   Auto-Synced UTC: {latest_payload.get('updated_at')}"
    ws_dash["A2"].font = font_sub
    ws_dash["A2"].fill = fill_title
    ws_dash["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 20

    headers = [
        "Contract", "ID", "Exchange", "Code", "Trade Date",
        "Daily Volume", "Open Interest", "Daily OI Change", "OI Change %", "5D OI Change",
    ]
    col_widths = [34, 14, 10, 8, 13, 15, 16, 16, 13, 15]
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

    by_cat: Dict[str, List[Dict[str, Any]]] = {c: [] for c in cat_order}
    for item in latest_payload.get("contracts", []):
        by_cat.setdefault(item["category"], []).append(item)

    for cat in cat_order:
        group = by_cat.get(cat, [])
        if not group:
            continue
        ws_dash.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=10)
        c_cell = ws_dash.cell(row=row_idx, column=1, value=cat_labels.get(cat, cat))
        c_cell.font = font_cat
        c_cell.fill = fill_cat
        c_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash.row_dimensions[row_idx].height = 22
        row_idx += 1

        for col_i, h_txt in enumerate(headers, start=1):
            hc = ws_dash.cell(row=row_idx, column=col_i, value=h_txt)
            hc.font = font_hdr
            hc.fill = fill_hdr
            hc.alignment = Alignment(horizontal="right" if col_i >= 6 else "left", vertical="center")
            hc.border = border_cell
        ws_dash.row_dimensions[row_idx].height = 20
        row_idx += 1

        for z_i, item in enumerate(group):
            vals = [
                item["name"],
                item["id"],
                item["exchange"],
                item["code"],
                item["date"] or "-",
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

                if col_i in (6, 7):
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right")
                elif col_i in (8, 10):
                    cell.number_format = "+#,##0;-#,##0;0"
                    cell.alignment = Alignment(horizontal="right")
                elif col_i == 9:
                    cell.number_format = "+0.00%;-0.00%;0.00%"
                    cell.alignment = Alignment(horizontal="right")
                else:
                    cell.alignment = Alignment(horizontal="left")
            ws_dash.row_dimensions[row_idx].height = 19
            row_idx += 1
        row_idx += 1

    ws_dash.freeze_panes = "A4"

    # Individual Contract History Sheets (Newest Date on Row 2, matching original workbook convention)
    for meta in CONTRACTS:
        cid = meta["id"]
        rows = histories.get(cid, [])
        tab_name = cid[:31]
        ws = wb.create_sheet(title=tab_name)
        ws.append(["Date", "Daily Volume", "Futures Open Interest", "Change in Futures Open Interest"])
        for col_i in range(1, 5):
            hc = ws.cell(row=1, column=col_i)
            hc.font = font_hdr
            hc.fill = fill_hdr
            hc.alignment = Alignment(horizontal="right" if col_i >= 2 else "left")

        ws.column_dimensions["A"].width = 13
        ws.column_dimensions["B"].width = 15
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 28

        # Write descending (newest at row 2)
        desc_rows = list(reversed(rows))
        for r_i, r in enumerate(desc_rows, start=2):
            ws.cell(row=r_i, column=1, value=r[0])
            c_vol = ws.cell(row=r_i, column=2, value=int(r[1]))
            c_oi = ws.cell(row=r_i, column=3, value=int(r[2]))
            c_chg = ws.cell(row=r_i, column=4, value=int(r[3]))
            c_vol.number_format = "#,##0"
            c_oi.number_format = "#,##0"
            c_chg.number_format = "+#,##0;-#,##0;0"

        # Add clean 30-day chronological helper range in F:G + native LineChart
        chart_rows = rows[-30:]
        if len(chart_rows) >= 2:
            ws.cell(row=1, column=6, value="Chart Date").font = font_hdr
            ws.cell(row=1, column=6).fill = fill_hdr
            ws.cell(row=1, column=7, value="Open Interest (30D)").font = font_hdr
            ws.cell(row=1, column=7).fill = fill_hdr
            ws.column_dimensions["F"].width = 12
            ws.column_dimensions["G"].width = 18
            for c_i, cr in enumerate(chart_rows, start=2):
                ws.cell(row=c_i, column=6, value=cr[0])
                coi = ws.cell(row=c_i, column=7, value=int(cr[2]))
                coi.number_format = "#,##0"

            chart = LineChart()
            chart.title = f"{meta['name']} — Open Interest (Last {len(chart_rows)} Trading Days)"
            chart.style = 10
            chart.y_axis.title = "Open Interest"
            chart.x_axis.title = "Date"
            chart.legend = None
            data_ref = Reference(ws, min_col=7, min_row=1, max_row=1 + len(chart_rows))
            cats_ref = Reference(ws, min_col=6, min_row=2, max_row=1 + len(chart_rows))
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.width = 20
            chart.height = 10
            ws.add_chart(chart, "I2")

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
                    f"| `{c['id']}` | {c['exchange']} | {c['date'] or '-'} | "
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

    # 1. Load existing histories from R2 via Worker (merge-safe baseline preservation)
    histories: Dict[str, List[List[Any]]] = {}
    for meta in CONTRACTS:
        cid = meta["id"]
        existing_obj = worker_download_json(api_base, sync_secret, cid)
        histories[cid] = list(existing_obj.get("rows", [])) if isinstance(existing_obj, dict) else []
    print(f"[OI Sync] Loaded existing R2 baseline: {sum(len(v) for v in histories.values()):,} total rows across {len(CONTRACTS)} contracts")

    # 2. Fetch CME Group updates (FTP)
    incoming_by_cid: Dict[str, Dict[str, Tuple[int, int]]] = {}
    cme_stats: Dict[str, Any] = {"skipped": True, "files_ok": 0, "latest_trade_date": ""}
    if not args.skip_cme:
        cme_updates, cme_stats = fetch_cme_updates(args.mode, args.days_back, args.start_date, args.end_date)
        for cid, dt_map in cme_updates.items():
            incoming_by_cid.setdefault(cid, {}).update(dt_map)

    # 3. Fetch ICE DXY update (Isolated Playwright)
    ice_stats: Dict[str, Any] = {"skipped": True, "ok": False}
    if not args.skip_ice:
        ice_hit, ice_stats = fetch_ice_dxy_playwright(cme_stats.get("latest_trade_date", ""))
        if ice_hit:
            dxy_dt, dxy_vol, dxy_oi = ice_hit
            # Guard against stamping yesterday's unchanged ICE data onto a newer fallback date during ICE holidays/delays
            dxy_existing = histories.get("DXY", [])
            is_stale_fallback_dup = (
                bool(ice_stats.get("used_fallback_date"))
                and bool(dxy_existing)
                and dxy_dt > str(dxy_existing[-1][0])
                and int(dxy_existing[-1][1]) == int(dxy_vol)
                and int(dxy_existing[-1][2]) == int(dxy_oi)
            )
            if is_stale_fallback_dup:
                ice_stats["skipped_duplicate_fallback"] = True
                print(
                    f"  [ice-skip] Unchanged DXY (vol={dxy_vol:,}, oi={dxy_oi:,}) with fallback date {dxy_dt} "
                    f"matches prior row {dxy_existing[-1][0]}; skipping duplicate insert."
                )
            else:
                incoming_by_cid.setdefault("DXY", {})[dxy_dt] = (dxy_vol, dxy_oi)

    # 4. Merge histories & track modified contracts
    modified_ids: List[str] = []
    for meta in CONTRACTS:
        cid = meta["id"]
        inc = incoming_by_cid.get(cid)
        if not inc:
            continue
        merged_rows, changed_cnt = merge_contract_history(histories[cid], inc)
        if changed_cnt > 0:
            histories[cid] = merged_rows
            modified_ids.append(cid)

    latest_payload = build_latest_summary(histories, now_iso, f"auto_sync_{args.mode}")

    # 5. Optional Master Excel Workbook rebuild (skip on no-op/holiday runs unless missing or forced)
    xlsx_bytes: Optional[bytes] = None
    if not args.skip_excel:
        need_excel = bool(modified_ids) or bool(args.force_excel) or bool(args.out_local)
        if not need_excel and not args.dry_run:
            prev_status = worker_download_status(api_base, sync_secret)
            if not (isinstance(prev_status, dict) and prev_status.get("excel_uploaded")):
                need_excel = True
        if need_excel:
            xlsx_bytes = build_master_excel_bytes(latest_payload, histories)
        else:
            print("[OI Sync] No contract rows changed; skipping Open_Interest_Master.xlsx rebuild.")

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

    # 7. Upload modified histories, latest.json, Open_Interest_Master.xlsx & sync_status.json to R2
    excel_uploaded = False
    if not args.dry_run:
        for cid in modified_ids:
            meta = next(m for m in CONTRACTS if m["id"] == cid)
            hist_payload = {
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
            raw_hist = json.dumps(hist_payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
            worker_upload_bytes(api_base, sync_secret, f"oi/history/{cid}.json", raw_hist, "application/json")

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
