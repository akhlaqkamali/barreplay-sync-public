#!/usr/bin/env python3
"""
BarReplay COT Report Automated Sync (CFTC Legacy Futures-Only -> R2)
--------------------------------------------------------------------
- Completely isolated under the Cloudflare R2 `cot/` prefix via Worker `/api/cot/*`
- Merge-safe: downloads existing `cot/history/{ID}.json` from Worker before updating
  so multi-year CFTC history (2020-2026+) is preserved and extended automatically.
- Covers all 34 classic instruments from COT.xlsm + 3 CME Crypto Futures (BTC, ETH, SOL)
  = 37 total instruments across Dollar, Metals, Energy, Forex, Crypto, Indices, Rates, Agriculture.
- Multi-Source Official CFTC Legacy Futures-Only Collectors (zero manual Excel prep):
    1) Official CFTC Annual Compressed Text Archives (`cftc.gov/files/dea/history/deacot{YYYY}.zip`)
    2) Official CFTC Weekly Release Text File (`cftc.gov/dea/newcot/deafut.txt`)
    3) Official CFTC Public Reporting Socrata API (`publicreporting.cftc.gov/resource/6dca-aqww.json`)
    4) Optional local CFTC `annual.xls` / `annual.txt` file via `--local-file`
- Exact COT Analytics Engine (100% aligned with COT.xlsm formulas):
    * Non-Commercial, Commercial & Small Trader Long/Short/Spread/Net Positions
    * Non-Commercial Long % & Short % + Weekly Net Changes
    * Direction % (`Spread Change / OI Change * 100`) & Directional / Non-Directional Bias
    * COT RSI (52-Week & 26-Week stochastic on Non-Comm minus Comm Net Difference)
    * COT Index (52-Week stochastic on Non-Comm & Comm Net Positions)
    * Wilco Index (3-Year / 156W & 5-Year / 260W stochastic on Net/OI ratio)
    * Net Change 52-Week RSI & RSI Change for Non-Commercials, Commercials & Small Traders
    * Extreme Signal Detection (`Top`, `Near Top`, `Near Bottom`, `Bottom`)
- Auto-Generated Downloadable Master Excel Workbook (`cot/COT_Report_Master.xlsx`):
    * Macro-free `.xlsx` with a color-coded `Main` dashboard + all 37 instrument tabs
    * Every derived column (J:AN) and every `Main` summary cell uses LIVE Excel formulas
      with zero external `[1]XLS` broken links.

Environment Variables:
  BARREPLAY_API_URL   Worker base URL (default: https://api.barreplay.online)
  SYNC_SECRET         Worker X-Sync-Secret (required unless --dry-run)
  COT_MODE            "weekly" (default) | "backfill"
  COT_YEARS_BACK      Number of historical years to fetch in backfill mode (default: 6)
  COT_START_YEAR      Optional explicit start year (e.g. 2020)
  COT_SKIP_EXCEL      "1" to skip rebuilding COT_Report_Master.xlsx (default: "0")
  COT_FORCE_EXCEL     "1" to force rebuilding COT_Report_Master.xlsx even if 0 rows changed
"""

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import csv
import datetime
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
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import xlrd  # Optional, only needed for --local-file with legacy .xls
    HAS_XLRD = True
except ImportError:
    HAS_XLRD = False

CFTC_ANNUAL_ZIP_URL = "https://www.cftc.gov/files/dea/history/deacot{year}.zip"
CFTC_WEEKLY_TXT_URL = "https://www.cftc.gov/dea/newcot/deafut.txt"
CFTC_SOCRATA_URL = "https://publicreporting.cftc.gov/resource/6dca-aqww.json"
EXCEL_TEMPLATE_VERSION = 4  # Bump whenever Excel layout/styling changes (v4: twice-weekly header parity + cached <v> values)

# 37 Active Instruments (All 34 from COT.xlsm + 3 CME Crypto Futures: BTC, ETH, SOL)
INSTRUMENTS: List[Dict[str, Any]] = [
    # Dollar Index
    {"id": "USD_INDEX", "name": "USD Index", "short": "DXY", "category": "DOLLAR", "cftc_code": "098662", "sheet": "USD Index", "exchange": "ICE", "chart_symbol": "DXY"},
    # Metals
    {"id": "GOLD", "name": "Gold", "short": "GOLD", "category": "METALS", "cftc_code": "088691", "sheet": "Gold", "exchange": "COMEX", "chart_symbol": "XAUUSD"},
    {"id": "SILVER", "name": "Silver", "short": "SILVER", "category": "METALS", "cftc_code": "084691", "sheet": "Silver", "exchange": "COMEX", "chart_symbol": "XAGUSD"},
    {"id": "COPPER", "name": "Copper", "short": "COPPER", "category": "METALS", "cftc_code": "085692", "sheet": "Copper", "exchange": "COMEX", "chart_symbol": "COPPER"},
    {"id": "PLATINUM", "name": "Platinum", "short": "PLAT", "category": "METALS", "cftc_code": "076651", "sheet": "Platinum", "exchange": "NYMEX", "chart_symbol": ""},
    {"id": "PALLADIUM", "name": "Palladium", "short": "PALL", "category": "METALS", "cftc_code": "075651", "sheet": "Palladium", "exchange": "NYMEX", "chart_symbol": ""},
    # Energy
    {"id": "OIL", "name": "Crude Oil (WTI)", "short": "WTI", "category": "ENERGY", "cftc_code": "067651", "sheet": "Oil", "exchange": "NYMEX", "chart_symbol": "USOIL"},
    {"id": "NAT_GAS", "name": "Natural Gas", "short": "NGAS", "category": "ENERGY", "cftc_code": "023651", "sheet": "Natural Gas", "exchange": "NYMEX", "chart_symbol": "NATGAS"},
    # Forex
    {"id": "EUR", "name": "Euro FX", "short": "EUR", "category": "FOREX", "cftc_code": "099741", "sheet": "EUR", "exchange": "CME", "chart_symbol": "EURUSD"},
    {"id": "GBP", "name": "British Pound", "short": "GBP", "category": "FOREX", "cftc_code": "096742", "sheet": "GBP", "exchange": "CME", "chart_symbol": "GBPUSD"},
    {"id": "JPY", "name": "Japanese Yen", "short": "JPY", "category": "FOREX", "cftc_code": "097741", "sheet": "JPY", "exchange": "CME", "chart_symbol": "USDJPY"},
    {"id": "CHF", "name": "Swiss Franc", "short": "CHF", "category": "FOREX", "cftc_code": "092741", "sheet": "CHF", "exchange": "CME", "chart_symbol": "USDCHF"},
    {"id": "AUD", "name": "Australian Dollar", "short": "AUD", "category": "FOREX", "cftc_code": "232741", "sheet": "AUD", "exchange": "CME", "chart_symbol": "AUDUSD"},
    {"id": "NZD", "name": "New Zealand Dollar", "short": "NZD", "category": "FOREX", "cftc_code": "112741", "sheet": "NZD", "exchange": "CME", "chart_symbol": "NZDUSD"},
    {"id": "CAD", "name": "Canadian Dollar", "short": "CAD", "category": "FOREX", "cftc_code": "090741", "sheet": "CAD", "exchange": "CME", "chart_symbol": "USDCAD"},
    {"id": "MXN", "name": "Mexican Peso", "short": "MXN", "category": "FOREX", "cftc_code": "095741", "sheet": "MXN", "exchange": "CME", "chart_symbol": ""},
    # Crypto (CME Regulated Futures)
    {"id": "BTC", "name": "Bitcoin (CME)", "short": "BTC", "category": "CRYPTO", "cftc_code": "133741", "sheet": "Bitcoin", "exchange": "CME", "chart_symbol": "BTCUSD"},
    {"id": "ETH", "name": "Ether (CME)", "short": "ETH", "category": "CRYPTO", "cftc_code": "146021", "sheet": "Ether", "exchange": "CME", "chart_symbol": "ETHUSD"},
    {"id": "SOL", "name": "Solana (CME)", "short": "SOL", "category": "CRYPTO", "cftc_code": "177741", "sheet": "Solana", "exchange": "CME", "chart_symbol": "SOLUSD"},
    # Equity Indices
    {"id": "SP500_MINI", "name": "E-mini S&P 500", "short": "ES", "category": "INDICES", "cftc_code": "13874A", "sheet": "E-mini S&P500", "exchange": "CME", "chart_symbol": "US500"},
    {"id": "SP500_CONS", "name": "S&P 500 Consolidated", "short": "SPX-C", "category": "INDICES", "cftc_code": "13874+", "sheet": "S&P500 Cons", "exchange": "CME", "chart_symbol": "US500"},
    {"id": "NASDAQ_MINI", "name": "Nasdaq-100 Mini", "short": "NQ", "category": "INDICES", "cftc_code": "209742", "sheet": "Nasdaq100 STI (Mini)", "exchange": "CME", "chart_symbol": "US100"},
    {"id": "NASDAQ_CONS", "name": "Nasdaq-100 Consolidated", "short": "NDX-C", "category": "INDICES", "cftc_code": "20974+", "sheet": "Nasdaq100 Cons", "exchange": "CME", "chart_symbol": "US100"},
    {"id": "DJIA_MINI", "name": "DJIA x $5 (E-mini Dow)", "short": "YM", "category": "INDICES", "cftc_code": "124603", "sheet": "DJIA x $5", "exchange": "CBOT", "chart_symbol": "US30"},
    {"id": "DJIA_CONS", "name": "DJIA Consolidated", "short": "DJI-C", "category": "INDICES", "cftc_code": "12460+", "sheet": "DJIA Cons", "exchange": "CBOT", "chart_symbol": "US30"},
    {"id": "RUSSELL2000", "name": "Russell 2000 E-Mini", "short": "RTY", "category": "INDICES", "cftc_code": "239742", "sheet": "Russell2000 (Mini)", "exchange": "CME", "chart_symbol": "US2000"},
    # Interest Rates / Treasuries
    {"id": "BONDS", "name": "US Treasury Bonds (30Y)", "short": "ZB", "category": "RATES", "cftc_code": "020601", "sheet": "Bonds", "exchange": "CBOT", "chart_symbol": ""},
    {"id": "US10Y", "name": "10-Year T-Note", "short": "ZN", "category": "RATES", "cftc_code": "043602", "sheet": "10-Year Note", "exchange": "CBOT", "chart_symbol": ""},
    {"id": "US5Y", "name": "5-Year T-Note", "short": "ZF", "category": "RATES", "cftc_code": "044601", "sheet": "5-Year Note", "exchange": "CBOT", "chart_symbol": ""},
    {"id": "US2Y", "name": "2-Year T-Note", "short": "ZT", "category": "RATES", "cftc_code": "042601", "sheet": "2-Year Note", "exchange": "CBOT", "chart_symbol": ""},
    # Agriculture & Softs
    {"id": "COFFEE", "name": "Coffee C", "short": "KC", "category": "AGRICULTURE", "cftc_code": "083731", "sheet": "Coffee", "exchange": "ICE", "chart_symbol": ""},
    {"id": "LIVE_CATTLE", "name": "Live Cattle", "short": "LE", "category": "AGRICULTURE", "cftc_code": "057642", "sheet": "Live Cattle", "exchange": "CME", "chart_symbol": ""},
    {"id": "CORN", "name": "Corn", "short": "ZC", "category": "AGRICULTURE", "cftc_code": "002602", "sheet": "Corn", "exchange": "CBOT", "chart_symbol": ""},
    {"id": "WHEAT", "name": "Wheat (SRW)", "short": "ZW", "category": "AGRICULTURE", "cftc_code": "001602", "sheet": "Wheat", "exchange": "CBOT", "chart_symbol": ""},
    {"id": "SOYBEAN", "name": "Soybeans", "short": "ZS", "category": "AGRICULTURE", "cftc_code": "005602", "sheet": "Soybean", "exchange": "CBOT", "chart_symbol": ""},
    {"id": "SOYBEAN_MEAL", "name": "Soybean Meal", "short": "ZM", "category": "AGRICULTURE", "cftc_code": "026603", "sheet": "Soybean Meal", "exchange": "CBOT", "chart_symbol": ""},
    {"id": "SOYBEAN_OIL", "name": "Soybean Oil", "short": "ZL", "category": "AGRICULTURE", "cftc_code": "007601", "sheet": "Soybean Oil", "exchange": "CBOT", "chart_symbol": ""},
]

CFTC_CODE_TO_ID: Dict[str, str] = {c["cftc_code"].upper(): c["id"] for c in INSTRUMENTS}
INSTRUMENT_BY_ID: Dict[str, Dict[str, Any]] = {c["id"]: c for c in INSTRUMENTS}

# Raw row tuple stored in history JSON:
# [date_iso, oi, nc_long, nc_short, nc_spread, c_long, c_short, nr_long, nr_short]
RAW_COLUMNS = ["date", "oi", "nc_long", "nc_short", "nc_spread", "c_long", "c_short", "nr_long", "nr_short"]


# ---------------------------------------------------------------------------
# Worker R2 API Helpers (Isolated /api/cot/*)
# ---------------------------------------------------------------------------
def worker_download_json(api_base: str, sync_secret: str, instrument_id: str) -> Optional[Dict[str, Any]]:
    url = f"{api_base.rstrip('/')}/api/cot/history/{urllib.parse.quote(instrument_id)}"
    headers = {"User-Agent": "BarReplay-COT-Sync/1.0", "Accept": "application/json"}
    if sync_secret:
        headers["X-Sync-Secret"] = sync_secret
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
            raise RuntimeError(f"HTTP {exc.code} downloading cot/history/{instrument_id}.json") from exc
        except Exception as exc:
            if attempt < 3:
                time.sleep(1.5 * (attempt + 1))
                continue
            raise RuntimeError(f"Network error downloading cot/history/{instrument_id}.json: {exc}") from exc
    return None


def worker_download_status(api_base: str, sync_secret: str) -> Optional[Dict[str, Any]]:
    url = f"{api_base.rstrip('/')}/api/cot/status"
    headers = {"User-Agent": "BarReplay-COT-Sync/1.0", "Accept": "application/json"}
    if sync_secret:
        headers["X-Sync-Secret"] = sync_secret
    req = urllib.request.Request(url, headers=headers, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None


def worker_upload_bytes(api_base: str, sync_secret: str, r2_key: str, raw_bytes: bytes, content_type: str) -> None:
    url = f"{api_base.rstrip('/')}/api/cot/upload?key={urllib.parse.quote(r2_key, safe='/')}"
    req = urllib.request.Request(
        url,
        data=raw_bytes,
        method="POST",
        headers={
            "X-Sync-Secret": sync_secret,
            "Content-Type": content_type,
            "User-Agent": "BarReplay-COT-Sync/1.0",
        },
    )
    last_err = ""
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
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
# Parsing Utilities
# ---------------------------------------------------------------------------
def _to_int(val: Any) -> int:
    if val is None:
        return 0
    s = str(val).strip().replace(",", "")
    if not s or s in (".", "-", "N/A"):
        return 0
    try:
        return int(round(float(s)))
    except ValueError:
        return 0


def _norm_cftc_code(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if s.endswith(".0"):
        s = s[:-2]
    # Pure numeric codes are 6-digit zero-padded (e.g., 88691 -> 088691)
    if s.isdigit() and len(s) < 6:
        s = s.zfill(6)
    return s


def _parse_cftc_date(raw_yymmdd: Any, raw_yyyy_mm_dd: Any = None) -> Optional[str]:
    if raw_yyyy_mm_dd is not None:
        s = str(raw_yyyy_mm_dd).strip()
        m_iso = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
        if m_iso:
            return f"{m_iso.group(1)}-{m_iso.group(2)}-{m_iso.group(3)}"
        m_us = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", s)
        if m_us:
            return datetime.date(int(m_us.group(3)), int(m_us.group(1)), int(m_us.group(2))).isoformat()
        # Excel serial number fallback (e.g., 46377.0)
        try:
            f = float(s)
            if 30000 <= f <= 80000:
                base = datetime.date(1899, 12, 30)
                return (base + datetime.timedelta(days=int(round(f)))).isoformat()
        except ValueError:
            pass

    if raw_yymmdd is not None:
        s = str(raw_yymmdd).strip()
        if s.endswith(".0"):
            s = s[:-2]
        if s.isdigit():
            s = s.zfill(6)
            if len(s) == 6:
                yy, mm, dd = int(s[0:2]), int(s[2:4]), int(s[4:6])
                yr = 2000 + yy if yy < 80 else 1900 + yy
                try:
                    return datetime.date(yr, mm, dd).isoformat()
                except ValueError:
                    pass
    return None


def _http_get_bytes(url: str, timeout: int = 45) -> bytes:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
            ),
            "Accept": "*/*",
        },
    )
    last_err: Optional[Exception] = None
    for attempt in range(3):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.read()
        except Exception as exc:
            last_err = exc
            if attempt < 2:
                time.sleep(2 * (attempt + 1))
                continue
    raise RuntimeError(f"GET {url} failed: {last_err}")


# ---------------------------------------------------------------------------
# CFTC Data Parsers (CSV/TXT, ZIP, XLS, Socrata JSON)
# ---------------------------------------------------------------------------
def parse_cftc_csv_text(text: str, has_header: Optional[bool] = None) -> Dict[str, Dict[str, List[int]]]:
    """
    Parses CFTC Legacy Futures-Only CSV/TXT (`annual.txt` with header OR `deafut.txt` headerless).
    Standard positional columns (0-based):
      0: Market_and_Exchange_Names
      1: As_of_Date_In_Form_YYMMDD
      2: As_of_Date_In_Form_YYYY-MM-DD (or Report_Date_as_MM_DD_YYYY)
      3: CFTC_Contract_Market_Code
      7: Open_Interest_All
      8: NonComm_Positions_Long_All
      9: NonComm_Positions_Short_All
     10: NonComm_Positions_Spread_All
     11: Comm_Positions_Long_All
     12: Comm_Positions_Short_All
     15: NonRept_Positions_Long_All
     16: NonRept_Positions_Short_All
    Returns {instrument_id: {date_iso: [oi, nc_l, nc_s, nc_sp, c_l, c_s, nr_l, nr_s]}}.
    """
    out: Dict[str, Dict[str, List[int]]] = {}
    reader = csv.reader(io.StringIO(text))

    idx_yymmdd, idx_ymd, idx_code = 1, 2, 3
    idx_oi, idx_ncl, idx_ncs, idx_ncsp = 7, 8, 9, 10
    idx_cl, idx_cs, idx_nrl, idx_nrs = 11, 12, 15, 16

    first_row = True
    for row in reader:
        if not row or len(row) < 17:
            continue
        if first_row:
            first_row = False
            hdr_check = row[0].strip().lower()
            is_hdr = has_header if has_header is not None else ("market" in hdr_check or "exchange" in hdr_check)
            if is_hdr:
                norm_h = [re.sub(r"[^a-z0-9]+", "_", h.strip().lower()).strip("_") for h in row]
                def _find(cands: Tuple[str, ...], default: int) -> int:
                    for c in cands:
                        if c in norm_h:
                            return norm_h.index(c)
                    return default
                idx_yymmdd = _find(("as_of_date_in_form_yymmdd",), 1)
                idx_ymd = _find(("as_of_date_in_form_yyyy_mm_dd", "report_date_as_yyyy_mm_dd", "report_date_as_mm_dd_yyyy"), 2)
                idx_code = _find(("cftc_contract_market_code",), 3)
                idx_oi = _find(("open_interest_all",), 7)
                idx_ncl = _find(("noncomm_positions_long_all",), 8)
                idx_ncs = _find(("noncomm_positions_short_all",), 9)
                idx_ncsp = _find(("noncomm_postions_spread_all", "noncomm_positions_spread_all"), 10)
                idx_cl = _find(("comm_positions_long_all",), 11)
                idx_cs = _find(("comm_positions_short_all",), 12)
                idx_nrl = _find(("nonrept_positions_long_all",), 15)
                idx_nrs = _find(("nonrept_positions_short_all",), 16)
                continue

        code = _norm_cftc_code(row[idx_code])
        inst_id = CFTC_CODE_TO_ID.get(code)
        if not inst_id:
            continue

        dt_iso = _parse_cftc_date(row[idx_yymmdd], row[idx_ymd])
        if not dt_iso:
            continue

        vals = [
            _to_int(row[idx_oi]),
            _to_int(row[idx_ncl]),
            _to_int(row[idx_ncs]),
            _to_int(row[idx_ncsp]),
            _to_int(row[idx_cl]),
            _to_int(row[idx_cs]),
            _to_int(row[idx_nrl]),
            _to_int(row[idx_nrs]),
        ]
        if vals[0] <= 0:
            continue
        out.setdefault(inst_id, {})[dt_iso] = vals

    return out


def parse_cftc_annual_zip_bytes(zip_bytes: bytes) -> Dict[str, Dict[str, List[int]]]:
    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        txt_members = [n for n in zf.namelist() if n.lower().endswith((".txt", ".csv"))]
        if not txt_members:
            raise ValueError("No .txt/.csv file found inside CFTC annual zip")
        raw_txt = zf.read(txt_members[0]).decode("utf-8", errors="replace")
        return parse_cftc_csv_text(raw_txt, has_header=True)


def parse_cftc_local_xls(filepath: str) -> Dict[str, Dict[str, List[int]]]:
    if not HAS_XLRD:
        raise RuntimeError("xlrd is not installed; cannot read legacy .xls file")
    wb = xlrd.open_workbook(filepath, on_demand=True)
    sh = wb.sheet_by_index(0)
    headers = [re.sub(r"[^a-z0-9]+", "_", str(sh.cell_value(0, c)).strip().lower()).strip("_") for c in range(sh.ncols)]

    def _find(cands: Tuple[str, ...], default: int) -> int:
        for c in cands:
            if c in headers:
                return headers.index(c)
        return default

    idx_yymmdd = _find(("as_of_date_in_form_yymmdd",), 1)
    idx_ymd = _find(("report_date_as_mm_dd_yyyy", "as_of_date_in_form_yyyy_mm_dd"), 2)
    idx_code = _find(("cftc_contract_market_code",), 3)
    idx_oi = _find(("open_interest_all",), 7)
    idx_ncl = _find(("noncomm_positions_long_all",), 8)
    idx_ncs = _find(("noncomm_positions_short_all",), 9)
    idx_ncsp = _find(("noncomm_postions_spread_all", "noncomm_positions_spread_all"), 10)
    idx_cl = _find(("comm_positions_long_all",), 11)
    idx_cs = _find(("comm_positions_short_all",), 12)
    idx_nrl = _find(("nonrept_positions_long_all",), 15)
    idx_nrs = _find(("nonrept_positions_short_all",), 16)

    out: Dict[str, Dict[str, List[int]]] = {}
    for r in range(1, sh.nrows):
        code = _norm_cftc_code(sh.cell_value(r, idx_code))
        inst_id = CFTC_CODE_TO_ID.get(code)
        if not inst_id:
            continue
        dt_iso = _parse_cftc_date(sh.cell_value(r, idx_yymmdd), sh.cell_value(r, idx_ymd))
        if not dt_iso:
            continue
        vals = [
            _to_int(sh.cell_value(r, idx_oi)),
            _to_int(sh.cell_value(r, idx_ncl)),
            _to_int(sh.cell_value(r, idx_ncs)),
            _to_int(sh.cell_value(r, idx_ncsp)),
            _to_int(sh.cell_value(r, idx_cl)),
            _to_int(sh.cell_value(r, idx_cs)),
            _to_int(sh.cell_value(r, idx_nrl)),
            _to_int(sh.cell_value(r, idx_nrs)),
        ]
        if vals[0] <= 0:
            continue
        out.setdefault(inst_id, {})[dt_iso] = vals

    wb.release_resources()
    return out


def fetch_cftc_socrata(start_date_iso: str) -> Dict[str, Dict[str, List[int]]]:
    """Fallback fetcher using CFTC Public Reporting Socrata API (dataset 6dca-aqww)."""
    codes_sql = ",".join(f"'{c['cftc_code']}'" for c in INSTRUMENTS)
    where_clause = f"cftc_contract_market_code in({codes_sql}) AND report_date_as_yyyy_mm_dd >= '{start_date_iso}T00:00:00.000'"
    out: Dict[str, Dict[str, List[int]]] = {}
    limit = 5000
    offset = 0

    while True:
        params = urllib.parse.urlencode({
            "$where": where_clause,
            "$order": "report_date_as_yyyy_mm_dd ASC",
            "$limit": str(limit),
            "$offset": str(offset),
        })
        url = f"{CFTC_SOCRATA_URL}?{params}"
        raw = _http_get_bytes(url, timeout=45)
        rows = json.loads(raw.decode("utf-8"))
        if not isinstance(rows, list) or not rows:
            break
        for r in rows:
            code = _norm_cftc_code(r.get("cftc_contract_market_code"))
            inst_id = CFTC_CODE_TO_ID.get(code)
            if not inst_id:
                continue
            dt_iso = _parse_cftc_date(r.get("as_of_date_in_form_yymmdd"), r.get("report_date_as_yyyy_mm_dd"))
            if not dt_iso:
                continue
            vals = [
                _to_int(r.get("open_interest_all")),
                _to_int(r.get("noncomm_positions_long_all")),
                _to_int(r.get("noncomm_positions_short_all")),
                _to_int(r.get("noncomm_positions_spread_all")),
                _to_int(r.get("comm_positions_long_all")),
                _to_int(r.get("comm_positions_short_all")),
                _to_int(r.get("nonrept_positions_long_all")),
                _to_int(r.get("nonrept_positions_short_all")),
            ]
            if vals[0] > 0:
                out.setdefault(inst_id, {})[dt_iso] = vals
        if len(rows) < limit:
            break
        offset += limit

    return out


def fetch_cftc_updates(
    mode: str,
    years_back: int,
    start_year: int,
    local_file: str = "",
) -> Tuple[Dict[str, Dict[str, List[int]]], Dict[str, Any]]:
    """
    Collects CFTC Legacy Futures-Only data across target years + current Friday release.
    """
    merged: Dict[str, Dict[str, List[int]]] = {}
    stats: Dict[str, Any] = {
        "sources_ok": [],
        "sources_failed": [],
        "years_fetched": [],
        "latest_report_date": "",
        "rows_parsed": 0,
    }

    def absorb(chunk: Dict[str, Dict[str, List[int]]], tag: str) -> int:
        cnt = 0
        for iid, dt_map in chunk.items():
            target = merged.setdefault(iid, {})
            for dt_iso, vals in dt_map.items():
                target[dt_iso] = vals
                if dt_iso > stats["latest_report_date"]:
                    stats["latest_report_date"] = dt_iso
                cnt += 1
        stats["sources_ok"].append(f"{tag}:{cnt}")
        return cnt

    if local_file:
        p = Path(local_file)
        if not p.exists():
            raise FileNotFoundError(f"Local file not found: {local_file}")
        if p.suffix.lower() == ".xls":
            chunk = parse_cftc_local_xls(str(p))
        elif p.suffix.lower() == ".zip":
            chunk = parse_cftc_annual_zip_bytes(p.read_bytes())
        else:
            chunk = parse_cftc_csv_text(p.read_text(encoding="utf-8", errors="replace"))
        n = absorb(chunk, f"local:{p.name}")
        stats["rows_parsed"] = n
        print(f"  [cot-local] {p.name} -> {n:,} matched rows, latest={stats['latest_report_date'] or '-'}")
        return merged, stats

    cur_year = datetime.datetime.now(datetime.timezone.utc).year
    if mode == "backfill":
        sy = start_year if start_year >= 2006 else max(2015, cur_year - max(1, years_back))
        target_years = list(range(sy, cur_year + 1))
    else:
        # Weekly mode fetches current year + prior year (handles January rollover cleanly)
        target_years = [cur_year - 1, cur_year]

    for yr in target_years:
        url = CFTC_ANNUAL_ZIP_URL.format(year=yr)
        try:
            zbytes = _http_get_bytes(url, timeout=60)
            chunk = parse_cftc_annual_zip_bytes(zbytes)
            n = absorb(chunk, f"deacot{yr}")
            stats["years_fetched"].append(yr)
            print(f"  [cftc-zip] deacot{yr}.zip -> {n:,} rows")
        except Exception as exc:
            stats["sources_failed"].append(f"deacot{yr}: {exc}")
            print(f"  [cftc-warn] deacot{yr}.zip failed: {exc}", file=sys.stderr)

    # Always pull latest CFTC release `deafut.txt` (twice-weekly Wed/Fri 15:30 ET)
    deafut_ok = False
    try:
        raw_txt = _http_get_bytes(CFTC_WEEKLY_TXT_URL, timeout=45).decode("utf-8", errors="replace")
        chunk = parse_cftc_csv_text(raw_txt, has_header=False)
        n = absorb(chunk, "deafut_latest")
        deafut_ok = n > 0
        print(f"  [cftc-latest] deafut.txt -> {n:,} rows")
    except Exception as exc:
        stats["sources_failed"].append(f"deafut.txt: {exc}")
        print(f"  [cftc-warn] deafut.txt failed: {exc}", file=sys.stderr)

    # Trigger CFTC Socrata Open Data API fallback if:
    #  (a) zip + deafut yielded 0 rows, OR
    #  (b) deafut.txt failed/empty, OR
    #  (c) latest parsed report date is > 4 days old (catches Socrata publishing ahead of deafut.txt or Jan rollover)
    total_parsed = sum(len(v) for v in merged.values())
    latest_dt_obj = _parse_iso_date_safe(stats.get("latest_report_date"))
    today_utc = datetime.datetime.now(datetime.timezone.utc).date()
    is_stale_latest = (latest_dt_obj is None) or ((today_utc - latest_dt_obj).days > 4)

    if total_parsed == 0 or (not deafut_ok) or is_stale_latest:
        if total_parsed == 0:
            fallback_start = f"{target_years[0]}-01-01"
            reason = "no rows from zip/deafut"
        else:
            fallback_start = (today_utc - datetime.timedelta(days=45)).isoformat()
            reason = "deafut.txt failed" if not deafut_ok else f"latest={stats.get('latest_report_date') or '-'} >4d old"
        try:
            print(f"  [cftc-socrata] Checking CFTC Socrata API since {fallback_start} ({reason})...")
            chunk = fetch_cftc_socrata(fallback_start)
            n = absorb(chunk, "socrata_6dca_aqww")
            total_parsed = sum(len(v) for v in merged.values())
            print(f"  [cftc-socrata] Parsed {n:,} rows (latest={stats['latest_report_date'] or '-'})")
        except Exception as exc:
            stats["sources_failed"].append(f"socrata: {exc}")
            print(f"  [cftc-warn] Socrata fallback failed: {exc}", file=sys.stderr)

    stats["rows_parsed"] = total_parsed
    return merged, stats


# ---------------------------------------------------------------------------
# History Merge & Exact COT.xlsm Indicator Engine
# ---------------------------------------------------------------------------
def merge_cot_history(
    existing_rows: List[List[Any]],
    incoming_by_date: Dict[str, List[int]],
) -> Tuple[List[List[Any]], int]:
    """
    Merge-safe chronological upsert of raw CFTC weekly rows:
      [date_iso, oi, nc_long, nc_short, nc_spread, c_long, c_short, nr_long, nr_short]
    Returns (sorted_rows_asc, changed_count).
    """
    by_date: Dict[str, List[Any]] = {}
    for r in existing_rows:
        if isinstance(r, list) and len(r) >= 9:
            dt_iso = str(r[0]).strip()
            if re.match(r"^\d{4}-\d{2}-\d{2}$", dt_iso):
                by_date[dt_iso] = [dt_iso] + [int(x) for x in r[1:9]]

    changed = 0
    for dt_iso, vals in incoming_by_date.items():
        if len(vals) < 8 or int(vals[0]) <= 0:
            continue
        new_row = [dt_iso] + [int(x) for x in vals[:8]]
        prev = by_date.get(dt_iso)
        if prev != new_row:
            by_date[dt_iso] = new_row
            changed += 1

    sorted_rows = [by_date[d] for d in sorted(by_date.keys())]
    return sorted_rows, changed


def _parse_iso_date_safe(s: Any) -> Optional[datetime.date]:
    try:
        return datetime.date.fromisoformat(str(s or "").strip()[:10])
    except Exception:
        return None


def _start_idx_for_days_asc(dates_asc: List[Optional[datetime.date]], idx: int, days_back: int, fallback_rows: int) -> int:
    """
    Calendar-day window start index (ascending order).
    Preserves true 52W (364d), 26W (182d), 3Y (1095d), and 5Y (1825d) lookbacks
    across CFTC's transition from weekly to twice-weekly (Mon/Wed) releases.
    """
    cur_d = dates_asc[idx] if 0 <= idx < len(dates_asc) else None
    if cur_d is None:
        return max(0, idx - fallback_rows + 1)
    cutoff = cur_d - datetime.timedelta(days=days_back)
    start = idx
    while start > 0:
        prev_d = dates_asc[start - 1]
        if prev_d is not None and prev_d < cutoff:
            break
        start -= 1
    return start


def _end_row_for_days_desc(dates_desc: List[Optional[datetime.date]], offset: int, days_back: int, fallback_rows: int) -> int:
    """
    Calendar-day window end row (1-based Excel row, descending order where offset 0 = Row 3).
    """
    n = len(dates_desc)
    max_row = 2 + n
    cur_d = dates_desc[offset] if 0 <= offset < n else None
    if cur_d is None:
        return min(max_row, 3 + offset + fallback_rows - 1)
    cutoff = cur_d - datetime.timedelta(days=days_back)
    end_off = offset
    while end_off + 1 < n:
        nxt_d = dates_desc[end_off + 1]
        if nxt_d is not None and nxt_d < cutoff:
            break
        end_off += 1
    return 3 + end_off


def _stoch_pct(
    series: List[float],
    idx: int,
    window: int,
    dates_asc: Optional[List[Optional[datetime.date]]] = None,
    days_back: int = 0,
) -> Optional[float]:
    """
    Min-Max stochastic oscillator ending at `idx` (ascending order).
    Uses exact calendar-day lookback when `dates_asc` and `days_back` are provided so
    52W/26W/3Y/5Y remain accurate under CFTC's twice-weekly release schedule.
    """
    if dates_asc is not None and days_back > 0:
        start = _start_idx_for_days_asc(dates_asc, idx, days_back, window)
    else:
        start = max(0, idx - window + 1)
    seg = series[start:idx + 1]
    if len(seg) < 2:
        return None
    lo = min(seg)
    hi = max(seg)
    if hi <= lo:
        return 50.0
    return round(((series[idx] - lo) / (hi - lo)) * 100.0, 2)


def _signal_zone(val: Optional[float]) -> str:
    """Matches exact COT.xlsm Main sheet thresholds: 100%=Top, >90%=Near Top, <10%=Near Bottom, 0%=Bottom."""
    if val is None:
        return "Neutral"
    if val >= 99.995:
        return "Top"
    if val > 90.0:
        return "Near Top"
    if val <= 0.005:
        return "Bottom"
    if val < 10.0:
        return "Near Bottom"
    return "Neutral"


def compute_instrument_analytics(rows_asc: List[List[Any]]) -> Dict[str, Any]:
    """
    Computes complete weekly COT analytics for one instrument in chronological order,
    returning latest snapshot metrics + compact time-series for web charts.
    """
    n = len(rows_asc)
    if n == 0:
        return {"latest": None, "series": []}

    net_nc: List[int] = []
    net_nc_wilco: List[float] = []
    net_comm: List[int] = []
    net_comm_wilco: List[float] = []
    diff_arr: List[int] = []
    net_small: List[int] = []
    small_pct_oi: List[float] = []

    nc_chg_arr: List[int] = []
    comm_chg_arr: List[int] = []
    small_chg_arr: List[int] = []

    for i, r in enumerate(rows_asc):
        oi = int(r[1])
        ncl, ncs, ncsp = int(r[2]), int(r[3]), int(r[4])
        cl, cs = int(r[5]), int(r[6])
        nrl, nrs = int(r[7]), int(r[8])

        j = ncl - ncs
        l = cl - cs
        q = nrl - nrs
        net_nc.append(j)
        net_nc_wilco.append((j / oi) if oi > 0 else 0.0)
        net_comm.append(l)
        net_comm_wilco.append((l / oi) if oi > 0 else 0.0)
        diff_arr.append(j - l)
        net_small.append(q)
        small_pct_oi.append((q / oi) if oi > 0 else 0.0)

        if i == 0:
            nc_chg_arr.append(0)
            comm_chg_arr.append(0)
            small_chg_arr.append(0)
        else:
            nc_chg_arr.append(j - net_nc[i - 1])
            comm_chg_arr.append(l - net_comm[i - 1])
            small_chg_arr.append(q - net_small[i - 1])

    idx = n - 1
    cur = rows_asc[idx]
    prev = rows_asc[idx - 1] if idx >= 1 else None

    oi = int(cur[1])
    ncl, ncs, ncsp = int(cur[2]), int(cur[3]), int(cur[4])
    cl, cs = int(cur[5]), int(cur[6])
    nrl, nrs = int(cur[7]), int(cur[8])

    nc_tot = ncl + ncs
    nc_long_pct = round((ncl / nc_tot) * 100.0, 1) if nc_tot > 0 else 50.0
    nc_short_pct = round((ncs / nc_tot) * 100.0, 1) if nc_tot > 0 else 50.0

    c_tot = cl + cs
    c_long_pct = round((cl / c_tot) * 100.0, 1) if c_tot > 0 else 50.0
    c_short_pct = round((cs / c_tot) * 100.0, 1) if c_tot > 0 else 50.0

    if prev:
        oi_chg = oi - int(prev[1])
        nc_l_chg = ncl - int(prev[2])
        nc_s_chg = ncs - int(prev[3])
        sp_chg = ncsp - int(prev[4])
        c_l_chg = cl - int(prev[5])
        c_s_chg = cs - int(prev[6])
        nr_l_chg = nrl - int(prev[7])
        nr_s_chg = nrs - int(prev[8])
    else:
        oi_chg = nc_l_chg = nc_s_chg = sp_chg = c_l_chg = c_s_chg = nr_l_chg = nr_s_chg = 0

    net_nc_chg = nc_l_chg - nc_s_chg
    net_comm_chg = c_l_chg - c_s_chg
    net_small_chg = nr_l_chg - nr_s_chg

    direction_pct = round((sp_chg / oi_chg) * 100.0, 1) if oi_chg != 0 else 0.0
    direction_bias = "Non-Directional" if direction_pct > 50.0 else "Directional"

    dates_asc = [_parse_iso_date_safe(r[0]) for r in rows_asc]
    diff_f = [float(x) for x in diff_arr]
    nc_f = [float(x) for x in net_nc]
    comm_f = [float(x) for x in net_comm]
    nc_chg_f = [float(x) for x in nc_chg_arr]

    cot_rsi_52w = _stoch_pct(diff_f, idx, 52, dates_asc, 364)
    cot_rsi_26w = _stoch_pct(diff_f, idx, 26, dates_asc, 182)
    cot_idx_nc = _stoch_pct(nc_f, idx, 52, dates_asc, 364)
    cot_idx_comm = _stoch_pct(comm_f, idx, 52, dates_asc, 364)
    wilco_3y_nc = _stoch_pct(net_nc_wilco, idx, 156, dates_asc, 1095)
    wilco_3y_comm = _stoch_pct(net_comm_wilco, idx, 156, dates_asc, 1095)
    wilco_5y_nc = _stoch_pct(net_nc_wilco, idx, 260, dates_asc, 1825)
    wilco_5y_comm = _stoch_pct(net_comm_wilco, idx, 260, dates_asc, 1825)
    nc_chg_rsi_52w = _stoch_pct(nc_chg_f, idx, 52, dates_asc, 364)
    nc_chg_rsi_prev = _stoch_pct(nc_chg_f, idx - 1, 52, dates_asc, 364) if idx >= 2 else None
    nc_chg_rsi_delta = round(nc_chg_rsi_52w - nc_chg_rsi_prev, 2) if (nc_chg_rsi_52w is not None and nc_chg_rsi_prev is not None) else 0.0

    # Institutional sentiment summary & weekly net flip flag
    prev_net_nc = net_nc[idx - 1] if idx >= 1 else net_nc[idx]
    net_flip = ""
    if prev_net_nc <= 0 < net_nc[idx]:
        net_flip = "Flip Bullish"
    elif prev_net_nc >= 0 > net_nc[idx]:
        net_flip = "Flip Bearish"

    if nc_long_pct >= 65.0:
        sentiment = "Strongly Bullish"
    elif nc_long_pct >= 53.0:
        sentiment = "Bullish"
    elif nc_short_pct >= 65.0:
        sentiment = "Strongly Bearish"
    elif nc_short_pct >= 53.0:
        sentiment = "Bearish"
    else:
        sentiment = "Neutral"

    latest = {
        "date": cur[0],
        "oi": oi,
        "oi_change": oi_chg,
        "nc_long": ncl,
        "nc_short": ncs,
        "nc_spread": ncsp,
        "nc_long_chg": nc_l_chg,
        "nc_short_chg": nc_s_chg,
        "nc_spread_chg": sp_chg,
        "nc_long_pct": nc_long_pct,
        "nc_short_pct": nc_short_pct,
        "net_nc": net_nc[idx],
        "net_nc_change": net_nc_chg,
        "net_nc_wilco_pct": round(net_nc_wilco[idx] * 100.0, 2),
        "c_long": cl,
        "c_short": cs,
        "c_long_chg": c_l_chg,
        "c_short_chg": c_s_chg,
        "c_long_pct": c_long_pct,
        "c_short_pct": c_short_pct,
        "net_comm": net_comm[idx],
        "net_comm_change": net_comm_chg,
        "net_comm_wilco_pct": round(net_comm_wilco[idx] * 100.0, 2),
        "nr_long": nrl,
        "nr_short": nrs,
        "nr_long_chg": nr_l_chg,
        "nr_short_chg": nr_s_chg,
        "net_small": net_small[idx],
        "net_small_change": net_small_chg,
        "small_pct_oi": round(small_pct_oi[idx] * 100.0, 2),
        "direction_bias": direction_bias,
        "direction_pct": direction_pct,
        "cot_rsi_52w": cot_rsi_52w,
        "cot_rsi_52w_sig": _signal_zone(cot_rsi_52w),
        "cot_rsi_26w": cot_rsi_26w,
        "cot_rsi_26w_sig": _signal_zone(cot_rsi_26w),
        "cot_index_nc": cot_idx_nc,
        "cot_index_nc_sig": _signal_zone(cot_idx_nc),
        "cot_index_comm": cot_idx_comm,
        "cot_index_comm_sig": _signal_zone(cot_idx_comm),
        "wilco_3y_nc": wilco_3y_nc,
        "wilco_3y_nc_sig": _signal_zone(wilco_3y_nc),
        "wilco_3y_comm": wilco_3y_comm,
        "wilco_3y_comm_sig": _signal_zone(wilco_3y_comm),
        "wilco_5y_nc": wilco_5y_nc,
        "wilco_5y_nc_sig": _signal_zone(wilco_5y_nc),
        "wilco_5y_comm": wilco_5y_comm,
        "nc_chg_rsi_52w": nc_chg_rsi_52w,
        "nc_chg_rsi_52w_sig": _signal_zone(nc_chg_rsi_52w),
        "nc_chg_rsi_delta": nc_chg_rsi_delta,
        "sentiment": sentiment,
        "net_flip": net_flip,
        "weeks": n,
        "sparkline_net_nc_12w": net_nc[-12:],
    }

    # Build compact derived series for interactive chart history (all weeks)
    series: List[List[Any]] = []
    for i, r in enumerate(rows_asc):
        c52 = _stoch_pct(diff_f, i, 52, dates_asc, 364)
        ci_nc = _stoch_pct(nc_f, i, 52, dates_asc, 364)
        w3_nc = _stoch_pct(net_nc_wilco, i, 156, dates_asc, 1095)
        series.append([
            r[0],
            int(r[1]),
            net_nc[i],
            net_comm[i],
            net_small[i],
            nc_chg_arr[i],
            c52 if c52 is not None else None,
            ci_nc if ci_nc is not None else None,
            w3_nc if w3_nc is not None else None,
        ])

    return {"latest": latest, "series": series}


def build_latest_cot_summary(
    histories: Dict[str, List[List[Any]]],
    now_iso: str,
    sync_source: str,
) -> Tuple[Dict[str, Any], Dict[str, List[List[Any]]]]:
    items: List[Dict[str, Any]] = []
    series_by_id: Dict[str, List[List[Any]]] = {}
    latest_dates: List[str] = []

    for meta in INSTRUMENTS:
        iid = meta["id"]
        rows = histories.get(iid, [])
        res = compute_instrument_analytics(rows)
        series_by_id[iid] = res["series"]
        lat = res["latest"]
        if lat and lat.get("date"):
            latest_dates.append(lat["date"])
        entry: Dict[str, Any] = {
            "id": iid,
            "name": meta["name"],
            "short": meta["short"],
            "category": meta["category"],
            "cftc_code": meta["cftc_code"],
            "exchange": meta["exchange"],
            "chart_symbol": meta["chart_symbol"],
            "sheet": meta["sheet"],
        }
        if lat:
            entry.update(lat)
        else:
            entry.update({
                "date": "", "oi": 0, "oi_change": 0,
                "nc_long": 0, "nc_short": 0, "nc_spread": 0,
                "nc_long_chg": 0, "nc_short_chg": 0, "nc_spread_chg": 0,
                "nc_long_pct": 50.0, "nc_short_pct": 50.0,
                "net_nc": 0, "net_nc_change": 0, "net_nc_wilco_pct": 0.0,
                "c_long": 0, "c_short": 0, "c_long_chg": 0, "c_short_chg": 0,
                "c_long_pct": 50.0, "c_short_pct": 50.0,
                "net_comm": 0, "net_comm_change": 0, "net_comm_wilco_pct": 0.0,
                "nr_long": 0, "nr_short": 0, "nr_long_chg": 0, "nr_short_chg": 0,
                "net_small": 0, "net_small_change": 0, "small_pct_oi": 0.0,
                "direction_bias": "Directional", "direction_pct": 0.0,
                "cot_rsi_52w": None, "cot_rsi_52w_sig": "Neutral",
                "cot_rsi_26w": None, "cot_rsi_26w_sig": "Neutral",
                "cot_index_nc": None, "cot_index_nc_sig": "Neutral",
                "cot_index_comm": None, "cot_index_comm_sig": "Neutral",
                "wilco_3y_nc": None, "wilco_3y_nc_sig": "Neutral",
                "wilco_3y_comm": None, "wilco_3y_comm_sig": "Neutral",
                "wilco_5y_nc": None, "wilco_5y_nc_sig": "Neutral",
                "wilco_5y_comm": None,
                "nc_chg_rsi_52w": None, "nc_chg_rsi_52w_sig": "Neutral",
                "nc_chg_rsi_delta": 0.0,
                "sentiment": "Neutral", "net_flip": "", "weeks": 0,
                "sparkline_net_nc_12w": [],
            })
        items.append(entry)

    latest_payload = {
        "version": 1,
        "updated_at": now_iso,
        "report_date": max(latest_dates) if latest_dates else "",
        "source": sync_source,
        "report_type": "CFTC Legacy Futures-Only",
        "instruments": items,
    }
    return latest_payload, series_by_id


# ---------------------------------------------------------------------------
# Auto-Generated Self-Contained COT_Report_Master.xlsx (Live Excel Formulas!)
# Matches COT.xlsm's Main dashboard & per-instrument column structure A:AN
# with zero external [1]XLS links and zero macros.
# ---------------------------------------------------------------------------
def _xl_sheet_ref(sheet_name: str, cell_ref: str) -> str:
    safe = sheet_name.replace("'", "''")
    return f"'{safe}'!{cell_ref}"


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


def _excel_date_serial(dt_iso: Any) -> Optional[int]:
    d = _parse_iso_date_safe(dt_iso)
    if d is None:
        return None
    return (d - datetime.date(1899, 12, 30)).days


def _stoch_frac_desc(arr: List[float], start_idx: int, end_idx: int) -> float:
    """Exact Excel IFERROR((val - MIN)/(MAX - MIN), 0.5) returned as 0.0..1.0 fraction."""
    seg = arr[start_idx:end_idx + 1]
    if len(seg) < 2:
        return 0.5
    lo = min(seg)
    hi = max(seg)
    if hi <= lo:
        return 0.5
    return (arr[start_idx] - lo) / (hi - lo)


def _sig_label_from_frac(frac: float, fallback_lbl: str) -> str:
    if frac >= 0.9999:
        return "Top"
    if 0.9 < frac < 0.9999:
        return "Near Top"
    if 0.0001 < frac < 0.1:
        return "Near Bottom"
    if frac <= 0.0001:
        return "Bottom"
    return fallback_lbl


def _inject_cached_formula_values_xlsx(
    xlsx_bytes: bytes,
    cached_by_sheet: Dict[str, Dict[str, Any]],
) -> bytes:
    """
    Fast pure-Python OOXML post-processor: injects cached <v> values into formula cells
    while keeping every live <f> formula, style, color, width, and border 100% untouched.
    Eliminates blank cells in Microsoft Excel Protected View (no LibreOffice needed).
    """
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns_main)
    ET.register_namespace("r", ns_rel)

    in_buf = io.BytesIO(xlsx_bytes)
    out_buf = io.BytesIO()

    with zipfile.ZipFile(in_buf, "r") as zin:
        # Map worksheet name -> zip member path via workbook.xml + workbook.xml.rels
        path_to_sheet: Dict[str, str] = {}
        try:
            wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
            rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
            rel_map: Dict[str, str] = {}
            for r_el in rels_root:
                rid = r_el.attrib.get("Id", "")
                tgt = r_el.attrib.get("Target", "").lstrip("/")
                if rid and tgt:
                    rel_map[rid] = tgt if tgt.startswith("xl/") else f"xl/{tgt}"
            sheets_el = wb_root.find(f"{{{ns_main}}}sheets")
            if sheets_el is not None:
                for sh_el in sheets_el.findall(f"{{{ns_main}}}sheet"):
                    sname = sh_el.attrib.get("name", "")
                    rid = sh_el.attrib.get(f"{{{ns_rel}}}id", "")
                    if sname and rid in rel_map:
                        path_to_sheet[rel_map[rid]] = sname
        except Exception as exc:
            print(f"  [cot-cache-warn] Could not map sheet paths for <v> caching: {exc}", file=sys.stderr)
            return xlsx_bytes

        with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                sheet_name = path_to_sheet.get(item.filename)
                val_map = cached_by_sheet.get(sheet_name) if sheet_name else None
                if val_map:
                    try:
                        root = ET.fromstring(raw)
                        sd = root.find(f"{{{ns_main}}}sheetData")
                        if sd is not None:
                            for row_el in sd.findall(f"{{{ns_main}}}row"):
                                for c_el in row_el.findall(f"{{{ns_main}}}c"):
                                    ref = c_el.attrib.get("r", "")
                                    if ref not in val_map:
                                        continue
                                    f_el = c_el.find(f"{{{ns_main}}}f")
                                    if f_el is None:
                                        continue
                                    val = val_map[ref]
                                    if val is None:
                                        continue
                                    v_el = c_el.find(f"{{{ns_main}}}v")
                                    if v_el is None:
                                        v_el = ET.SubElement(c_el, f"{{{ns_main}}}v")
                                    if isinstance(val, bool):
                                        c_el.attrib["t"] = "b"
                                        v_el.text = "1" if val else "0"
                                    elif isinstance(val, (int, float)):
                                        c_el.attrib.pop("t", None)
                                        if isinstance(val, float):
                                            v_el.text = f"{val:.10g}"
                                        else:
                                            v_el.text = str(val)
                                    else:
                                        c_el.attrib["t"] = "str"
                                        v_el.text = str(val)
                        raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    except Exception as exc:
                        print(f"  [cot-cache-warn] Failed caching <v> on {sheet_name}: {exc}", file=sys.stderr)
                zout.writestr(item, raw)

    return out_buf.getvalue()


def _col_letter_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def build_cot_master_excel_bytes(
    latest_payload: Dict[str, Any],
    histories: Dict[str, List[List[Any]]],
) -> Optional[bytes]:
    if not HAS_OPENPYXL:
        print("  [excel-skip] openpyxl not installed; skipping COT_Report_Master.xlsx generation", file=sys.stderr)
        return None

    wb = openpyxl.Workbook()
    ws_main = wb.active
    ws_main.title = "Main"
    ws_main.views.sheetView[0].showGridLines = True

    fill_title = PatternFill("solid", fgColor="0F172A")
    fill_cat = PatternFill("solid", fgColor="1E293B")
    fill_date_hdr = PatternFill("solid", fgColor="1E293B")
    fill_yellow_data = PatternFill("solid", fgColor="FEF08A")  # Soft highlighter yellow (data cells only)
    fill_pos = PatternFill("solid", fgColor="DCFCE7")
    fill_neg = PatternFill("solid", fgColor="FEE2E2")
    fill_top = PatternFill("solid", fgColor="FEE2E2")
    fill_ntop = PatternFill("solid", fgColor="FFEDD5")
    fill_bot = PatternFill("solid", fgColor="DCFCE7")
    fill_nbot = PatternFill("solid", fgColor="E0F2FE")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

    # 4-Color Sequential Category Heading Palette (Top Group Fill, Sub-Header Fill)
    group_palette = [
        (PatternFill("solid", fgColor="1E3A8A"), PatternFill("solid", fgColor="2B4C9E")),  # Deep Navy / Indigo
        (PatternFill("solid", fgColor="0F766E"), PatternFill("solid", fgColor="148F84")),  # Deep Teal
        (PatternFill("solid", fgColor="5B21B6"), PatternFill("solid", fgColor="6D28D9")),  # Royal Purple
        (PatternFill("solid", fgColor="9A3412"), PatternFill("solid", fgColor="B45309")),  # Warm Amber-Brown
    ]

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, color="CBD5E1")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_cat = Font(name="Calibri", size=10, bold=True, color="F87171")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_reg = Font(name="Calibri", size=10, color="1E293B")
    font_black = Font(name="Calibri", size=10, bold=False, color="000000")
    font_black_bold = Font(name="Calibri", size=10, bold=True, color="000000")
    font_pos = Font(name="Calibri", size=10, bold=True, color="166534")
    font_neg = Font(name="Calibri", size=10, bold=True, color="991B1B")
    font_warn = Font(name="Calibri", size=10, bold=True, color="9A3412")
    font_info = Font(name="Calibri", size=10, bold=True, color="075985")

    thin = Side(style="thin", color="CBD5E1")
    thin_hdr = Side(style="thin", color="94A3B8")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_hdr = Border(left=thin_hdr, right=thin_hdr, top=thin_hdr, bottom=thin_hdr)

    total_main_cols = 22  # A..V

    # Banner rows 1-2
    ws_main.merge_cells("A1:V1")
    ws_main["A1"] = "BarReplay — Commitment of Traders (COT) Legacy Futures-Only Master Dashboard"
    ws_main["A1"].font = font_title
    ws_main["A1"].fill = fill_title
    ws_main["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_main.row_dimensions[1].height = 28

    ws_main.merge_cells("A2:V2")
    ws_main["A2"] = (
        f"Report Date (CFTC Twice-Weekly As Of): {_fmt_dd_mmm_yyyy(latest_payload.get('report_date'))}   |   "
        f"Instruments: {len(INSTRUMENTS)} (34 Classic + BTC/ETH/SOL)   |   Auto-Synced UTC: {latest_payload.get('updated_at')}"
    )
    ws_main["A2"].font = font_sub
    ws_main["A2"].fill = fill_title
    ws_main["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_main.row_dimensions[2].height = 20

    # Group Headers Row 4 & Subheaders Row 5 (4 Core Yellow Columns sit directly after Report Date in C:F)
    main_groups = [
        ("A", "B", "Instrument"),
        ("C", "F", "Non-Comm Key Data"),
        ("G", "K", "Net Change & Split"),
        ("L", "M", "Direction"),
        ("N", "O", "COT RSI"),
        ("P", "Q", "COT Index (52W)"),
        ("R", "S", "Wilco Index (3Y)"),
        ("T", "U", "Wilco Index (5Y)"),
        ("V", "V", "Net Chg 52W RSI"),
    ]
    main_col_sub_fills: Dict[int, PatternFill] = {}
    for g_idx, (c_start, c_end, lbl) in enumerate(main_groups):
        top_fill, sub_fill = group_palette[g_idx % len(group_palette)]
        s_num = _col_letter_to_num(c_start)
        e_num = _col_letter_to_num(c_end)
        if e_num > s_num:
            ws_main.merge_cells(start_row=4, start_column=s_num, end_row=4, end_column=e_num)
        for ci in range(s_num, e_num + 1):
            c4 = ws_main.cell(row=4, column=ci)
            c4.fill = top_fill
            c4.border = border_hdr
            main_col_sub_fills[ci] = sub_fill
        top_c = ws_main.cell(row=4, column=s_num, value=lbl)
        top_c.font = font_hdr
        top_c.alignment = Alignment(horizontal="center", vertical="center")
    ws_main.row_dimensions[4].height = 23

    sub_headers = [
        "Instrument", "Report Date",
        "N-Com Long", "N-Com Short", "Net N-Com", "Spread Chg",
        "N-Comm Chg", "N-C Long %", "N-C Short %", "Comm Chg", "Small Chg",
        "Bias", "Dir %",
        "52 Weeks", "26 Weeks",
        "N-Comm", "Comm",
        "N-Comm 3Y", "Comm 3Y",
        "N-Comm 5Y", "Comm 5Y",
        "NC Chg RSI",
    ]
    widths = [24, 14, 13, 13, 13, 13, 13, 11, 11, 13, 12, 16, 10, 13, 13, 13, 13, 13, 13, 13, 13, 13]
    for ci, (h, w) in enumerate(zip(sub_headers, widths), start=1):
        cell = ws_main.cell(row=5, column=ci, value=h)
        cell.font = font_hdr
        cell.fill = main_col_sub_fills.get(ci, fill_date_hdr)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_hdr
        ws_main.column_dimensions[get_column_letter(ci)].width = w
    ws_main.row_dimensions[5].height = 22

    # 1. Create all 37 individual instrument tabs with 4-color sequential headings & yellow highlight on C, D, J, AG data
    inst_yellow_cols = {3, 4, 10, 33}  # C (Long), D (Short), J (Net N-Com), AG (Spread Chg)
    inst_groups = [
        ("B", "B", "O-Interest"),
        ("C", "E", "Non Commercial"),
        ("F", "G", "Commercial"),
        ("H", "I", "Small Traders"),
        ("J", "R", "Net Positions & COT RSI"),
        ("S", "T", "COT Index (52W)"),
        ("U", "V", "Wilco Index (3Y)"),
        ("W", "Y", "Non-Comm Change"),
        ("Z", "AB", "Commercial Change"),
        ("AC", "AE", "Small Traders Change"),
        ("AF", "AH", "OI / Spread / Bias"),
        ("AI", "AJ", "Non-Commercials"),
        ("AK", "AL", "Commercials"),
        ("AM", "AN", "Small Traders"),
        ("AO", "AP", "Wilco Index (5Y)"),
    ]
    inst_col_sub_fills: Dict[int, PatternFill] = {1: fill_date_hdr}
    for g_idx, (c_start, c_end, _lbl) in enumerate(inst_groups):
        _tf, sf = group_palette[g_idx % len(group_palette)]
        for ci in range(_col_letter_to_num(c_start), _col_letter_to_num(c_end) + 1):
            inst_col_sub_fills[ci] = sf

    col_hdrs = [
        "Date", "Open Interest",
        "Long", "Short", "Spread",
        "Long", "Short",
        "Long", "Short",
        "Net N-Com", "Net NC Wilco", "Net Com", "Net Com Wilco", "Difference",
        "COT RSI 52W", "COT RSI 26W", "Net Small", "Small % OI",
        "COT Idx NC", "COT Idx Com",
        "Wilco 3Y NC", "Wilco 3Y Com",
        "NC Long Chg", "NC Short Chg", "Net NC Chg",
        "Com Long Chg", "Com Short Chg", "Net Com Chg",
        "Sm Long Chg", "Sm Short Chg", "Net Sm Chg",
        "OI Change", "Spread Chg", "Possible Bias",
        "NC Chg 52W RSI", "NC RSI Chg",
        "Com Chg 52W RSI", "Com RSI Chg",
        "Sm Chg 52W RSI", "Sm RSI Chg",
        "Wilco 5Y NC", "Wilco 5Y Com",
    ]

    cached_by_sheet: Dict[str, Dict[str, Any]] = {"Main": {}}
    row3_cache_by_id: Dict[str, Dict[str, Any]] = {}

    for meta in INSTRUMENTS:
        iid = meta["id"]
        sh_name = meta["sheet"][:31]
        sh_cache: Dict[str, Any] = {}
        cached_by_sheet[sh_name] = sh_cache
        ws = wb.create_sheet(title=sh_name)
        ws.views.sheetView[0].showGridLines = True

        # Row 1: CFTC Code in A1 + Sequential Color-Coded Group Headers (B1:AP1)
        ws["A1"] = meta["cftc_code"]
        ws["A1"].font = Font(name="Calibri", size=10, bold=True, color="F87171")
        ws["A1"].fill = fill_title
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws["A1"].border = border_hdr

        for g_idx, (c_start, c_end, lbl) in enumerate(inst_groups):
            top_fill, _sf = group_palette[g_idx % len(group_palette)]
            s_num = _col_letter_to_num(c_start)
            e_num = _col_letter_to_num(c_end)
            if e_num > s_num:
                ws.merge_cells(start_row=1, start_column=s_num, end_row=1, end_column=e_num)
            for ci in range(s_num, e_num + 1):
                c1 = ws.cell(row=1, column=ci)
                c1.fill = top_fill
                c1.border = border_hdr
            top_c = ws.cell(row=1, column=s_num, value=lbl)
            top_c.font = font_hdr
            top_c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22

        # Row 2: Column Subheaders A2:AP2 colored to match their parent category heading
        for ci, h_txt in enumerate(col_hdrs, start=1):
            hc = ws.cell(row=2, column=ci, value=h_txt)
            hc.font = font_hdr
            hc.fill = inst_col_sub_fills.get(ci, fill_date_hdr)
            hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            hc.border = border_hdr
            ws.column_dimensions[get_column_letter(ci)].width = 14 if ci == 1 else 12.5
        ws.row_dimensions[2].height = 24

        # Write rows descending (newest release on Row 3, exact COT.xlsm convention!)
        rows_desc = list(reversed(histories.get(iid, [])))
        total_r = len(rows_desc)
        max_row = 2 + total_r
        dates_desc = [_parse_iso_date_safe(r[0]) for r in rows_desc]

        # Pre-compute descending numeric arrays for 100% exact cached <v> values (zero Protected View blanks)
        j_desc: List[float] = []
        k_desc: List[float] = []
        l_desc: List[float] = []
        m_desc: List[float] = []
        n_desc: List[float] = []
        q_desc: List[float] = []
        r_desc: List[float] = []
        y_desc: List[float] = []
        ab_desc: List[float] = []
        ae_desc: List[float] = []
        af_desc: List[int] = []
        ag_desc: List[int] = []
        w_desc: List[int] = []
        x_desc: List[int] = []
        z_desc: List[int] = []
        aa_desc: List[int] = []
        ac_desc: List[int] = []
        ad_desc: List[int] = []
        ah_desc: List[str] = []

        for idx_d, r in enumerate(rows_desc):
            b_v = int(r[1])
            c_v, d_v, e_v = int(r[2]), int(r[3]), int(r[4])
            f_v, g_v = int(r[5]), int(r[6])
            h_v, i_v = int(r[7]), int(r[8])
            j_v = c_v - d_v
            l_v = f_v - g_v
            q_v = h_v - i_v
            j_desc.append(float(j_v))
            k_desc.append((j_v / b_v) if b_v > 0 else 0.0)
            l_desc.append(float(l_v))
            m_desc.append((l_v / b_v) if b_v > 0 else 0.0)
            n_desc.append(float(j_v - l_v))
            q_desc.append(float(q_v))
            r_desc.append((q_v / b_v) if b_v > 0 else 0.0)

            if idx_d + 1 < total_r:
                nr = rows_desc[idx_d + 1]
                wv = c_v - int(nr[2])
                xv = d_v - int(nr[3])
                yv = wv - xv
                zv = f_v - int(nr[5])
                aav = g_v - int(nr[6])
                abv = zv - aav
                acv = h_v - int(nr[7])
                adv = i_v - int(nr[8])
                aev = acv - adv
                afv = b_v - int(nr[1])
                agv = e_v - int(nr[4])
                dir_ratio = ((agv * 100.0) / afv) if afv != 0 else 0.0
                ahv = "Non-Directional" if dir_ratio > 50.0 else "Directional"
            else:
                wv = xv = yv = zv = aav = abv = acv = adv = aev = afv = agv = 0
                ahv = "Directional"

            w_desc.append(wv); x_desc.append(xv); y_desc.append(float(yv))
            z_desc.append(zv); aa_desc.append(aav); ab_desc.append(float(abv))
            ac_desc.append(acv); ad_desc.append(adv); ae_desc.append(float(aev))
            af_desc.append(afv); ag_desc.append(agv); ah_desc.append(ahv)

        e52_rows = [_end_row_for_days_desc(dates_desc, idx_d, 364, 52) for idx_d in range(total_r)]
        e26_rows = [_end_row_for_days_desc(dates_desc, idx_d, 182, 26) for idx_d in range(total_r)]
        e156_rows = [_end_row_for_days_desc(dates_desc, idx_d, 1095, 156) for idx_d in range(total_r)]
        e260_rows = [_end_row_for_days_desc(dates_desc, idx_d, 1825, 260) for idx_d in range(total_r)]

        ai_desc = [_stoch_frac_desc(y_desc, idx_d, e52_rows[idx_d] - 3) for idx_d in range(total_r)]
        ak_desc = [_stoch_frac_desc(ab_desc, idx_d, e52_rows[idx_d] - 3) for idx_d in range(total_r)]
        am_desc = [_stoch_frac_desc(ae_desc, idx_d, e52_rows[idx_d] - 3) for idx_d in range(total_r)]

        for offset, r in enumerate(rows_desc):
            rn = 3 + offset
            dt_cell = ws.cell(row=rn, column=1, value=_iso_to_excel_date(r[0]))
            dt_cell.number_format = "dd-mmm-yyyy"
            dt_cell.alignment = Alignment(horizontal="center", vertical="center")

            for c_idx in range(1, 9):
                c_cell = ws.cell(row=rn, column=c_idx + 1, value=int(r[c_idx]))
                c_cell.number_format = "#,##0"

            e52 = e52_rows[offset]
            e26 = e26_rows[offset]
            e156 = e156_rows[offset]
            e260 = e260_rows[offset]

            o_v = _stoch_frac_desc(n_desc, offset, e52 - 3)
            p_v = _stoch_frac_desc(n_desc, offset, e26 - 3)
            s_v = _stoch_frac_desc(j_desc, offset, e52 - 3)
            t_v = _stoch_frac_desc(l_desc, offset, e52 - 3)
            u_v = _stoch_frac_desc(k_desc, offset, e156 - 3)
            v_v = _stoch_frac_desc(m_desc, offset, e156 - 3)
            ao_v = _stoch_frac_desc(k_desc, offset, e260 - 3)
            ap_v = _stoch_frac_desc(m_desc, offset, e260 - 3)
            ai_v = ai_desc[offset]
            aj_v = (ai_desc[offset] - ai_desc[offset + 1]) if (offset + 1 < total_r) else 0.0
            ak_v = ak_desc[offset]
            al_v = (ak_desc[offset] - ak_desc[offset + 1]) if (offset + 1 < total_r) else 0.0
            am_v = am_desc[offset]
            an_v = (am_desc[offset] - am_desc[offset + 1]) if (offset + 1 < total_r) else 0.0

            # Derived live Excel formulas matching COT.xlsm column-for-column
            ws.cell(row=rn, column=10, value=f"=C{rn}-D{rn}").number_format = "+#,##0;-#,##0;0"
            ws.cell(row=rn, column=11, value=f"=IF(B{rn}>0,J{rn}/B{rn},0)").number_format = "0.0%"
            ws.cell(row=rn, column=12, value=f"=F{rn}-G{rn}").number_format = "+#,##0;-#,##0;0"
            ws.cell(row=rn, column=13, value=f"=IF(B{rn}>0,L{rn}/B{rn},0)").number_format = "0.0%"
            ws.cell(row=rn, column=14, value=f"=J{rn}-L{rn}").number_format = "+#,##0;-#,##0;0"
            ws.cell(row=rn, column=15, value=f"=IFERROR((N{rn}-MIN(N{rn}:N{e52}))/(MAX(N{rn}:N{e52})-MIN(N{rn}:N{e52})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=16, value=f"=IFERROR((N{rn}-MIN(N{rn}:N{e26}))/(MAX(N{rn}:N{e26})-MIN(N{rn}:N{e26})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=17, value=f"=H{rn}-I{rn}").number_format = "+#,##0;-#,##0;0"
            ws.cell(row=rn, column=18, value=f"=IF(B{rn}>0,Q{rn}/B{rn},0)").number_format = "0.0%"
            ws.cell(row=rn, column=19, value=f"=IFERROR((J{rn}-MIN(J{rn}:J{e52}))/(MAX(J{rn}:J{e52})-MIN(J{rn}:J{e52})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=20, value=f"=IFERROR((L{rn}-MIN(L{rn}:L{e52}))/(MAX(L{rn}:L{e52})-MIN(L{rn}:L{e52})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=21, value=f"=IFERROR((K{rn}-MIN(K{rn}:K{e156}))/(MAX(K{rn}:K{e156})-MIN(K{rn}:K{e156})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=22, value=f"=IFERROR((M{rn}-MIN(M{rn}:M{e156}))/(MAX(M{rn}:M{e156})-MIN(M{rn}:M{e156})),0.5)").number_format = "0.0%"

            sh_cache[f"J{rn}"] = int(j_desc[offset])
            sh_cache[f"K{rn}"] = k_desc[offset]
            sh_cache[f"L{rn}"] = int(l_desc[offset])
            sh_cache[f"M{rn}"] = m_desc[offset]
            sh_cache[f"N{rn}"] = int(n_desc[offset])
            sh_cache[f"O{rn}"] = o_v
            sh_cache[f"P{rn}"] = p_v
            sh_cache[f"Q{rn}"] = int(q_desc[offset])
            sh_cache[f"R{rn}"] = r_desc[offset]
            sh_cache[f"S{rn}"] = s_v
            sh_cache[f"T{rn}"] = t_v
            sh_cache[f"U{rn}"] = u_v
            sh_cache[f"V{rn}"] = v_v

            if rn < max_row:
                nxt = rn + 1
                ws.cell(row=rn, column=23, value=f"=C{rn}-C{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=24, value=f"=D{rn}-D{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=25, value=f"=W{rn}-X{rn}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=26, value=f"=F{rn}-F{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=27, value=f"=G{rn}-G{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=28, value=f"=Z{rn}-AA{rn}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=29, value=f"=H{rn}-H{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=30, value=f"=I{rn}-I{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=31, value=f"=AC{rn}-AD{rn}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=32, value=f"=B{rn}-B{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=33, value=f"=E{rn}-E{nxt}").number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=34, value=f'=IF(IFERROR((AG{rn}*100)/AF{rn},0)>50,"Non-Directional","Directional")')
                sh_cache[f"W{rn}"] = w_desc[offset]
                sh_cache[f"X{rn}"] = x_desc[offset]
                sh_cache[f"Y{rn}"] = int(y_desc[offset])
                sh_cache[f"Z{rn}"] = z_desc[offset]
                sh_cache[f"AA{rn}"] = aa_desc[offset]
                sh_cache[f"AB{rn}"] = int(ab_desc[offset])
                sh_cache[f"AC{rn}"] = ac_desc[offset]
                sh_cache[f"AD{rn}"] = ad_desc[offset]
                sh_cache[f"AE{rn}"] = int(ae_desc[offset])
                sh_cache[f"AF{rn}"] = af_desc[offset]
                sh_cache[f"AG{rn}"] = ag_desc[offset]
                sh_cache[f"AH{rn}"] = ah_desc[offset]
            else:
                for ci in range(23, 34):
                    ws.cell(row=rn, column=ci, value=0).number_format = "+#,##0;-#,##0;0"
                ws.cell(row=rn, column=34, value="Directional")

            ws.cell(row=rn, column=35, value=f"=IFERROR((Y{rn}-MIN(Y{rn}:Y{e52}))/(MAX(Y{rn}:Y{e52})-MIN(Y{rn}:Y{e52})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=36, value=(f"=AI{rn}-AI{rn+1}" if rn < max_row else 0)).number_format = "+0.0%;-0.0%;0.0%"
            ws.cell(row=rn, column=37, value=f"=IFERROR((AB{rn}-MIN(AB{rn}:AB{e52}))/(MAX(AB{rn}:AB{e52})-MIN(AB{rn}:AB{e52})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=38, value=(f"=AK{rn}-AK{rn+1}" if rn < max_row else 0)).number_format = "+0.0%;-0.0%;0.0%"
            ws.cell(row=rn, column=39, value=f"=IFERROR((AE{rn}-MIN(AE{rn}:AE{e52}))/(MAX(AE{rn}:AE{e52})-MIN(AE{rn}:AE{e52})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=40, value=(f"=AM{rn}-AM{rn+1}" if rn < max_row else 0)).number_format = "+0.0%;-0.0%;0.0%"
            ws.cell(row=rn, column=41, value=f"=IFERROR((K{rn}-MIN(K{rn}:K{e260}))/(MAX(K{rn}:K{e260})-MIN(K{rn}:K{e260})),0.5)").number_format = "0.0%"
            ws.cell(row=rn, column=42, value=f"=IFERROR((M{rn}-MIN(M{rn}:M{e260}))/(MAX(M{rn}:M{e260})-MIN(M{rn}:M{e260})),0.5)").number_format = "0.0%"

            sh_cache[f"AI{rn}"] = ai_v
            if rn < max_row:
                sh_cache[f"AJ{rn}"] = aj_v
                sh_cache[f"AL{rn}"] = al_v
                sh_cache[f"AN{rn}"] = an_v
            sh_cache[f"AK{rn}"] = ak_v
            sh_cache[f"AM{rn}"] = am_v
            sh_cache[f"AO{rn}"] = ao_v
            sh_cache[f"AP{rn}"] = ap_v

            if offset == 0:
                c_tot_r3 = int(r[2]) + int(r[3])
                row3_cache_by_id[iid] = {
                    "date_serial": _excel_date_serial(r[0]),
                    "C3": int(r[2]), "D3": int(r[3]), "J3": int(j_desc[0]),
                    "AG3": ag_desc[0], "Y3": int(y_desc[0]),
                    "long_pct": (int(r[2]) / c_tot_r3) if c_tot_r3 > 0 else 0.5,
                    "short_pct": (int(r[3]) / c_tot_r3) if c_tot_r3 > 0 else 0.5,
                    "AB3": int(ab_desc[0]), "AE3": int(ae_desc[0]),
                    "AH3": ah_desc[0],
                    "dir_pct": ((ag_desc[0] / af_desc[0]) * 100.0) if af_desc[0] != 0 else 0.0,
                    "O3": o_v, "P3": p_v, "S3": s_v, "T3": t_v,
                    "U3": u_v, "V3": v_v, "AO3": ao_v, "AP3": ap_v, "AI3": ai_v,
                }

            # Center-align every data cell across columns A..AP on instrument tabs
            align_center = Alignment(horizontal="center", vertical="center")
            for col_i in range(1, 43):
                ws.cell(row=rn, column=col_i).alignment = align_center

            # Soft Highlighter Yellow (#FEF08A) + Black Text ONLY on Data Cells in C, D, J, AG
            for y_col in inst_yellow_cols:
                yc = ws.cell(row=rn, column=y_col)
                yc.fill = fill_yellow_data
                yc.font = font_black_bold if y_col == 10 else font_black
                yc.border = border_cell

        ws.freeze_panes = "B3"

    # 2. Populate Main dashboard with live cross-sheet formulas grouped by category
    cat_order = ["DOLLAR", "METALS", "ENERGY", "FOREX", "CRYPTO", "INDICES", "RATES", "AGRICULTURE"]
    cat_labels = {
        "DOLLAR": "DOLLAR INDEX (ICE)",
        "METALS": "METALS (COMEX / NYMEX)",
        "ENERGY": "ENERGY (NYMEX)",
        "FOREX": "FOREX FUTURES (CME)",
        "CRYPTO": "CRYPTO FUTURES (CME — BTC · ETH · SOL)",
        "INDICES": "EQUITY INDICES (CME / CBOT)",
        "RATES": "INTEREST RATES & TREASURIES (CBOT)",
        "AGRICULTURE": "AGRICULTURE & SOFTS (CBOT / CME / ICE)",
    }

    by_cat: Dict[str, List[Dict[str, Any]]] = {c: [] for c in cat_order}
    for item in latest_payload.get("instruments", []):
        by_cat.setdefault(item["category"], []).append(item)

    def _style_signal_cell(cell: Any, sig: str) -> None:
        if sig == "Top":
            cell.fill = fill_top
            cell.font = font_neg
        elif sig == "Near Top":
            cell.fill = fill_ntop
            cell.font = font_warn
        elif sig == "Bottom":
            cell.fill = fill_bot
            cell.font = font_pos
        elif sig == "Near Bottom":
            cell.fill = fill_nbot
            cell.font = font_info
        else:
            cell.font = font_reg

    r_idx = 6
    for cat in cat_order:
        grp = by_cat.get(cat, [])
        if not grp:
            continue
        ws_main.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=total_main_cols)
        cat_c = ws_main.cell(row=r_idx, column=1, value=cat_labels.get(cat, cat))
        cat_c.font = font_cat
        cat_c.fill = fill_cat
        cat_c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_main.row_dimensions[r_idx].height = 20
        r_idx += 1

        for z_i, item in enumerate(grp):
            sh = item["sheet"][:31]
            has_rows = item.get("weeks", 0) > 0
            ref = lambda cell: _xl_sheet_ref(sh, cell)

            def _sig_formula(cell_ref: str, fallback_lbl: str) -> str:
                rref = ref(cell_ref)
                return (
                    f'=IF({rref}>=0.9999,"Top",'
                    f'IF(AND({rref}>0.9,{rref}<0.9999),"Near Top",'
                    f'IF(AND({rref}<0.1,{rref}>0.0001),"Near Bottom",'
                    f'IF({rref}<=0.0001,"Bottom","{fallback_lbl}"))))'
                )

            short_lbl = item["short"]
            row_defs = [
                (item["name"], "@", "left"),                                                          # 1  A (Left)
                (f"={ref('A3')}" if has_rows else "-", "dd-mmm-yyyy", "center"),                      # 2  B
                (f"={ref('C3')}" if has_rows else 0, "#,##0", "center"),                              # 3  C (Yellow)
                (f"={ref('D3')}" if has_rows else 0, "#,##0", "center"),                              # 4  D (Yellow)
                (f"={ref('J3')}" if has_rows else 0, "+#,##0;-#,##0;0", "center"),                    # 5  E (Yellow)
                (f"={ref('AG3')}" if has_rows else 0, "+#,##0;-#,##0;0", "center"),                   # 6  F (Yellow)
                (f"={ref('Y3')}" if has_rows else 0, "+#,##0;-#,##0;0", "center"),                    # 7  G
                (f"=IFERROR({ref('C3')}/({ref('C3')}+{ref('D3')}),0.5)" if has_rows else 0.5, "0.0%", "center"),  # 8  H
                (f"=IFERROR({ref('D3')}/({ref('C3')}+{ref('D3')}),0.5)" if has_rows else 0.5, "0.0%", "center"),  # 9  I
                (f"={ref('AB3')}" if has_rows else 0, "+#,##0;-#,##0;0", "center"),                   # 10 J
                (f"={ref('AE3')}" if has_rows else 0, "+#,##0;-#,##0;0", "center"),                   # 11 K
                (f"={ref('AH3')}" if has_rows else "-", "@", "center"),                               # 12 L
                (f"=IFERROR(({ref('AG3')}/{ref('AF3')})*100,0)" if has_rows else 0, "0.0", "center"), # 13 M
                (_sig_formula("O3", short_lbl) if has_rows else "-", "@", "center"),                 # 14 N
                (_sig_formula("P3", short_lbl) if has_rows else "-", "@", "center"),                 # 15 O
                (_sig_formula("S3", short_lbl) if has_rows else "-", "@", "center"),                 # 16 P
                (_sig_formula("T3", short_lbl) if has_rows else "-", "@", "center"),                 # 17 Q
                (_sig_formula("U3", short_lbl) if has_rows else "-", "@", "center"),                 # 18 R
                (_sig_formula("V3", short_lbl) if has_rows else "-", "@", "center"),                 # 19 S
                (_sig_formula("AO3", short_lbl) if has_rows else "-", "@", "center"),                # 20 T
                (_sig_formula("AP3", short_lbl) if has_rows else "-", "@", "center"),                # 21 U
                (_sig_formula("AI3", short_lbl) if has_rows else "-", "@", "center"),                # 22 V
            ]

            for ci, (val, num_fmt, align_h) in enumerate(row_defs, start=1):
                cell = ws_main.cell(row=r_idx, column=ci, value=val)
                cell.border = border_cell
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal=align_h, vertical="center")
                if z_i % 2 == 1:
                    cell.fill = fill_zebra
                if ci == 1:
                    cell.font = font_bold
                elif ci in (3, 4, 5, 6):
                    # Soft Highlighter Yellow (#FEF08A) + crisp Black text on the 4 core data columns
                    cell.fill = fill_yellow_data
                    cell.font = font_black_bold if ci == 5 else font_black
                elif ci in (7, 10, 11) and has_rows:
                    key_map = {7: "net_nc_change", 10: "net_comm_change", 11: "net_small_change"}
                    nv = int(item.get(key_map[ci]) or 0)
                    if nv > 0:
                        cell.font = font_pos
                        if ci == 7:
                            cell.fill = fill_pos
                    elif nv < 0:
                        cell.font = font_neg
                        if ci == 7:
                            cell.fill = fill_neg
                    else:
                        cell.font = font_reg
                elif ci == 14:
                    _style_signal_cell(cell, item.get("cot_rsi_52w_sig", "Neutral"))
                elif ci == 15:
                    _style_signal_cell(cell, item.get("cot_rsi_26w_sig", "Neutral"))
                elif ci == 16:
                    _style_signal_cell(cell, item.get("cot_index_nc_sig", "Neutral"))
                elif ci == 17:
                    _style_signal_cell(cell, item.get("cot_index_comm_sig", "Neutral"))
                elif ci == 18:
                    _style_signal_cell(cell, item.get("wilco_3y_nc_sig", "Neutral"))
                elif ci == 19:
                    _style_signal_cell(cell, item.get("wilco_3y_comm_sig", "Neutral"))
                elif ci == 20:
                    _style_signal_cell(cell, item.get("wilco_5y_nc_sig", "Neutral"))
                elif ci == 21:
                    _style_signal_cell(cell, _signal_zone(item.get("wilco_5y_comm")))
                elif ci == 22:
                    _style_signal_cell(cell, item.get("nc_chg_rsi_52w_sig", "Neutral"))
                else:
                    cell.font = font_reg

            if has_rows and item["id"] in row3_cache_by_id:
                r3 = row3_cache_by_id[item["id"]]
                mc = cached_by_sheet["Main"]
                if r3.get("date_serial") is not None:
                    mc[f"B{r_idx}"] = r3["date_serial"]
                mc[f"C{r_idx}"] = r3["C3"]
                mc[f"D{r_idx}"] = r3["D3"]
                mc[f"E{r_idx}"] = r3["J3"]
                mc[f"F{r_idx}"] = r3["AG3"]
                mc[f"G{r_idx}"] = r3["Y3"]
                mc[f"H{r_idx}"] = r3["long_pct"]
                mc[f"I{r_idx}"] = r3["short_pct"]
                mc[f"J{r_idx}"] = r3["AB3"]
                mc[f"K{r_idx}"] = r3["AE3"]
                mc[f"L{r_idx}"] = r3["AH3"]
                mc[f"M{r_idx}"] = r3["dir_pct"]
                mc[f"N{r_idx}"] = _sig_label_from_frac(r3["O3"], short_lbl)
                mc[f"O{r_idx}"] = _sig_label_from_frac(r3["P3"], short_lbl)
                mc[f"P{r_idx}"] = _sig_label_from_frac(r3["S3"], short_lbl)
                mc[f"Q{r_idx}"] = _sig_label_from_frac(r3["T3"], short_lbl)
                mc[f"R{r_idx}"] = _sig_label_from_frac(r3["U3"], short_lbl)
                mc[f"S{r_idx}"] = _sig_label_from_frac(r3["V3"], short_lbl)
                mc[f"T{r_idx}"] = _sig_label_from_frac(r3["AO3"], short_lbl)
                mc[f"U{r_idx}"] = _sig_label_from_frac(r3["AP3"], short_lbl)
                mc[f"V{r_idx}"] = _sig_label_from_frac(r3["AI3"], short_lbl)

            ws_main.row_dimensions[r_idx].height = 19
            r_idx += 1

    ws_main.freeze_panes = "C6"

    buf = io.BytesIO()
    wb.save(buf)
    return _inject_cached_formula_values_xlsx(buf.getvalue(), cached_by_sheet)


def append_step_summary(status_payload: Dict[str, Any], latest_payload: Dict[str, Any]) -> None:
    gh_sum = (os.environ.get("GITHUB_STEP_SUMMARY") or "").strip()
    if not gh_sum:
        return
    try:
        with open(gh_sum, "a", encoding="utf-8") as f:
            f.write(f"### CFTC COT Report Sync (`{status_payload['status'].upper()}`)\n\n")
            f.write(f"- **Updated UTC:** `{status_payload['updated_at']}`\n")
            f.write(f"- **Mode:** `{status_payload['mode']}` | **Report Date:** `{status_payload['report_date'] or '-'}`\n")
            f.write(f"- **Instruments Updated:** `{status_payload['instruments_updated']}/{len(INSTRUMENTS)}` | **Excel Rebuilt:** `{status_payload['excel_uploaded']}`\n\n")
            f.write("| Instrument | Cat | Report Date | Net N-Comm | Net Chg | Long % | Short % | COT RSI 52W | Wilco 3Y |\n")
            f.write("|---|---|---|---:|---:|---:|---:|---:|---:|\n")
            for c in latest_payload.get("instruments", []):
                r52 = f"{c['cot_rsi_52w']:.1f}%" if c.get("cot_rsi_52w") is not None else "-"
                w3 = f"{c['wilco_3y_nc']:.1f}%" if c.get("wilco_3y_nc") is not None else "-"
                f.write(
                    f"| **{c['name']}** | {c['category']} | {_fmt_dd_mmm_yyyy(c['date'])} | "
                    f"{c['net_nc']:+,} | {c['net_nc_change']:+,} | {c['nc_long_pct']:.1f}% | {c['nc_short_pct']:.1f}% | "
                    f"{r52} | {w3} |\n"
                )
    except Exception:
        pass


def main() -> int:
    parser = argparse.ArgumentParser(description="Automated CFTC Legacy Futures-Only COT Sync -> R2")
    parser.add_argument("--api", default=os.environ.get("BARREPLAY_API_URL", "https://api.barreplay.online"))
    parser.add_argument("--secret", default=os.environ.get("SYNC_SECRET", ""))
    parser.add_argument("--mode", default=os.environ.get("COT_MODE", "weekly"), choices=["weekly", "backfill"])
    parser.add_argument("--years-back", type=int, default=int(os.environ.get("COT_YEARS_BACK") or "6"))
    parser.add_argument("--start-year", type=int, default=int(os.environ.get("COT_START_YEAR") or "0"))
    parser.add_argument("--local-file", default="", help="Optional local CFTC annual.xls / annual.txt / deacot.zip file")
    parser.add_argument("--skip-excel", action="store_true", default=(os.environ.get("COT_SKIP_EXCEL") == "1"))
    parser.add_argument("--force-excel", action="store_true", default=(os.environ.get("COT_FORCE_EXCEL") == "1"))
    parser.add_argument("--dry-run", action="store_true", help="Fetch & compute without uploading to Worker")
    parser.add_argument("--out-local", default="", help="Optional local output folder for JSON & COT_Report_Master.xlsx")
    args = parser.parse_args()

    api_base = args.api.strip().rstrip("/")
    sync_secret = args.secret.strip()
    if not args.dry_run and not sync_secret:
        print("ERROR: SYNC_SECRET is required unless --dry-run is set.", file=sys.stderr)
        return 1

    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    print(f"[BarReplay COT Sync] mode={args.mode}, instruments={len(INSTRUMENTS)}, api={api_base}")

    # 1. Load existing histories from R2 via Worker in parallel (merge-safe)
    histories: Dict[str, List[List[Any]]] = {meta["id"]: [] for meta in INSTRUMENTS}
    if not args.dry_run:
        def _dl_one(inst_id: str) -> Tuple[str, List[List[Any]]]:
            existing = worker_download_json(api_base, sync_secret, inst_id)
            return inst_id, (list(existing.get("rows", [])) if isinstance(existing, dict) else [])

        with ThreadPoolExecutor(max_workers=8) as pool:
            futs = [pool.submit(_dl_one, m["id"]) for m in INSTRUMENTS]
            for fut in as_completed(futs):
                iid, rows_loaded = fut.result()
                histories[iid] = rows_loaded
        print(f"[COT Sync] Loaded R2 baseline: {sum(len(v) for v in histories.values()):,} release rows across {len(INSTRUMENTS)} instruments")

    # 2. Fetch CFTC updates (auto-upgrade to backfill if R2 baseline is empty!)
    effective_mode = args.mode
    if effective_mode == "weekly" and not args.local_file and sum(len(v) for v in histories.values()) < 500:
        print("[COT Sync] R2 COT baseline is empty/sparse -> auto-running multi-year backfill for full 5Y Wilco & 52W COT RSI history!")
        effective_mode = "backfill"

    cftc_updates, fetch_stats = fetch_cftc_updates(
        mode=effective_mode,
        years_back=args.years_back,
        start_year=args.start_year,
        local_file=args.local_file,
    )

    # 3. Merge histories
    modified_ids: List[str] = []
    for meta in INSTRUMENTS:
        iid = meta["id"]
        inc = cftc_updates.get(iid)
        if not inc:
            continue
        merged_rows, chg_cnt = merge_cot_history(histories[iid], inc)
        if chg_cnt > 0:
            histories[iid] = merged_rows
            modified_ids.append(iid)

    latest_payload, series_by_id = build_latest_cot_summary(histories, now_iso, f"cftc_legacy_{effective_mode}")

    # 4. Build self-contained COT_Report_Master.xlsx (auto-rebuilds when rows change OR template version bumps)
    xlsx_bytes: Optional[bytes] = None
    prev_tpl_ver = 0
    if not args.dry_run:
        prev_status = worker_download_status(api_base, sync_secret)
        if isinstance(prev_status, dict):
            prev_tpl_ver = int(prev_status.get("excel_template_version") or 0)
    if not args.skip_excel:
        need_excel = bool(modified_ids) or bool(args.force_excel) or bool(args.out_local)
        if not need_excel and not args.dry_run and prev_tpl_ver < EXCEL_TEMPLATE_VERSION:
            print(f"[COT Sync] Excel template upgraded (v{prev_tpl_ver} -> v{EXCEL_TEMPLATE_VERSION}); rebuilding COT_Report_Master.xlsx.")
            need_excel = True
        if need_excel:
            xlsx_bytes = build_cot_master_excel_bytes(latest_payload, histories)
        else:
            print("[COT Sync] No rows changed and Excel template up-to-date; skipping COT_Report_Master.xlsx rebuild.")

    # 5. Optional local dump
    if args.out_local:
        out_p = Path(args.out_local)
        (out_p / "history").mkdir(parents=True, exist_ok=True)
        for meta in INSTRUMENTS:
            iid = meta["id"]
            hist_payload = {
                "version": 1,
                "id": iid,
                "name": meta["name"],
                "short": meta["short"],
                "category": meta["category"],
                "cftc_code": meta["cftc_code"],
                "exchange": meta["exchange"],
                "chart_symbol": meta["chart_symbol"],
                "updated_at": now_iso,
                "columns": RAW_COLUMNS,
                "rows": histories[iid],
                "series_columns": ["date", "oi", "net_nc", "net_comm", "net_small", "net_nc_chg", "cot_rsi_52w", "cot_index_nc", "wilco_3y_nc"],
                "series": series_by_id.get(iid, []),
            }
            (out_p / "history" / f"{iid}.json").write_text(
                json.dumps(hist_payload, separators=(",", ":"), ensure_ascii=False),
                encoding="utf-8",
            )
        (out_p / "latest.json").write_text(
            json.dumps(latest_payload, separators=(",", ":"), ensure_ascii=False),
            encoding="utf-8",
        )
        if xlsx_bytes:
            (out_p / "COT_Report_Master.xlsx").write_bytes(xlsx_bytes)
        print(f"[COT Sync] Wrote local export -> {out_p.resolve()}")

    # 6. Upload to Cloudflare R2 via Worker /api/cot/upload (parallel history uploads)
    excel_uploaded = False
    if not args.dry_run:
        def _ul_one(inst_id: str) -> None:
            meta = INSTRUMENT_BY_ID[inst_id]
            hist_payload = {
                "version": 1,
                "id": inst_id,
                "name": meta["name"],
                "short": meta["short"],
                "category": meta["category"],
                "cftc_code": meta["cftc_code"],
                "exchange": meta["exchange"],
                "chart_symbol": meta["chart_symbol"],
                "updated_at": now_iso,
                "columns": RAW_COLUMNS,
                "rows": histories[inst_id],
                "series_columns": ["date", "oi", "net_nc", "net_comm", "net_small", "net_nc_chg", "cot_rsi_52w", "cot_index_nc", "wilco_3y_nc"],
                "series": series_by_id.get(inst_id, []),
            }
            raw_hist = json.dumps(hist_payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
            worker_upload_bytes(api_base, sync_secret, f"cot/history/{inst_id}.json", raw_hist, "application/json")

        if modified_ids:
            with ThreadPoolExecutor(max_workers=6) as pool:
                futs = [pool.submit(_ul_one, iid) for iid in modified_ids]
                for fut in as_completed(futs):
                    fut.result()

        raw_latest = json.dumps(latest_payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
        worker_upload_bytes(api_base, sync_secret, "cot/latest.json", raw_latest, "application/json")

        if xlsx_bytes:
            worker_upload_bytes(
                api_base,
                sync_secret,
                "cot/COT_Report_Master.xlsx",
                xlsx_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            excel_uploaded = True

    ok = fetch_stats.get("rows_parsed", 0) > 0
    overall_status = "ok" if ok else "failed"
    status_payload = {
        "status": overall_status,
        "mode": effective_mode,
        "updated_at": now_iso,
        "report_date": latest_payload.get("report_date", ""),
        "instruments_total": len(INSTRUMENTS),
        "instruments_updated": len(modified_ids),
        "modified_ids": modified_ids,
        "excel_uploaded": excel_uploaded,
        "excel_template_version": EXCEL_TEMPLATE_VERSION if excel_uploaded else prev_tpl_ver,
        "cftc": fetch_stats,
    }

    if not args.dry_run:
        raw_status = json.dumps(status_payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
        worker_upload_bytes(api_base, sync_secret, "cot/sync_status.json", raw_status, "application/json")

    append_step_summary(status_payload, latest_payload)

    print(
        f"[BarReplay COT Sync] DONE -> status={overall_status.upper()}, "
        f"instruments_updated={len(modified_ids)}/{len(INSTRUMENTS)}, "
        f"report_date={latest_payload.get('report_date') or '-'}, excel={excel_uploaded}"
    )
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
