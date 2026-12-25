#!/usr/bin/env python3
"""
BarReplay V3.3.1 — Hardened Monthly Binary (.bin.gz) + Multi-Year 1h Context -> Cloudflare R2 Sync
Updates in V3.3.1:
- True day-level skip resilience: if one or more days in a month fail (timeout, 503, corrupt .bi5, or
  unexpected worker exception), ONLY those failed day(s) are skipped while all remaining days of the month
  continue fetching, merge onto existing R2 bars (preserving prior bars for skipped days), and upload to R2
  whenever ANY bars are added OR modified (including OHLCV / volume-only refreshes during backfills)
- Machine-readable failure summary lines ([FAILED_MONTH] / [RETRY_MONTHS]) with full failed-day lists
  (no 6-day truncation) and automatic GitHub Actions Step Summary reporting, while returning exit code 1
  when any day/month fails so partial months remain visibly flagged for targeted retry
Updates in V3.3.0:
- Automatic 1-month pre-lookback 1m chunk (SYNC_PRE_M1_MONTHS, default 1) before each symbol's earliest
  synced year (e.g. syncing 2026 automatically ensures 2025-12 1m exists so January sessions always have
  full 1m/5m/15m intraday context; zero overhead on daily scheduled runs and fast-skipped once cached)
- Smart auto-repair range when SYNC_MODE=repair and SYNC_YEARS is blank: repairs from each symbol's
  earliest stored R2 month to current month (never backfills unrelated earlier months of a pre-lookback year)
Updates in V3.2.0:
- Per-month targeting via SYNC_MONTHS (e.g. "2021-12", "2021-12,2024-07", "XAUUSD:2021-12", "XAUUSD:2021-10..2021-12")
- Automatic /dukascopy proxy fallback (via BARREPLAY_API_URL) when direct Dukascopy hits Azure 503/timeouts
Fixes from V3.0:
- Global rate-limited thread pool (default 3 workers @ 3.0 req/s) + thread-local HTTP sessions
- Adaptive exponential backoff + jitter + Retry-After honoring on 429/500/502/503/504/403 & timeouts
- Strict distinction between true closed days (404/204/empty) and failed/corrupt chunks (LZMAError, HTML, timeouts)
- Weekday-aware completeness check replaces the premature `ex_bars >= 500` fast-skip
- Hole-aware incremental & dedicated `repair` mode fetch exact missing weekdays inside existing months
- Fail-safe `api_download_bytes()` retries and raises on transient Worker errors (never wipes healthy R2 chunks)
- Never overwrites an R2 month with fewer bars during unresolved errors; returns exit code 1 when failed_count > 0
- Volume-independent NY-weekend & consecutive-flat-bar stripper (24/7 Crypto exempt)
- Median-based Dukascopy scale validation & optional Binance backfill (exact parity Crypto only by default)
"""

import calendar
import concurrent.futures
import datetime
import email.utils
import gzip
import json
import lzma
import math
import os
import random
import re
import statistics
import struct
import sys
import threading
import time
import urllib.parse
from typing import Dict, List, Optional, Set, Tuple

import requests

API_BASE = (os.environ.get("BARREPLAY_API_URL") or "https://barreplay.online").strip().rstrip("/")
SYNC_SECRET = (os.environ.get("SYNC_SECRET") or "").strip()
INPUT_SYMBOLS = (os.environ.get("SYNC_SYMBOLS") or "").strip()
INPUT_YEARS = (os.environ.get("SYNC_YEARS") or "").strip()
INPUT_MONTHS = (os.environ.get("SYNC_MONTHS") or "").strip()
SYNC_MODE = (os.environ.get("SYNC_MODE") or "incremental").strip().lower()
SYNC_SOURCE = (os.environ.get("SYNC_SOURCE") or "github_actions").strip()

MAX_WORKERS = max(1, min(8, int(os.environ.get("SYNC_WORKERS") or "3")))
REQUESTS_PER_SEC = max(0.5, min(8.0, float(os.environ.get("SYNC_RPS") or "3.0")))
MAX_RETRIES = max(2, min(10, int(os.environ.get("SYNC_RETRIES") or "6")))
PRE_M1_MONTHS = max(0, min(3, int(os.environ.get("SYNC_PRE_M1_MONTHS") or "1")))
ALLOW_BINANCE_FX_FALLBACK = (os.environ.get("SYNC_ALLOW_BINANCE_FX_FALLBACK") or "").strip() == "1"
USE_PROXY_FALLBACK = (os.environ.get("SYNC_DUKA_PROXY_FALLBACK") or "1").strip() != "0"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

DEFAULT_SYMBOLS = [
    "XAUUSD", "XAGUSD", "EURUSD", "GBPUSD", "AUDUSD", "NZDUSD",
    "USDCAD", "USDCHF", "USDJPY", "EURJPY", "GBPJPY",
    "US30", "US100", "US500", "BTCUSD", "ETHUSD",
]

# Symbol configuration: (duka_sym, duka_scale, digits, is_247, binance_sym, min_sane_px, max_sane_px)
SYMBOL_SPECS: Dict[str, Tuple[str, float, int, bool, Optional[str], float, float]] = {
    # Metals & Commodities
    "XAUUSD": ("XAUUSD", 1000.0, 2, False, "PAXGUSDT", 500.0, 25000.0),
    "XAGUSD": ("XAGUSD", 1000.0, 3, False, None, 5.0, 500.0),
    "USOIL": ("LIGHTCMDUSD", 1000.0, 2, False, None, 10.0, 500.0),
    "BRENT": ("BRENTCMDUSD", 1000.0, 2, False, None, 10.0, 500.0),
    "NATGAS": ("GASCMDUSD", 1000.0, 3, False, None, 0.5, 50.0),
    "COPPER": ("COPPERCMDUSD", 1000.0, 4, False, None, 1.0, 30.0),
    # Global Indices
    "US30": ("USA30IDXUSD", 1000.0, 1, False, None, 5000.0, 200000.0),
    "US100": ("USATECHIDXUSD", 1000.0, 1, False, None, 2000.0, 150000.0),
    "US500": ("USA500IDXUSD", 1000.0, 1, False, None, 1000.0, 50000.0),
    "US2000": ("US2000IDXUSD", 1000.0, 1, False, None, 500.0, 20000.0),
    "DE40": ("DEUIDXEUR", 1000.0, 1, False, None, 5000.0, 100000.0),
    "UK100": ("GBRIDXGBP", 1000.0, 1, False, None, 3000.0, 50000.0),
    "FR40": ("FRAIDXEUR", 1000.0, 1, False, None, 2000.0, 30000.0),
    "EU50": ("EUSIDXEUR", 1000.0, 1, False, None, 1500.0, 25000.0),
    "ES35": ("ESPIDXEUR", 1000.0, 1, False, None, 3000.0, 40000.0),
    "NL25": ("NLDIDXEUR", 1000.0, 1, False, None, 200.0, 5000.0),
    "CH20": ("CHEIDXCHF", 1000.0, 1, False, None, 4000.0, 40000.0),
    "JP225": ("JPNIDXJPY", 1000.0, 1, False, None, 10000.0, 200000.0),
    "HK50": ("HKGIDXHKD", 1000.0, 1, False, None, 8000.0, 80000.0),
    "AU200": ("AUSIDXAUD", 1000.0, 1, False, None, 3000.0, 30000.0),
    "DXY": ("DOLLARIDXUSD", 1000.0, 3, False, None, 50.0, 200.0),
    # Crypto 24/7
    "BTCUSD": ("BTCUSD", 10.0, 1, True, "BTCUSDT", 1000.0, 1000000.0),
    "ETHUSD": ("ETHUSD", 10.0, 2, True, "ETHUSDT", 50.0, 100000.0),
    "SOLUSD": ("SOLUSD", 100.0, 2, True, "SOLUSDT", 1.0, 10000.0),
    "XRPUSD": ("XRPUSD", 10000.0, 4, True, "XRPUSDT", 0.05, 100.0),
    "BNBUSD": ("BNBUSD", 100.0, 2, True, "BNBUSDT", 10.0, 20000.0),
    "ADAUSD": ("ADAUSD", 10000.0, 4, True, "ADAUSDT", 0.02, 50.0),
    "LTCUSD": ("LTCUSD", 1000.0, 2, True, "LTCUSDT", 5.0, 5000.0),
    "BCHUSD": ("BCHUSD", 1000.0, 2, True, "BCHUSDT", 20.0, 20000.0),
    "LINKUSD": ("LNKUSD", 1000.0, 3, True, "LINKUSDT", 0.5, 1000.0),
    "XLMUSD": ("XLMUSD", 10000.0, 4, True, "XLMUSDT", 0.01, 50.0),
    # Forex Majors & Crosses
    "EURUSD": ("EURUSD", 100000.0, 5, False, "EURUSDT", 0.5, 2.5),
    "GBPUSD": ("GBPUSD", 100000.0, 5, False, "GBPUSDT", 0.7, 2.5),
    "AUDUSD": ("AUDUSD", 100000.0, 5, False, "AUDUSDT", 0.3, 1.8),
    "NZDUSD": ("NZDUSD", 100000.0, 5, False, None, 0.3, 1.5),
    "USDCAD": ("USDCAD", 100000.0, 5, False, None, 0.7, 2.2),
    "USDCHF": ("USDCHF", 100000.0, 5, False, None, 0.5, 2.0),
    "USDJPY": ("USDJPY", 1000.0, 3, False, None, 50.0, 300.0),
    "EURGBP": ("EURGBP", 100000.0, 5, False, None, 0.5, 1.5),
    "EURJPY": ("EURJPY", 1000.0, 3, False, None, 70.0, 300.0),
    "EURCHF": ("EURCHF", 100000.0, 5, False, None, 0.7, 2.0),
    "EURAUD": ("EURAUD", 100000.0, 5, False, None, 1.0, 2.5),
    "EURNZD": ("EURNZD", 100000.0, 5, False, None, 1.0, 3.0),
    "EURCAD": ("EURCAD", 100000.0, 5, False, None, 1.0, 2.5),
    "GBPJPY": ("GBPJPY", 1000.0, 3, False, None, 90.0, 350.0),
    "GBPCHF": ("GBPCHF", 100000.0, 5, False, None, 0.8, 2.5),
    "GBPAUD": ("GBPAUD", 100000.0, 5, False, None, 1.1, 3.0),
    "GBPNZD": ("GBPNZD", 100000.0, 5, False, None, 1.2, 3.5),
    "GBPCAD": ("GBPCAD", 100000.0, 5, False, None, 1.1, 2.8),
    "AUDJPY": ("AUDJPY", 1000.0, 3, False, None, 40.0, 200.0),
    "AUDCAD": ("AUDCAD", 100000.0, 5, False, None, 0.5, 1.8),
    "AUDCHF": ("AUDCHF", 100000.0, 5, False, None, 0.3, 1.5),
    "AUDNZD": ("AUDNZD", 100000.0, 5, False, None, 0.8, 1.5),
    "NZDJPY": ("NZDJPY", 1000.0, 3, False, None, 40.0, 200.0),
    "NZDCAD": ("NZDCAD", 100000.0, 5, False, None, 0.5, 1.5),
    "NZDCHF": ("NZDCHF", 100000.0, 5, False, None, 0.3, 1.3),
    "CADJPY": ("CADJPY", 1000.0, 3, False, None, 50.0, 200.0),
    "CADCHF": ("CADCHF", 100000.0, 5, False, None, 0.4, 1.5),
    "CHFJPY": ("CHFJPY", 1000.0, 3, False, None, 70.0, 300.0),
    # US Equities / ETFs
    "AAPL": ("AAPLUSUSD", 1000.0, 2, False, None, 20.0, 2000.0),
    "NVDA": ("NVDAUSUSD", 1000.0, 2, False, None, 5.0, 3000.0),
    "TSLA": ("TSLAUSUSD", 1000.0, 2, False, None, 10.0, 3000.0),
    "MSFT": ("MSFTUSUSD", 1000.0, 2, False, None, 20.0, 2000.0),
    "AMZN": ("AMZNUSUSD", 1000.0, 2, False, None, 20.0, 2000.0),
    "META": ("METAUSUSD", 1000.0, 2, False, None, 20.0, 3000.0),
    "GOOGL": ("GOOGLUSUSD", 1000.0, 2, False, None, 20.0, 2000.0),
    "SPY": ("SPYUSUSD", 1000.0, 2, False, None, 100.0, 2000.0),
    "QQQ": ("QQQUSUSD", 1000.0, 2, False, None, 100.0, 2000.0),
}

US_EQUITIES = {"AAPL", "NVDA", "TSLA", "MSFT", "AMZN", "META", "GOOGL", "SPY", "QQQ"}
FULL_SESSION_INDICES_CMD = {"US30", "US100", "US500", "US2000", "USOIL", "BRENT", "NATGAS", "COPPER", "DXY"}
REGIONAL_INDICES = {"DE40", "UK100", "FR40", "EU50", "ES35", "NL25", "CH20", "JP225", "HK50", "AU200"}

BINANCE_HOSTS = [
    "https://data-api.binance.vision",
    "https://api.binance.com",
]

BarMap = Dict[int, Tuple[float, float, float, float, int]]
BarRow = Tuple[int, float, float, float, float, int]


# --- Global Thread-Safe Rate Limiter & Thread-Local HTTP Sessions ---
class RateLimiter:
    """Paces outbound Dukascopy HTTP requests across all worker threads with shared cooldown on 429/503."""

    def __init__(self, rps: float) -> None:
        self._lock = threading.Lock()
        self._min_interval = 1.0 / max(0.25, rps)
        self._next_allowed = 0.0
        self._cooldown_until = 0.0
        self.total_requests = 0
        self.retry_count = 0

    def wait(self) -> None:
        while True:
            with self._lock:
                now = time.monotonic()
                target = max(self._next_allowed, self._cooldown_until)
                if now >= target:
                    self._next_allowed = now + self._min_interval
                    self.total_requests += 1
                    return
                delay = target - now
            time.sleep(min(delay, 2.0))

    def penalize(self, seconds: float) -> None:
        with self._lock:
            now = time.monotonic()
            self.retry_count += 1
            self._cooldown_until = max(self._cooldown_until, now + max(0.5, min(60.0, seconds)))


_THREAD_LOCAL = threading.local()


def get_thread_session() -> requests.Session:
    sess = getattr(_THREAD_LOCAL, "http", None)
    if sess is None:
        sess = requests.Session()
        sess.headers.update({"User-Agent": USER_AGENT, "Accept": "*/*"})
        adapter = requests.adapters.HTTPAdapter(pool_connections=8, pool_maxsize=8)
        sess.mount("https://", adapter)
        sess.mount("http://", adapter)
        _THREAD_LOCAL.http = sess
    return sess


def make_api_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT, "Accept": "*/*"})
    adapter = requests.adapters.HTTPAdapter(pool_connections=8, pool_maxsize=8)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    return s


def parse_retry_after(header_val: Optional[str]) -> Optional[float]:
    if not header_val:
        return None
    raw = header_val.strip()
    try:
        secs = float(raw)
        return max(1.0, min(60.0, secs))
    except ValueError:
        pass
    try:
        dt = email.utils.parsedate_to_datetime(raw)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=datetime.timezone.utc)
        delta = (dt - datetime.datetime.now(datetime.timezone.utc)).total_seconds()
        return max(1.0, min(60.0, delta))
    except Exception:
        return None


def get_symbol_spec(symbol: str) -> Tuple[str, float, int, bool, Optional[str], float, float]:
    sym = re.sub(r"[^A-Z0-9]", "", symbol.upper())
    if sym in SYMBOL_SPECS:
        return SYMBOL_SPECS[sym]
    if len(sym) == 6 and sym.endswith("JPY"):
        return (sym, 1000.0, 3, False, None, 20.0, 400.0)
    if len(sym) == 6 and sym.isalpha():
        return (sym, 100000.0, 5, False, None, 0.05, 100.0)
    if sym.endswith("USD") and len(sym) >= 5:
        base = sym[:-3]
        return (sym, 100.0, 4, True, f"{base}USDT", 0.00001, 1000000.0)
    return (sym, 1000.0, 2, False, None, 0.0001, 1000000.0)


FIAT_CCY = {
    "USD", "EUR", "GBP", "JPY", "AUD", "NZD", "CAD", "CHF",
    "SEK", "NOK", "DKK", "PLN", "HUF", "CZK", "ZAR", "MXN",
    "TRY", "SGD", "HKD", "CNH", "ILS", "RON", "BRL", "INR",
}


def get_duka_vol_multiplier(symbol: str) -> float:
    """Dukascopy .bi5 volume is float32 in millions of base units.
    Scale 6-letter Fiat FX pairs x1,000 (thousands/micro-lots) and Metals/Indices/Commodities/Stocks/Crypto
    x1,000,000 (base units/ounces) so fractional 1m volumes (e.g. XAUUSD 0.0004..0.25) preserve full resolution."""
    sym = re.sub(r"[^A-Z0-9]", "", (symbol or "").upper())
    if len(sym) == 6 and sym[:3] in FIAT_CCY and sym[3:] in FIAT_CCY:
        return 1000.0
    return 1_000_000.0


# --- Calendar, Holiday & NY-DST Helpers (Zero External Dependencies) ---
def nth_sunday_utc(year: int, month: int, nth: int, hour_utc: int) -> int:
    first_dow_sun0 = (datetime.date(year, month, 1).weekday() + 1) % 7
    day = 1 + ((7 - first_dow_sun0) % 7) + (nth - 1) * 7
    return int(datetime.datetime(year, month, day, hour_utc, 0, 0, tzinfo=datetime.timezone.utc).timestamp())


def get_ny_offset_sec(utc_sec: int) -> int:
    dt = datetime.datetime.fromtimestamp(utc_sec, tz=datetime.timezone.utc)
    y = dt.year
    dst_start = nth_sunday_utc(y, 3, 2, 7)  # 2nd Sunday in March, 07:00 UTC
    dst_end = nth_sunday_utc(y, 11, 1, 6)   # 1st Sunday in November, 06:00 UTC
    return -4 * 3600 if dst_start <= utc_sec < dst_end else -5 * 3600


def is_ny_weekend_closed(utc_sec: int, include_sun_open_hour: bool = False) -> bool:
    off = get_ny_offset_sec(utc_sec)
    ny_dt = datetime.datetime.fromtimestamp(utc_sec + off, tz=datetime.timezone.utc)
    dow = (ny_dt.weekday() + 1) % 7  # 0=Sun .. 6=Sat
    if dow == 6:
        return True
    if dow == 5 and ny_dt.hour >= 17:
        return True
    if dow == 0 and ny_dt.hour < (18 if include_sun_open_hour else 17):
        return True
    return False


def compute_easter_sunday(year: int) -> datetime.date:
    # Anonymous Gregorian algorithm
    a = year % 19
    b = year // 100
    c = year % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month = (h + l - 7 * m + 114) // 31
    day = ((h + l - 7 * m + 114) % 31) + 1
    return datetime.date(year, month, day)


def is_major_global_holiday(d: datetime.date) -> bool:
    if (d.month, d.day) in ((1, 1), (12, 25)):
        return True
    good_friday = compute_easter_sunday(d.year) - datetime.timedelta(days=2)
    return d == good_friday


def get_present_utc_dates(bars: BarMap) -> Set[datetime.date]:
    days: Set[datetime.date] = set()
    for ts in bars.keys():
        days.add(datetime.datetime.fromtimestamp(ts, tz=datetime.timezone.utc).date())
    return days


def expected_min_bars_for_month(
    symbol: str,
    yr: int,
    mo: int,
    up_to_date: datetime.date,
    is_247: bool,
) -> int:
    start = datetime.date(yr, mo, 1)
    if up_to_date < start:
        return 0
    total_days = (up_to_date - start).days + 1
    if is_247:
        return max(100, total_days * 1100)

    trading_weekdays = 0
    cur = start
    while cur <= up_to_date:
        if cur.weekday() < 5 and not is_major_global_holiday(cur):
            trading_weekdays += 1
        cur += datetime.timedelta(days=1)

    if trading_weekdays <= 1:
        return 100

    sym = symbol.upper()
    if sym in US_EQUITIES:
        return max(1, trading_weekdays - 2) * 300
    if sym in REGIONAL_INDICES:
        return max(1, trading_weekdays - 2) * 420
    if sym in FULL_SESSION_INDICES_CMD:
        return max(1, trading_weekdays - 1) * 1000
    # Forex majors/crosses & Metals (XAUUSD, XAGUSD): ~1,360-1,440 1m bars/full weekday
    return trading_weekdays * 1280


def parse_years_input(raw: str, now_utc: datetime.datetime) -> List[int]:
    txt = (raw or "").strip()
    if not txt:
        yrs = [now_utc.year]
        if now_utc.month == 1 and now_utc.day <= 3:
            yrs.insert(0, now_utc.year - 1)
        return yrs

    out = set()
    for part in re.split(r"[\s,;]+", txt):
        if not part:
            continue
        m_rng = re.match(r"^(\d{4})-(\d{4})$", part)
        if m_rng:
            y1, y2 = int(m_rng.group(1)), int(m_rng.group(2))
            for y in range(min(y1, y2), max(y1, y2) + 1):
                if 2003 <= y <= now_utc.year:
                    out.add(y)
        elif re.match(r"^\d{4}$", part):
            y = int(part)
            if 2003 <= y <= now_utc.year:
                out.add(y)
    return sorted(out) if out else [now_utc.year]


def _parse_ym_token(tok: str) -> Optional[int]:
    m = re.match(r"^(\d{4})[-/_]?(\d{1,2})$", tok.strip())
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    if 2003 <= y <= 2099 and 1 <= mo <= 12:
        return y * 100 + mo
    return None


def _expand_ym_range(ym1: int, ym2: int) -> List[int]:
    if ym1 > ym2:
        ym1, ym2 = ym2, ym1
    out: List[int] = []
    y, mo = ym1 // 100, ym1 % 100
    end_y, end_m = ym2 // 100, ym2 % 100
    while (y, mo) <= (end_y, end_m) and len(out) < 360:
        out.append(y * 100 + mo)
        mo += 1
        if mo > 12:
            mo = 1
            y += 1
    return out


def parse_months_input(
    raw: str,
    cur_ym: int,
) -> Tuple[Set[Tuple[Optional[str], int]], List[str]]:
    """
    Parses SYNC_MONTHS tokens such as:
    - "2021-12" or "202112" (all target symbols)
    - "2021-10..2021-12" (month range for all target symbols)
    - "XAUUSD:2021-12" or "XAUUSD:2021-10..2021-12" (pair-specific)
    Returns (target_set, explicit_symbols_in_order).
    """
    txt = (raw or "").strip()
    targets: Set[Tuple[Optional[str], int]] = set()
    explicit_syms: List[str] = []
    if not txt:
        return targets, explicit_syms

    for part in re.split(r"[\s,;]+", txt):
        if not part:
            continue
        sym_prefix: Optional[str] = None
        spec = part.strip()
        if ":" in spec:
            left, right = spec.split(":", 1)
            clean_sym = re.sub(r"[^A-Z0-9]", "", left.upper())
            if len(clean_sym) >= 3:
                sym_prefix = clean_sym
                if clean_sym not in explicit_syms:
                    explicit_syms.append(clean_sym)
            spec = right.strip()

        if ".." in spec:
            a_str, b_str = spec.split("..", 1)
            ym1 = _parse_ym_token(a_str)
            ym2 = _parse_ym_token(b_str)
            if ym1 and ym2:
                for ym_v in _expand_ym_range(ym1, ym2):
                    if ym_v <= cur_ym:
                        targets.add((sym_prefix, ym_v))
        else:
            ym_v = _parse_ym_token(spec)
            if ym_v and ym_v <= cur_ym:
                targets.add((sym_prefix, ym_v))

    return targets, explicit_syms


# --- BRB1 Gzipped Binary Codec (Matches auth.js unpackBrb1Bars Exactly) ---
# Header (16 bytes LE): <4sBBHII = ("BRB1", version=1, digits, flags[0=M1,1=H1], scale, count)
# Record (24 bytes LE): <6I = (time_utc, open*scale, high*scale, low*scale, close*scale, volume)
def compute_brb1_scale(bars: BarMap, digits: int) -> Tuple[int, int]:
    dig = max(0, min(8, int(digits)))
    max_px = 0.0
    for _o, h, _l, _c, _v in bars.values():
        if h > max_px:
            max_px = h
    while dig > 0 and max_px * (10 ** dig) > 4_000_000_000:
        dig -= 1
    return dig, 10 ** dig


def count_bar_diffs(existing_bars: BarMap, merged_bars: BarMap, digits: int) -> Tuple[int, int]:
    """
    Returns (added_bars, modified_bars) comparing exact BRB1-quantized OHLCV tuples so
    volume-only updates or price fixes are detected accurately without float-rounding noise.
    """
    if not merged_bars:
        return 0, 0
    if not existing_bars:
        return len(merged_bars), 0

    _dig, scale = compute_brb1_scale(merged_bars, digits)
    added = 0
    modified = 0
    for ts, (o2, h2, l2, c2, v2) in merged_bars.items():
        prev = existing_bars.get(ts)
        if prev is None:
            added += 1
            continue
        o1, h1, l1, c1, v1 = prev
        if (
            min(0xFFFFFFFF, max(0, int(v1))) != min(0xFFFFFFFF, max(0, int(v2)))
            or max(0, int(round(o1 * scale))) != max(0, int(round(o2 * scale)))
            or max(0, int(round(h1 * scale))) != max(0, int(round(h2 * scale)))
            or max(0, int(round(l1 * scale))) != max(0, int(round(l2 * scale)))
            or max(0, int(round(c1 * scale))) != max(0, int(round(c2 * scale)))
        ):
            modified += 1
    return added, modified


def pack_brb1_gz(bars: BarMap, digits: int, is_h1: bool = False) -> Tuple[bytes, int, int, int]:
    sorted_ts = sorted(bars.keys())
    if not sorted_ts:
        return b"", 0, 0, 0

    dig, scale = compute_brb1_scale(bars, digits)
    flags = 1 if is_h1 else 0

    buf = bytearray(16 + len(sorted_ts) * 24)
    struct.pack_into("<4sBBHII", buf, 0, b"BRB1", 1, dig, flags, scale, len(sorted_ts))
    off = 16
    for ts in sorted_ts:
        o, h, l, c, v = bars[ts]
        struct.pack_into(
            "<6I",
            buf,
            off,
            int(ts) & 0xFFFFFFFF,
            max(0, int(round(o * scale))) & 0xFFFFFFFF,
            max(0, int(round(h * scale))) & 0xFFFFFFFF,
            max(0, int(round(l * scale))) & 0xFFFFFFFF,
            max(0, int(round(c * scale))) & 0xFFFFFFFF,
            min(0xFFFFFFFF, max(0, int(v))),
        )
        off += 24

    gz_bytes = gzip.compress(bytes(buf), compresslevel=6)
    return gz_bytes, len(sorted_ts), sorted_ts[0], sorted_ts[-1]


def _is_flat_ohlc(o: float, h: float, l: float, c: float) -> bool:
    return abs(h - l) <= 1e-12 and abs(o - c) <= 1e-12


def strip_flat_closed_bars(bars: BarMap, is_h1: bool = False, is_247: bool = False) -> BarMap:
    """Strips weekend/holiday/rollover flat bars volume-independently while keeping 24/7 Crypto & single active dojis."""
    if not bars or is_247:
        return dict(bars) if bars else {}

    sorted_ts = sorted(bars.keys())
    n = len(sorted_ts)
    out: BarMap = {}
    i = 0

    while i < n:
        ts = sorted_ts[i]
        o, h, l, c, v = bars[ts]
        if not _is_flat_ohlc(o, h, l, c):
            out[ts] = (o, h, l, c, v)
            i += 1
            continue

        # Measure full consecutive flat streak at the same price (or zero-volume)
        j = i + 1
        all_zero_vol = (v == 0)
        has_weekend_bar = is_ny_weekend_closed(ts, include_sun_open_hour=is_h1)
        while j < n:
            ts2 = sorted_ts[j]
            o2, h2, l2, c2, v2 = bars[ts2]
            if _is_flat_ohlc(o2, h2, l2, c2) and (abs(c2 - c) <= 1e-12 or v2 == 0):
                if v2 != 0:
                    all_zero_vol = False
                if not has_weekend_bar and is_ny_weekend_closed(ts2, include_sun_open_hour=is_h1):
                    has_weekend_bar = True
                j += 1
            else:
                break

        run_len = j - i
        prev_gap = (ts - sorted_ts[i - 1]) if i > 0 else 0
        next_gap = (sorted_ts[j] - sorted_ts[j - 1]) if j < n else 0

        if has_weekend_bar:
            i = j
            continue

        if is_h1 and (all_zero_vol or run_len >= 2):
            i = j
            continue

        if (
            (all_zero_vol and (run_len >= 2 or prev_gap >= 1800 or next_gap >= 1800))
            or run_len >= 5
            or (run_len >= 2 and (prev_gap >= 1800 or next_gap >= 1800))
        ):
            i = j
            continue

        for k in range(i, j):
            tk = sorted_ts[k]
            out[tk] = bars[tk]
        i = j

    return out


def unpack_brb1_gz(raw_bytes: bytes, is_247: bool = False) -> BarMap:
    if not raw_bytes:
        return {}
    if len(raw_bytes) >= 2 and raw_bytes[0] == 0x1F and raw_bytes[1] == 0x8B:
        raw_bytes = gzip.decompress(raw_bytes)
    if len(raw_bytes) < 16 or raw_bytes[:4] != b"BRB1":
        raise ValueError("Invalid BRB1 binary payload header")
    _magic, _ver, dig, flags, scale, count = struct.unpack_from("<4sBBHII", raw_bytes, 0)
    if not scale:
        scale = 10 ** (dig or 2)
    inv = 1.0 / float(scale)
    avail = (len(raw_bytes) - 16) // 24
    n = min(count, avail)
    out: BarMap = {}
    off = 16
    for _ in range(n):
        ts, oi, hi, li, ci, vi = struct.unpack_from("<6I", raw_bytes, off)
        out[ts] = (oi * inv, hi * inv, li * inv, ci * inv, vi)
        off += 24
    return strip_flat_closed_bars(out, is_h1=bool(flags & 1), is_247=is_247)


def aggregate_m1_to_h1(m1_bars: BarMap) -> BarMap:
    h1: BarMap = {}
    for ts in sorted(m1_bars.keys()):
        o, h, l, c, v = m1_bars[ts]
        b = (ts // 3600) * 3600
        if b not in h1:
            h1[b] = (o, h, l, c, v)
        else:
            po, ph, pl, _pc, pv = h1[b]
            h1[b] = (po, max(ph, h), min(pl, l), c, pv + v)
    return h1


# --- Dukascopy .bi5 Fetchers (Strict Error Classification + Pacing + Backoff) ---
def _unpack_duka_bi5(
    raw_lzma: bytes,
    base_ts: int,
    scale: float,
    min_px: float,
    max_px: float,
    vol_mult: float = 1000.0,
) -> List[BarRow]:
    # Raises ValueError / lzma.LZMAError on corrupt or truncated payloads so caller retries!
    raw = lzma.decompress(raw_lzma)
    if not raw:
        return []
    if len(raw) < 24 or (len(raw) % 24) != 0:
        raise ValueError(f"Unexpected decompressed .bi5 byte length: {len(raw)}")
    count = len(raw) // 24

    # Validate scale against median of up to first 15 positive open prices
    sample_opens: List[int] = []
    for i in range(min(count, 15)):
        o_i = struct.unpack_from(">I", raw, i * 24 + 4)[0]
        if o_i > 0:
            sample_opens.append(o_i)

    adj_scale = scale
    if sample_opens:
        med_open = statistics.median(sample_opens)
        if not (min_px <= (med_open / adj_scale) <= max_px):
            for cand in (100000.0, 10000.0, 1000.0, 100.0, 10.0, 1.0):
                if min_px <= (med_open / cand) <= max_px:
                    adj_scale = cand
                    break

    rows: List[BarRow] = []
    for i in range(count):
        dt_sec, o_i, c_i, l_i, h_i, vol_f = struct.unpack_from(">5If", raw, i * 24)
        if o_i <= 0 or c_i <= 0 or l_i <= 0 or h_i <= 0:
            continue
        if not math.isfinite(vol_f) or vol_f <= 0.0:
            continue
        o = o_i / adj_scale
        c = c_i / adj_scale
        l = l_i / adj_scale
        h = h_i / adj_scale
        vol_int = min(0xFFFFFFFF, max(1, int(round(vol_f * vol_mult))))
        rows.append((base_ts + dt_sec, o, max(o, h, l, c), min(o, h, l, c), c, vol_int))
    return rows


def _fetch_dukascopy_bi5_url(
    url: str,
    base_ts: int,
    scale: float,
    min_px: float,
    max_px: float,
    limiter: RateLimiter,
    label: str,
    allow_empty_200_retry: bool = True,
    max_attempts: Optional[int] = None,
    log_failure: bool = True,
    vol_mult: float = 1000.0,
) -> Tuple[List[BarRow], bool, str]:
    """
    Returns (rows, ok, err_reason).
    ok=True, rows=[] means genuinely closed/unpublished (404/204/verified empty).
    ok=False means transient/corrupt failure after all retries.
    """
    last_err = "unknown error"
    http = get_thread_session()
    attempts = max(1, max_attempts if max_attempts is not None else MAX_RETRIES)

    for attempt in range(attempts):
        limiter.wait()
        try:
            resp = http.get(url, timeout=25)
            status = resp.status_code

            if status in (404, 204):
                return [], True, ""

            if status in (429, 500, 502, 503, 504, 403, 520, 522, 524, 525):
                ra = parse_retry_after(resp.headers.get("Retry-After"))
                backoff = ra if ra is not None else min(45.0, (2.0 ** attempt) * 1.5 + random.uniform(0.3, 1.4))
                last_err = f"HTTP {status}"
                limiter.penalize(backoff)
                if attempt + 1 < attempts:
                    time.sleep(backoff)
                continue

            if not resp.ok:
                last_err = f"HTTP {status}"
                backoff = min(30.0, (1.8 ** attempt) * 1.2 + random.uniform(0.2, 0.9))
                if attempt + 1 < attempts:
                    time.sleep(backoff)
                continue

            ctype = (resp.headers.get("Content-Type") or "").lower()
            content = resp.content

            if "text/html" in ctype or "application/json" in ctype:
                last_err = f"unexpected Content-Type {ctype}"
                backoff = min(40.0, (2.0 ** attempt) * 1.5 + random.uniform(0.3, 1.2))
                limiter.penalize(backoff)
                if attempt + 1 < attempts:
                    time.sleep(backoff)
                continue

            if len(content) == 0:
                if allow_empty_200_retry and attempt == 0:
                    time.sleep(0.8 + random.uniform(0.1, 0.4))
                    continue
                return [], True, ""

            if len(content) < 13:
                last_err = f"truncated payload ({len(content)} bytes)"
                backoff = min(25.0, (1.8 ** attempt) * 1.2 + random.uniform(0.2, 0.8))
                if attempt + 1 < attempts:
                    time.sleep(backoff)
                continue

            rows = _unpack_duka_bi5(content, base_ts, scale, min_px, max_px, vol_mult=vol_mult)
            return rows, True, ""

        except (lzma.LZMAError, ValueError) as exc:
            last_err = f"decode error: {exc}"
            backoff = min(30.0, (1.8 ** attempt) * 1.2 + random.uniform(0.3, 1.0))
            limiter.penalize(min(backoff, 5.0))
            if attempt + 1 < attempts:
                time.sleep(backoff)
        except requests.RequestException as exc:
            last_err = f"network error: {exc.__class__.__name__}"
            backoff = min(35.0, (2.0 ** attempt) * 1.3 + random.uniform(0.3, 1.2))
            limiter.penalize(min(backoff, 6.0))
            if attempt + 1 < attempts:
                time.sleep(backoff)
        except Exception as exc:
            last_err = f"{exc.__class__.__name__}: {exc}"
            backoff = min(25.0, (1.8 ** attempt) * 1.2 + random.uniform(0.2, 0.8))
            if attempt + 1 < attempts:
                time.sleep(backoff)

    if log_failure:
        print(f"  [duka-fail] {label}: {last_err} (after {attempts} attempts)", file=sys.stderr)
    return [], False, last_err


def fetch_dukascopy_day(
    duka_sym: str,
    day_date: datetime.date,
    scale: float,
    min_px: float,
    max_px: float,
    limiter: RateLimiter,
    vol_mult: float = 1000.0,
) -> Tuple[List[BarRow], bool, str]:
    mm = f"{day_date.month - 1:02d}"
    dd = f"{day_date.day:02d}"
    direct_url = f"https://datafeed.dukascopy.com/datafeed/{duka_sym}/{day_date.year}/{mm}/{dd}/BID_candles_min_1.bi5"
    base_ts = int(datetime.datetime(day_date.year, day_date.month, day_date.day, tzinfo=datetime.timezone.utc).timestamp())
    label = f"{duka_sym} {day_date.isoformat()}"
    rows, ok, err = _fetch_dukascopy_bi5_url(
        direct_url, base_ts, scale, min_px, max_px, limiter, label=label, log_failure=not USE_PROXY_FALLBACK, vol_mult=vol_mult
    )
    if ok or not USE_PROXY_FALLBACK or not API_BASE:
        return rows, ok, err

    proxy_url = (
        f"{API_BASE}/dukascopy?symbol={urllib.parse.quote(duka_sym)}"
        f"&granularity=m1&year={day_date.year}&month={day_date.month - 1}&day={day_date.day}"
    )
    p_rows, p_ok, p_err = _fetch_dukascopy_bi5_url(
        proxy_url, base_ts, scale, min_px, max_px, limiter, label=f"{label} [proxy]", max_attempts=2, log_failure=False, vol_mult=vol_mult
    )
    if p_ok:
        print(f"  [proxy-ok] {label}: recovered via {API_BASE}/dukascopy ({len(p_rows)} bars)")
        return p_rows, True, ""
    print(f"  [duka-fail] {label}: direct={err}; proxy={p_err}", file=sys.stderr)
    return [], False, f"{err} (proxy: {p_err})"


def fetch_dukascopy_h1_month(
    duka_sym: str,
    year: int,
    month: int,
    scale: float,
    min_px: float,
    max_px: float,
    limiter: RateLimiter,
    vol_mult: float = 1000.0,
) -> Tuple[List[BarRow], bool, str]:
    mm = f"{month - 1:02d}"
    direct_url = f"https://datafeed.dukascopy.com/datafeed/{duka_sym}/{year}/{mm}/BID_candles_hour_1.bi5"
    base_ts = int(datetime.datetime(year, month, 1, tzinfo=datetime.timezone.utc).timestamp())
    label = f"{duka_sym} {year}-{month:02d} (H1)"
    rows, ok, err = _fetch_dukascopy_bi5_url(
        direct_url, base_ts, scale, min_px, max_px, limiter, label=label, log_failure=not USE_PROXY_FALLBACK, vol_mult=vol_mult
    )
    if ok or not USE_PROXY_FALLBACK or not API_BASE:
        return rows, ok, err

    proxy_url = (
        f"{API_BASE}/dukascopy?symbol={urllib.parse.quote(duka_sym)}"
        f"&granularity=h1&year={year}&month={month - 1}"
    )
    p_rows, p_ok, p_err = _fetch_dukascopy_bi5_url(
        proxy_url, base_ts, scale, min_px, max_px, limiter, label=f"{label} [proxy]", max_attempts=2, log_failure=False, vol_mult=vol_mult
    )
    if p_ok:
        print(f"  [proxy-ok] {label}: recovered via {API_BASE}/dukascopy ({len(p_rows)} bars)")
        return p_rows, True, ""
    print(f"  [duka-fail] {label}: direct={err}; proxy={p_err}", file=sys.stderr)
    return [], False, f"{err} (proxy: {p_err})"


def fetch_dukascopy_m1_days(
    symbol: str,
    days_list: List[datetime.date],
    limiter: RateLimiter,
) -> Tuple[BarMap, List[Tuple[datetime.date, str]]]:
    """Fetches each day independently; any single-day failure is isolated so all remaining days still complete."""
    duka_sym, scale, _digits, is_247, _bin_sym, min_px, max_px = get_symbol_spec(symbol)
    vol_mult = get_duka_vol_multiplier(symbol)
    target_days = sorted({d for d in days_list if is_247 or d.weekday() != 5})
    out: BarMap = {}
    failed: List[Tuple[datetime.date, str]] = []
    if not target_days:
        return out, failed

    with concurrent.futures.ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        fut_map = {
            pool.submit(fetch_dukascopy_day, duka_sym, d, scale, min_px, max_px, limiter, vol_mult): d
            for d in target_days
        }
        for fut in concurrent.futures.as_completed(fut_map):
            day = fut_map[fut]
            try:
                rows, ok, err = fut.result()
            except Exception as exc:
                err_msg = f"unexpected worker error: {exc.__class__.__name__}: {exc}"
                print(f"  [duka-fail] {duka_sym} {day.isoformat()}: {err_msg}", file=sys.stderr)
                failed.append((day, err_msg))
                continue
            if not ok:
                failed.append((day, err))
            else:
                for ts, o, h, l, c, v in rows:
                    out[ts] = (o, h, l, c, v)

    failed.sort(key=lambda x: x[0])
    return out, failed


def fetch_dukascopy_h1_months(
    symbol: str,
    months_list: List[Tuple[int, int]],
    limiter: RateLimiter,
) -> Tuple[BarMap, List[Tuple[Tuple[int, int], str]]]:
    duka_sym, scale, _digits, _is_247, _bin_sym, min_px, max_px = get_symbol_spec(symbol)
    vol_mult = get_duka_vol_multiplier(symbol)
    uniq = sorted(set(months_list))
    out: BarMap = {}
    failed: List[Tuple[Tuple[int, int], str]] = []
    if not uniq:
        return out, failed

    with concurrent.futures.ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        fut_map = {
            pool.submit(fetch_dukascopy_h1_month, duka_sym, y, m, scale, min_px, max_px, limiter, vol_mult): (y, m)
            for (y, m) in uniq
        }
        for fut in concurrent.futures.as_completed(fut_map):
            ym_t = fut_map[fut]
            try:
                rows, ok, err = fut.result()
            except Exception as exc:
                err_msg = f"unexpected worker error: {exc.__class__.__name__}: {exc}"
                print(f"  [duka-fail] {duka_sym} {ym_t[0]}-{ym_t[1]:02d} (H1): {err_msg}", file=sys.stderr)
                failed.append((ym_t, err_msg))
                continue
            if not ok:
                failed.append((ym_t, err))
            else:
                for ts, o, h, l, c, v in rows:
                    out[ts] = (o, h, l, c, v)

    failed.sort(key=lambda x: x[0])
    return out, failed


# --- Binance Spot 1m/1h Fallback ---
def fetch_binance_range(
    http: requests.Session,
    binance_sym: str,
    interval: str,
    start_ts: int,
    end_ts: int,
) -> BarMap:
    out: BarMap = {}
    step_ms = 3_600_000 if interval == "1h" else 60_000
    cursor_ms = max(0, start_ts * 1000)
    end_ms = end_ts * 1000
    max_pages = 80 if interval == "1m" else 20

    for _ in range(max_pages):
        if cursor_ms >= end_ms:
            break
        chunk = None
        for host in BINANCE_HOSTS:
            url = (
                f"{host}/api/v3/klines?symbol={urllib.parse.quote(binance_sym)}"
                f"&interval={interval}&startTime={cursor_ms}&endTime={end_ms}&limit=1000"
            )
            try:
                resp = http.get(url, timeout=20)
                if resp.ok:
                    data = resp.json()
                    if isinstance(data, list):
                        chunk = data
                        break
            except Exception:
                continue
        if not chunk:
            break
        last_ms = cursor_ms
        for row in chunk:
            ts = int(row[0]) // 1000
            o, h, l, c = float(row[1]), float(row[2]), float(row[3]), float(row[4])
            v = max(0, int(round(float(row[5]))))
            out[ts] = (o, max(o, h, l, c), min(o, h, l, c), c, v)
            last_ms = int(row[0])
        if len(chunk) < 1000 or last_ms <= cursor_ms:
            break
        cursor_ms = last_ms + step_ms
        time.sleep(0.05)
    return out


# --- BarReplay Worker Sync API Helpers (With Retries — Never Silently Returns b"" on Errors) ---
def api_get_config(http: requests.Session) -> dict:
    last_exc: Optional[Exception] = None
    for attempt in range(4):
        try:
            resp = http.get(f"{API_BASE}/api/sync/config", headers={"X-Sync-Secret": SYNC_SECRET}, timeout=30)
            if resp.status_code in (429, 500, 502, 503, 504):
                last_exc = RuntimeError(f"/api/sync/config HTTP {resp.status_code}")
                time.sleep(1.5 * (attempt + 1))
                continue
            resp.raise_for_status()
            data = resp.json()
            if not data.get("ok"):
                raise RuntimeError(data.get("error") or "Failed to load /api/sync/config")
            return data
        except Exception as exc:
            last_exc = exc
            if attempt < 3:
                time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"Could not fetch /api/sync/config: {last_exc}")


def api_download_bytes(http: requests.Session, dataset_id: str) -> bytes:
    """Returns b'' strictly on 404; raises on transient Worker/network errors so healthy R2 chunks are never wiped."""
    url = f"{API_BASE}/api/sync/csv/{urllib.parse.quote(dataset_id, safe='')}"
    last_err = "unknown error"
    for attempt in range(4):
        try:
            resp = http.get(url, headers={"X-Sync-Secret": SYNC_SECRET}, timeout=90)
            if resp.status_code == 404:
                return b""
            if resp.status_code in (429, 500, 502, 503, 504):
                last_err = f"HTTP {resp.status_code}"
                time.sleep(1.5 * (attempt + 1) + random.uniform(0.1, 0.5))
                continue
            resp.raise_for_status()
            return resp.content
        except Exception as exc:
            last_err = str(exc)
            if attempt < 3:
                time.sleep(1.5 * (attempt + 1) + random.uniform(0.1, 0.5))
    raise RuntimeError(f"Failed downloading existing R2 chunk {dataset_id}: {last_err}")


def api_upload_binary(
    http: requests.Session,
    symbol: str,
    year_key: int,
    filename: str,
    gz_bytes: bytes,
    bar_count: int,
    start_sec: int,
    end_sec: int,
) -> dict:
    last_exc: Optional[Exception] = None
    for attempt in range(4):
        try:
            resp = http.post(
                f"{API_BASE}/api/sync/upload",
                headers={
                    "X-Sync-Secret": SYNC_SECRET,
                    "Content-Type": "application/octet-stream",
                    "X-Csv-Symbol": symbol,
                    "X-Csv-Year": str(year_key),
                    "X-Csv-Name": urllib.parse.quote(filename),
                    "X-Csv-Bars": str(bar_count),
                    "X-Csv-Start": str(start_sec),
                    "X-Csv-End": str(end_sec),
                    "X-Csv-Format": "bin-gz",
                },
                data=gz_bytes,
                timeout=120,
            )
            if resp.status_code in (429, 500, 502, 503, 504):
                last_exc = RuntimeError(f"HTTP {resp.status_code}")
                time.sleep(1.5 * (attempt + 1) + random.uniform(0.2, 0.6))
                continue
            resp.raise_for_status()
            data = resp.json()
            if not data.get("ok"):
                raise RuntimeError(data.get("error") or f"Upload failed for {filename}")
            return data
        except Exception as exc:
            last_exc = exc
            if attempt < 3:
                time.sleep(1.5 * (attempt + 1) + random.uniform(0.2, 0.6))
    raise RuntimeError(f"Upload failed for {filename}: {last_exc}")


def api_prune_legacy(http: requests.Session, symbol: str, year: int) -> int:
    try:
        resp = http.post(
            f"{API_BASE}/api/sync/prune-legacy",
            headers={"X-Sync-Secret": SYNC_SECRET, "Content-Type": "application/json"},
            data=json.dumps({"symbol": symbol, "year": year}),
            timeout=20,
        )
        if resp.ok:
            return int((resp.json() or {}).get("deleted") or 0)
    except Exception:
        pass
    return 0


def api_report_status(http: requests.Session, report: dict) -> None:
    try:
        http.post(
            f"{API_BASE}/api/sync/report",
            headers={"X-Sync-Secret": SYNC_SECRET, "Content-Type": "application/json"},
            data=json.dumps(report),
            timeout=20,
        )
    except Exception as exc:
        print(f"[warn] Could not report sync status: {exc}")


def prev_months(year: int, month: int, count: int) -> List[Tuple[int, int]]:
    out: List[Tuple[int, int]] = []
    y, m = year, month
    for _ in range(count):
        m -= 1
        if m < 1:
            m = 12
            y -= 1
        if y >= 2003:
            out.append((y, m))
    return list(reversed(out))


def iter_days(start_date: datetime.date, end_date: datetime.date) -> List[datetime.date]:
    days: List[datetime.date] = []
    cur = start_date
    while cur <= end_date:
        days.append(cur)
        cur += datetime.timedelta(days=1)
    return days


def find_missing_h1_months(
    h1_bars: BarMap,
    start_ym: Tuple[int, int],
    end_ym: Tuple[int, int],
) -> List[Tuple[int, int]]:
    present_months: Dict[Tuple[int, int], int] = {}
    for ts in h1_bars.keys():
        dt = datetime.datetime.fromtimestamp(ts, tz=datetime.timezone.utc)
        key = (dt.year, dt.month)
        present_months[key] = present_months.get(key, 0) + 1

    missing: List[Tuple[int, int]] = []
    y, m = start_ym
    while (y, m) <= end_ym:
        # Normal full 1h month has ~480-744 bars; flag anything severely under-populated (< 250 bars)
        if present_months.get((y, m), 0) < 250:
            missing.append((y, m))
        m += 1
        if m > 12:
            m = 1
            y += 1
    return missing


def build_symbol_month_plan(
    sym: str,
    mode: str,
    years: List[int],
    has_explicit_years: bool,
    has_month_filter: bool,
    target_months: Set[Tuple[Optional[str], int]],
    existing_bin: Dict[Tuple[str, int], dict],
    today_utc: datetime.date,
    pre_m1_count: int,
) -> Tuple[List[Tuple[int, int]], int]:
    """
    Builds the ordered list of (year, month) chunks to sync for `sym`, plus the anchor earliest year for H1 context.
    - When `has_month_filter` is True (e.g. daily cron or explicit SYNC_MONTHS): strictly honors those months.
    - When `mode == "repair"` with blank SYNC_YEARS & blank SYNC_MONTHS: repairs continuously from the symbol's
      earliest stored R2 month up to today_utc (plus 1 pre-lookback month if earliest stored month is Jan).
    - Otherwise (incremental/backfill/explicit years): syncs all months of `years` AND automatically prepends
      `pre_m1_count` prior month(s) before `min(years)-01` (e.g. 2025-12 for a 2026 sync) so lower timeframes
      always have >= 14 days of intraday lookback right from Jan 1.
    """
    cur_ym_tuple = (today_utc.year, today_utc.month)
    cur_ym = today_utc.year * 100 + today_utc.month

    if has_month_filter:
        selected = sorted(
            (ym_v // 100, ym_v % 100)
            for (s, ym_v) in target_months
            if (s is None or s == sym) and 200301 <= ym_v <= cur_ym
        )
        anchor_year = min((y for y, _m in selected), default=min(years))
        return selected, anchor_year

    if mode == "repair" and not has_explicit_years:
        stored_yms = sorted(
            ym_k
            for (s_k, ym_k) in existing_bin.keys()
            if s_k == sym and 200301 <= ym_k <= cur_ym
        )
        if stored_yms:
            earliest_ym = stored_yms[0]
            ey, em = earliest_ym // 100, earliest_ym % 100
            plan_set: Set[Tuple[int, int]] = set()
            # If the pair currently starts in January without a prior December pre-lookback chunk, include it too
            if pre_m1_count > 0 and em == 1:
                for py, pm in prev_months(ey, 1, pre_m1_count):
                    plan_set.add((py, pm))
            for ym_v in _expand_ym_range(earliest_ym, cur_ym):
                plan_set.add((ym_v // 100, ym_v % 100))
            return sorted(plan_set), ey

    plan_set = set()
    anchor_year = min(years)
    if pre_m1_count > 0:
        for py, pm in prev_months(anchor_year, 1, pre_m1_count):
            if (py, pm) <= cur_ym_tuple:
                plan_set.add((py, pm))

    for yr in years:
        max_mo = today_utc.month if yr == today_utc.year else 12
        for mo in range(1, max_mo + 1):
            plan_set.add((yr, mo))

    return sorted(plan_set), anchor_year


def append_github_step_summary(
    status: str,
    summary: str,
    failed_month_records: List[Tuple[str, List[str], bool]],
) -> None:
    gh_sum = (os.environ.get("GITHUB_STEP_SUMMARY") or "").strip()
    if not gh_sum:
        return
    try:
        with open(gh_sum, "a", encoding="utf-8") as f:
            f.write(f"#### R2 Sync Result (`{status.upper()}`)\n\n")
            f.write(f"{summary}\n\n")
            if failed_month_records:
                retry_tokens = [tok for tok, _days, _saved in failed_month_records]
                f.write("**Months with skipped/failed days (remaining valid days saved to R2 when updated):**\n\n")
                for tok, f_days, saved in failed_month_records:
                    days_txt = ", ".join(f_days) if f_days else "month-level error"
                    save_txt = "valid days uploaded" if saved else "no upload needed"
                    f.write(f"- `{tok}` ({save_txt}) — skipped day(s): `{days_txt}`\n")
                f.write(f"\nRetry `months` input:\n```\n{','.join(retry_tokens)}\n```\n\n")
    except Exception:
        pass


def main() -> int:
    if not SYNC_SECRET:
        print("ERROR: SYNC_SECRET environment variable is missing.", file=sys.stderr)
        return 1

    if SYNC_MODE not in ("incremental", "backfill", "repair"):
        print(f"[warn] Unknown SYNC_MODE '{SYNC_MODE}', defaulting to 'incremental'", file=sys.stderr)
        mode = "incremental"
    else:
        mode = SYNC_MODE

    t_start = time.monotonic()
    now_utc = datetime.datetime.now(datetime.timezone.utc)
    today_utc = now_utc.date()
    cur_ym = today_utc.year * 100 + today_utc.month
    api_http = make_api_session()
    limiter = RateLimiter(REQUESTS_PER_SEC)

    print(
        f"[BarReplay v3.3.1 R2 Binary Sync] Starting mode={mode}, workers={MAX_WORKERS}, "
        f"rps={REQUESTS_PER_SEC}, retries={MAX_RETRIES}, pre_m1_months={PRE_M1_MONTHS}, "
        f"proxy_fallback={USE_PROXY_FALLBACK} against {API_BASE} at {now_utc.isoformat()}"
    )
    cfg = api_get_config(api_http)

    target_months, month_explicit_syms = parse_months_input(INPUT_MONTHS, cur_ym)
    has_month_filter = bool(target_months)
    has_unscoped_month = any(s is None for (s, _ym) in target_months)

    if INPUT_SYMBOLS:
        symbols = [
            re.sub(r"[^A-Z0-9]", "", s.strip().upper())
            for s in re.split(r"[\s,;]+", INPUT_SYMBOLS)
            if len(re.sub(r"[^A-Z0-9]", "", s.strip().upper())) >= 3
        ]
    elif has_month_filter and month_explicit_syms and not has_unscoped_month:
        symbols = month_explicit_syms
    else:
        symbols = cfg.get("symbols") or DEFAULT_SYMBOLS

    # Also ensure any explicit PAIR:YYYY-MM symbols are included if INPUT_SYMBOLS was set alongside them
    if has_month_filter and month_explicit_syms:
        for ms in month_explicit_syms:
            if ms not in symbols:
                symbols.append(ms)

    # Index existing R2 datasets: binary chunks (YYYYMM & year=0 H1) + legacy yearly CSVs
    existing_bin: Dict[Tuple[str, int], dict] = {}
    existing_legacy_csv: Dict[Tuple[str, int], dict] = {}
    for ds in cfg.get("datasets") or []:
        sym_k = str(ds.get("symbol") or "").upper()
        yr_k = int(ds.get("year") or 0)
        ds_id = str(ds.get("id") or "")
        ds_fmt = str(ds.get("format") or "")
        is_bin = ds_fmt == "bin" or ds_id.startswith("bin_") or str(ds.get("name") or "").endswith(".bin.gz")
        if not sym_k:
            continue
        if is_bin:
            existing_bin[(sym_k, yr_k)] = ds
        elif 2000 <= yr_k <= 2099:
            existing_legacy_csv[(sym_k, yr_k)] = ds

    has_explicit_years = bool(INPUT_YEARS)
    if INPUT_YEARS:
        years = parse_years_input(INPUT_YEARS, now_utc)
        if has_month_filter:
            # Ensure every targeted month's year is included even if omitted from INPUT_YEARS
            years = sorted(set(years) | {ym_v // 100 for (_s, ym_v) in target_months})
    elif has_month_filter:
        years = sorted({ym_v // 100 for (_s, ym_v) in target_months})
    elif mode == "repair":
        # Auto-discover all years currently stored in R2 for the selected symbols
        sym_set = set(symbols)
        found_years = {
            ym_k // 100
            for (s_k, ym_k) in existing_bin.keys()
            if s_k in sym_set and 200301 <= ym_k <= cur_ym
        }
        years = sorted(found_years) if found_years else [now_utc.year]
    else:
        years = parse_years_input("", now_utc)

    print(f"Target symbols ({len(symbols)}): {', '.join(symbols)}")
    print(f"Target year(s): {years}")
    if has_month_filter:
        pretty_m = sorted(
            f"{(s + ':') if s else ''}{ym_v // 100}-{ym_v % 100:02d}"
            for (s, ym_v) in target_months
        )
        print(f"Target month(s) filter ({len(pretty_m)}): {', '.join(pretty_m)}")
    elif PRE_M1_MONTHS > 0:
        print(f"Auto pre-lookback 1m buffer: +{PRE_M1_MONTHS} prior month(s) before earliest year")

    updated_count = 0
    skipped_count = 0
    failed_count = 0
    details: List[str] = []
    failed_month_records: List[Tuple[str, List[str], bool]] = []

    for sym in symbols:
        _duka_sym, _scale, digits, is_247, binance_sym, _mn, _mx = get_symbol_spec(sym)
        sym_h1_additions: BarMap = {}
        sym_had_any_month_ok = False
        years_with_binary: Set[int] = set()

        month_plan, sym_earliest_year = build_symbol_month_plan(
            sym=sym,
            mode=mode,
            years=years,
            has_explicit_years=has_explicit_years,
            has_month_filter=has_month_filter,
            target_months=target_months,
            existing_bin=existing_bin,
            today_utc=today_utc,
            pre_m1_count=PRE_M1_MONTHS,
        )

        for yr, mo in month_plan:
            ym = yr * 100 + mo
            month_token = f"{sym}:{yr}-{mo:02d}"
            last_day = calendar.monthrange(yr, mo)[1]
            mo_start_date = datetime.date(yr, mo, 1)
            mo_end_date = min(datetime.date(yr, mo, last_day), today_utc)
            if mo_end_date < mo_start_date:
                continue

            mo_start_ts = int(datetime.datetime(yr, mo, 1, 0, 0, 0, tzinfo=datetime.timezone.utc).timestamp())
            mo_end_ts = min(
                int(datetime.datetime(yr, mo, last_day, 23, 59, 59, tzinfo=datetime.timezone.utc).timestamp()),
                int(now_utc.timestamp()),
            )

            ex_ds = existing_bin.get((sym, ym))
            is_past_closed_month = ym < cur_ym
            min_expected = expected_min_bars_for_month(sym, yr, mo, mo_end_date, is_247)

            # Incremental fast-skip: bypassed when month is explicitly targeted via SYNC_MONTHS
            if mode == "incremental" and is_past_closed_month and ex_ds and not has_month_filter:
                ex_start = int(ex_ds.get("start_sec") or 0)
                ex_end = int(ex_ds.get("end_sec") or 0)
                ex_bars = int(ex_ds.get("bar_count") or 0)
                if (
                    ex_bars >= min_expected
                    and ex_start <= (mo_start_ts + 4 * 86400)
                    and ex_end >= (mo_end_ts - 4 * 86400)
                ):
                    skipped_count += 1
                    years_with_binary.add(yr)
                    sym_had_any_month_ok = True
                    continue

            # Repair fast-skip: for indices/equities with bank holidays, skip closed months above threshold.
            # For Forex/Metals (and targeted runs), inspect R2 chunk directly so even 1 missing weekday is caught.
            is_equity_or_regional = (sym.upper() in US_EQUITIES or sym.upper() in REGIONAL_INDICES)
            if mode == "repair" and is_past_closed_month and ex_ds and is_equity_or_regional and not INPUT_SYMBOLS and not has_month_filter:
                ex_start = int(ex_ds.get("start_sec") or 0)
                ex_end = int(ex_ds.get("end_sec") or 0)
                ex_bars = int(ex_ds.get("bar_count") or 0)
                if (
                    ex_bars >= min_expected
                    and ex_start <= (mo_start_ts + 4 * 86400)
                    and ex_end >= (mo_end_ts - 4 * 86400)
                ):
                    skipped_count += 1
                    years_with_binary.add(yr)
                    sym_had_any_month_ok = True
                    continue

            try:
                existing_bars: BarMap = {}
                prev_count = 0
                prev_end_sec = 0

                if ex_ds and ex_ds.get("id"):
                    raw_prev = api_download_bytes(api_http, str(ex_ds["id"]))
                    if raw_prev:
                        existing_bars = unpack_brb1_gz(raw_prev, is_247=is_247)
                        prev_count = len(existing_bars)
                        if existing_bars:
                            prev_end_sec = max(existing_bars.keys())

                all_mo_days = [
                    d for d in iter_days(mo_start_date, mo_end_date)
                    if is_247 or d.weekday() != 5
                ]

                if mode == "backfill" or not existing_bars:
                    days_to_fetch = all_mo_days
                else:
                    present_days = get_present_utc_dates(existing_bars)
                    # Missing weekdays (or any calendar day for 24/7 crypto) anywhere inside the month
                    missing_days = [
                        d for d in all_mo_days
                        if d not in present_days
                        and (is_247 or (d.weekday() < 5 and not is_major_global_holiday(d)))
                    ]
                    # Refresh the tail (prev_end - 1 day .. mo_end) for open/trailing months or truncated past months
                    if mode == "repair" and is_past_closed_month and prev_end_sec >= (mo_end_ts - 4 * 86400):
                        tail_days = []
                    else:
                        overlap_dt = datetime.datetime.fromtimestamp(
                            max(mo_start_ts, prev_end_sec - 86400),
                            tz=datetime.timezone.utc,
                        ).date()
                        tail_days = [d for d in all_mo_days if d >= overlap_dt]
                    # Include Sundays when surrounding weekday is missing (evening market open bars)
                    sun_open_days: List[datetime.date] = []
                    if not is_247:
                        missing_set = set(missing_days)
                        for d in all_mo_days:
                            if d.weekday() == 6 and d not in present_days:
                                if (d + datetime.timedelta(days=1)) in missing_set:
                                    sun_open_days.append(d)
                    days_to_fetch = sorted(set(missing_days) | set(tail_days) | set(sun_open_days))

                if not days_to_fetch:
                    skipped_count += 1
                    years_with_binary.add(yr)
                    sym_had_any_month_ok = True
                    continue

                is_pre_tag = " [pre-1m]" if (not has_month_filter and yr < sym_earliest_year) else ""
                print(
                    f"  -> {sym} {yr}-{mo:02d} [{mode}]{is_pre_tag}: fetching {len(days_to_fetch)} day(s) "
                    f"(existing={prev_count:,}, range={days_to_fetch[0]}..{days_to_fetch[-1]})"
                )
                new_bars, failed_days = fetch_dukascopy_m1_days(sym, days_to_fetch, limiter)
                used_provider = "dukascopy"

                # Exact-parity Crypto fallback on Binance for any days that failed on Dukascopy
                if failed_days and binance_sym and (is_247 or (ALLOW_BINANCE_FX_FALLBACK and not new_bars and not existing_bars)):
                    had_duka_bars = bool(new_bars)
                    still_failed: List[Tuple[datetime.date, str]] = []
                    for f_day, f_err in failed_days:
                        d_start = int(datetime.datetime(f_day.year, f_day.month, f_day.day, tzinfo=datetime.timezone.utc).timestamp())
                        d_end = min(d_start + 86399, mo_end_ts)
                        b_bars = fetch_binance_range(api_http, binance_sym, "1m", d_start, d_end)
                        if b_bars:
                            new_bars.update(b_bars)
                            used_provider = "dukascopy+binance" if had_duka_bars else "binance"
                        else:
                            still_failed.append((f_day, f_err))
                    failed_days = still_failed

                # Legacy fallback when Dukascopy returned zero bars at all for a brand-new pair/month
                if not new_bars and not existing_bars and binance_sym and (is_247 or ALLOW_BINANCE_FX_FALLBACK):
                    f_start_ts = int(datetime.datetime(days_to_fetch[0].year, days_to_fetch[0].month, days_to_fetch[0].day, tzinfo=datetime.timezone.utc).timestamp())
                    new_bars = fetch_binance_range(api_http, binance_sym, "1m", max(mo_start_ts, f_start_ts), mo_end_ts)
                    if new_bars:
                        used_provider = "binance"
                        failed_days = []

                # Merge logic: in clean full backfill, prefer fresh cleaned data; when any day failed,
                # preserve existing R2 bars for the skipped day(s) and overlay all remaining valid days.
                if mode == "backfill" and not failed_days and new_bars:
                    merged_bars: BarMap = {
                        ts: bar for ts, bar in new_bars.items() if mo_start_ts <= ts <= mo_end_ts
                    }
                    # Safety check against massive silent drop on backfill vs healthy R2 chunk
                    if prev_count > 0 and len(merged_bars) < int(prev_count * 0.80):
                        print(
                            f"  [safety] {sym} {yr}-{mo:02d}: fresh backfill ({len(merged_bars):,}) < 80% of existing ({prev_count:,}); merging instead of replacing",
                            file=sys.stderr,
                        )
                        safe_merge = dict(existing_bars)
                        safe_merge.update(merged_bars)
                        merged_bars = safe_merge
                else:
                    merged_bars = dict(existing_bars)
                    for ts, bar in new_bars.items():
                        if mo_start_ts <= ts <= mo_end_ts:
                            merged_bars[ts] = bar

                merged_bars = strip_flat_closed_bars(merged_bars, is_h1=False, is_247=is_247)
                added_bars, modified_bars = count_bar_diffs(existing_bars, merged_bars, digits)
                changed_bars = added_bars + modified_bars

                if not merged_bars:
                    if failed_days:
                        failed_count += 1
                        all_failed_iso = [d.isoformat() for d, _ in failed_days]
                        failed_month_records.append((month_token, all_failed_iso, False))
                        msg = f"{sym} {yr}-{mo:02d}: FAILED ({len(failed_days)} day(s) failed: {', '.join(all_failed_iso)})"
                        print(f"  [error] {msg}", file=sys.stderr)
                        print(f"  [FAILED_MONTH] {month_token} failed_days={','.join(all_failed_iso)} saved_bars=0", file=sys.stderr)
                        details.append(msg)
                    else:
                        print(f"  [skip] {sym} {yr}-{mo:02d}: no candles returned")
                        skipped_count += 1
                    continue

                new_end_sec = max(merged_bars.keys())

                if failed_days:
                    # Day-level resilience: skip ONLY the failed day(s) and upload all remaining valid/updated days.
                    # Never overwrite an existing healthy R2 chunk if bar count dropped below 90%.
                    ok_days_count = max(0, len(days_to_fetch) - len(failed_days))
                    all_failed_iso = [d.isoformat() for d, _ in failed_days]
                    saved_partial = False

                    if changed_bars > 0 and (prev_count == 0 or len(merged_bars) >= int(prev_count * 0.90)):
                        gz_bytes, bar_count, start_sec, end_sec = pack_brb1_gz(merged_bars, digits, is_h1=False)
                        fname = f"{sym}_{yr}_{mo:02d}.bin.gz"
                        api_upload_binary(api_http, sym, ym, fname, gz_bytes, bar_count, start_sec, end_sec)
                        updated_count += 1
                        years_with_binary.add(yr)
                        sym_had_any_month_ok = True
                        saved_partial = True
                        for hts, hbar in aggregate_m1_to_h1(merged_bars).items():
                            sym_h1_additions[hts] = hbar
                        print(
                            f"  [partial-uploaded] {sym} {yr}-{mo:02d}: saved {ok_days_count}/{len(days_to_fetch)} day(s) "
                            f"(+{added_bars:,} new, ~{modified_bars:,} updated, total {bar_count:,}, "
                            f"{len(gz_bytes) / 1024.0:.1f} KB via {used_provider}); skipped {len(failed_days)} failed day(s)"
                        )

                    # Option A: still mark month FAILED (exit code 1) so skipped day(s) remain flagged for retry
                    failed_count += 1
                    failed_month_records.append((month_token, all_failed_iso, saved_partial))
                    msg = (
                        f"{sym} {yr}-{mo:02d}: PARTIAL/FAILED — skipped {len(failed_days)} day(s) "
                        f"({', '.join(all_failed_iso)}); "
                        f"{'saved ' if saved_partial else 'unchanged '}+{added_bars:,} new / ~{modified_bars:,} updated "
                        f"(total {len(merged_bars):,})"
                    )
                    print(f"  [error] {msg}", file=sys.stderr)
                    print(
                        f"  [FAILED_MONTH] {month_token} failed_days={','.join(all_failed_iso)} "
                        f"saved_bars={len(merged_bars) if saved_partial else 0}",
                        file=sys.stderr,
                    )
                    details.append(msg)
                    continue

                if (
                    mode != "backfill"
                    and ex_ds
                    and added_bars == 0
                    and modified_bars == 0
                    and new_end_sec <= prev_end_sec
                    and len(merged_bars) == prev_count
                ):
                    print(f"  [up-to-date] {sym} {yr}-{mo:02d}: {len(merged_bars):,} bars")
                    skipped_count += 1
                    years_with_binary.add(yr)
                    sym_had_any_month_ok = True
                    continue

                gz_bytes, bar_count, start_sec, end_sec = pack_brb1_gz(merged_bars, digits, is_h1=False)
                fname = f"{sym}_{yr}_{mo:02d}.bin.gz"
                api_upload_binary(api_http, sym, ym, fname, gz_bytes, bar_count, start_sec, end_sec)
                updated_count += 1
                years_with_binary.add(yr)
                sym_had_any_month_ok = True

                for hts, hbar in aggregate_m1_to_h1(merged_bars).items():
                    sym_h1_additions[hts] = hbar

                kb = len(gz_bytes) / 1024.0
                mod_note = f", ~{modified_bars:,} updated" if modified_bars > 0 else ""
                msg = f"{sym} {yr}-{mo:02d}: +{added_bars:,} new{mod_note} (total {bar_count:,}, {kb:.1f} KB via {used_provider})"
                print(f"  [uploaded] {msg}")
                details.append(msg)

            except Exception as exc:
                failed_count += 1
                failed_month_records.append((month_token, [], False))
                err_msg = f"{sym} {yr}-{mo:02d}: FAILED ({exc})"
                print(f"  [error] {err_msg}", file=sys.stderr)
                print(f"  [FAILED_MONTH] {month_token} failed_days=ALL saved_bars=0", file=sys.stderr)
                details.append(err_msg)

        for yr in sorted(years_with_binary):
            if yr in years and (sym, yr) in existing_legacy_csv:
                pruned = api_prune_legacy(api_http, sym, yr)
                if pruned:
                    print(f"  [pruned] Removed legacy {sym}_{yr}.csv (replaced by monthly .bin.gz chunks)")

        # Build / Update / Repair Multi-Year 1h Context Binary (year = 0, includes 6 months pre-lookback)
        if sym_had_any_month_ok:
            try:
                ex_h1 = existing_bin.get((sym, 0))
                h1_bars: BarMap = {}
                prev_h1_count = 0
                prev_h1_start = 0
                prev_h1_end = 0

                if ex_h1 and ex_h1.get("id"):
                    raw_h1 = api_download_bytes(api_http, str(ex_h1["id"]))
                    if raw_h1:
                        h1_bars = unpack_brb1_gz(raw_h1, is_247=is_247)
                        prev_h1_count = len(h1_bars)
                        if h1_bars:
                            prev_h1_start = min(h1_bars.keys())
                            prev_h1_end = max(h1_bars.keys())

                # Apply fresh M1->H1 aggregations first so we don't re-fetch months we just repaired
                for hts, hbar in sym_h1_additions.items():
                    h1_bars[hts] = hbar

                pre_months = prev_months(sym_earliest_year, 1, 6)
                target_pre_start_ts = int(datetime.datetime(sym_earliest_year, 1, 1, tzinfo=datetime.timezone.utc).timestamp()) - 180 * 86400
                need_pre_h1 = (not h1_bars) or (prev_h1_start > target_pre_start_ts + 15 * 86400) or (mode == "backfill")

                months_to_fetch_h1: List[Tuple[int, int]] = []
                if has_month_filter and h1_bars:
                    # Targeted month run: only overlay newly repaired M1->H1 bars without scanning all years
                    pass
                else:
                    if need_pre_h1:
                        months_to_fetch_h1.extend(pre_months)
                    if not h1_bars or mode == "backfill":
                        for yr in years:
                            max_m = today_utc.month if yr == today_utc.year else 12
                            for m in range(1, max_m + 1):
                                months_to_fetch_h1.append((yr, m))
                    elif mode == "repair" and pre_months:
                        months_to_fetch_h1.extend(find_missing_h1_months(h1_bars, pre_months[0], (today_utc.year, today_utc.month)))

                if months_to_fetch_h1:
                    uniq_h1_months = sorted(set(months_to_fetch_h1))
                    fetched_h1, failed_h1 = fetch_dukascopy_h1_months(sym, uniq_h1_months, limiter)
                    if failed_h1:
                        failed_count += 1
                        sample_h1 = ", ".join(f"{y}-{m:02d}" for (y, m), _ in failed_h1)
                        h1_err = f"{sym} H1 context: {len(failed_h1)} month(s) failed ({sample_h1})"
                        print(f"  [error] {h1_err}", file=sys.stderr)
                        details.append(h1_err)
                    if not fetched_h1 and not h1_bars and binance_sym and (is_247 or ALLOW_BINANCE_FX_FALLBACK):
                        s_y, s_m = uniq_h1_months[0]
                        e_y, e_m = uniq_h1_months[-1]
                        e_last = calendar.monthrange(e_y, e_m)[1]
                        s_ts = int(datetime.datetime(s_y, s_m, 1, tzinfo=datetime.timezone.utc).timestamp())
                        e_ts = min(
                            int(datetime.datetime(e_y, e_m, e_last, 23, 59, 59, tzinfo=datetime.timezone.utc).timestamp()),
                            int(now_utc.timestamp()),
                        )
                        fetched_h1 = fetch_binance_range(api_http, binance_sym, "1h", s_ts, e_ts)
                    for hts, hbar in fetched_h1.items():
                        h1_bars[hts] = hbar

                # Overlay newly aggregated 1h bars from fresh M1 sync again to guarantee consistency
                for hts, hbar in sym_h1_additions.items():
                    h1_bars[hts] = hbar

                h1_bars = strip_flat_closed_bars(h1_bars, is_h1=True, is_247=is_247)

                if h1_bars:
                    new_h1_count = len(h1_bars)
                    new_h1_end = max(h1_bars.keys())
                    if (not ex_h1) or mode == "backfill" or new_h1_count != prev_h1_count or new_h1_end > prev_h1_end or bool(sym_h1_additions):
                        gz_h1, h1_cnt, h1_s, h1_e = pack_brb1_gz(h1_bars, digits, is_h1=True)
                        api_upload_binary(api_http, sym, 0, f"{sym}_h1.bin.gz", gz_h1, h1_cnt, h1_s, h1_e)
                        print(f"  [h1-context] {sym}_h1.bin.gz: {h1_cnt:,} 1h bars ({len(gz_h1) / 1024.0:.1f} KB)")
            except Exception as exc:
                failed_count += 1
                err_h1 = f"{sym} H1 context: FAILED ({exc})"
                print(f"  [error] {err_h1}", file=sys.stderr)
                details.append(err_h1)

    elapsed = time.monotonic() - t_start
    status = "completed" if failed_count == 0 else ("partial" if updated_count > 0 else "failed")
    scope_lbl = f"month(s) {INPUT_MONTHS}" if has_month_filter else f"year(s) {','.join(str(y) for y in years)}"
    summary = (
        f"Synced {len(symbols)} pair(s) [{mode}] for {scope_lbl}: "
        f"{updated_count} month(s) updated, {skipped_count} up-to-date, {failed_count} failed "
        f"({limiter.total_requests} Duka reqs, {limiter.retry_count} retries, {elapsed:.1f}s)."
    )
    print(f"[BarReplay v3.3.1 R2 Binary Sync] {status.upper()} — {summary}")
    if failed_month_records:
        retry_csv = ",".join(tok for tok, _days, _saved in failed_month_records)
        print(f"[RETRY_MONTHS] {retry_csv}", file=sys.stderr)

    append_github_step_summary(status, summary, failed_month_records)

    api_report_status(api_http, {
        "status": status,
        "source": "admin_panel" if SYNC_SOURCE == "workflow_dispatch" else "github_actions",
        "summary": summary,
        "updatedCount": updated_count,
        "skippedCount": skipped_count,
        "failedCount": failed_count,
        "details": details[:80],
    })

    return 0 if failed_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
