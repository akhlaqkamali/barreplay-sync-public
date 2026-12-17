#!/usr/bin/env python3
"""
BarReplay V3.5 — Historical & Upcoming Economic Calendar -> news/calendar_YYYY.json Sync
- Fetches High & Medium impact macro events for USD, EUR, GBP, JPY, CAD, CHF, AUD, NZD, CNY
- Primary source: TradingView Economic Calendar API (chunked monthly for complete multi-year history + upcoming)
- Secondary fallback/enrichment: FairEconomy / ForexFactory weekly JSON (current & next week)
- Merge-safe: loads existing news/calendar_YYYY.json first so historical events & actuals are never lost
- Outputs ultra-compact JSON matching js/newsOverlay.js tuple format:
  [ts_utc, currency, impact('H'|'M'), title, actual, forecast, previous]
"""

import calendar
import datetime
import json
import math
import os
import random
import re
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import requests

OUT_DIR = Path((os.environ.get("NEWS_OUT_DIR") or "news").strip() or "news")
INPUT_YEARS = (os.environ.get("NEWS_YEARS") or "").strip()
INCLUDE_MEDIUM = (os.environ.get("NEWS_INCLUDE_MEDIUM") or "1").strip() != "0"
MAX_RETRIES = max(2, min(8, int(os.environ.get("NEWS_RETRIES") or "4")))

TV_CALENDAR_URL = "https://economic-calendar.tradingview.com/events"
FF_WEEK_URLS = [
    "https://nfs.faireconomy.media/ff_calendar_thisweek.json",
    "https://nfs.faireconomy.media/ff_calendar_nextweek.json",
]

# Country ISO-2 -> Currency Code mapping (covers all major FX, Gold, Indices & Commodities)
COUNTRY_TO_CCY: Dict[str, str] = {
    "US": "USD",
    "EU": "EUR",
    "DE": "EUR",
    "FR": "EUR",
    "IT": "EUR",
    "ES": "EUR",
    "GB": "GBP",
    "UK": "GBP",
    "JP": "JPY",
    "CA": "CAD",
    "CH": "CHF",
    "AU": "AUD",
    "NZ": "NZD",
    "CN": "CNY",
}

ALLOWED_CCYS = {"USD", "EUR", "GBP", "JPY", "CAD", "CHF", "AUD", "NZD", "CNY"}
TV_COUNTRIES = "US,EU,GB,JP,CA,CH,AU,NZ,CN"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)


def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": USER_AGENT,
        "Accept": "application/json, text/plain, */*",
        "Origin": "https://www.tradingview.com",
        "Referer": "https://www.tradingview.com/",
    })
    return s


def parse_years_input(raw: str, now_utc: datetime.datetime) -> List[int]:
    txt = (raw or "").strip()
    if not txt:
        yrs = {now_utc.year}
        if now_utc.month == 1 and now_utc.day <= 14:
            yrs.add(now_utc.year - 1)
        if now_utc.month == 12 and now_utc.day >= 15:
            yrs.add(now_utc.year + 1)
        return sorted(yrs)

    out = set()
    max_y = now_utc.year + 1
    for part in re.split(r"[\s,;]+", txt):
        if not part:
            continue
        m_rng = re.match(r"^(\d{4})-(\d{4})$", part)
        if m_rng:
            y1, y2 = int(m_rng.group(1)), int(m_rng.group(2))
            for y in range(min(y1, y2), max(y1, y2) + 1):
                if 2015 <= y <= max_y:
                    out.add(y)
        elif re.match(r"^\d{4}$", part):
            y = int(part)
            if 2015 <= y <= max_y:
                out.add(y)
    return sorted(out) if out else [now_utc.year]


def parse_iso_utc(date_str: Any) -> Optional[int]:
    if not date_str:
        return None
    s = str(date_str).strip()
    if not s:
        return None
    if s.endswith("Z"):
        s = s[:-1] + "+00:00"
    try:
        dt = datetime.datetime.fromisoformat(s)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=datetime.timezone.utc)
        return int(dt.timestamp())
    except Exception:
        return None


def _fmt_num(val: Any) -> str:
    if val is None or val == "":
        return ""
    if isinstance(val, bool):
        return ""
    try:
        f = float(val)
    except (ValueError, TypeError):
        return str(val).strip()
    if not math.isfinite(f):
        return ""
    if abs(f - round(f)) < 1e-9:
        return str(int(round(f)))
    s = f"{f:.3f}".rstrip("0").rstrip(".")
    return s


def format_tv_value(val: Any, unit: Any, scale: Any) -> str:
    """Formats TradingView numeric value + unit/scale into clean strings like 206K, 47.4, 3.2%."""
    if val is None or val == "":
        return ""
    if isinstance(val, str):
        clean = val.strip()
        if not clean:
            return ""
        # Already formatted string (e.g. "206K" or "3.2%")
        if not re.match(r"^[+-]?\d+(?:\.\d+)?$", clean):
            return clean
        val = float(clean)

    num_str = _fmt_num(val)
    if not num_str:
        return ""

    u = str(unit or "").strip()
    sc = str(scale or "").strip()
    scale_map = {
        "K": "K",
        "M": "M",
        "B": "B",
        "T": "T",
        "THOUSAND": "K",
        "MILLION": "M",
        "BILLION": "B",
        "TRILLION": "T",
    }
    sc_suffix = scale_map.get(sc.upper(), "")

    if u == "%":
        return f"{num_str}{sc_suffix}%"
    if u in ("$", "€", "£", "¥"):
        if num_str.startswith("-"):
            return f"-{u}{num_str[1:]}{sc_suffix}"
        return f"{u}{num_str}{sc_suffix}"
    if sc_suffix:
        return f"{num_str}{sc_suffix}"
    if u and len(u) <= 3 and u.upper() not in ALLOWED_CCYS:
        return f"{num_str}{u}"
    return num_str


def map_tv_importance(imp: Any) -> Optional[str]:
    """TradingView importance: 1 = High, 0 = Medium, -1 = Low."""
    try:
        n = int(imp)
    except (ValueError, TypeError):
        s = str(imp or "").strip().lower()
        if s in ("high", "h", "3"):
            return "H"
        if s in ("medium", "med", "m", "2"):
            return "M" if INCLUDE_MEDIUM else None
        return None
    if n >= 1:
        return "H"
    if n == 0 and INCLUDE_MEDIUM:
        return "M"
    return None


def map_ff_impact(imp: Any) -> Optional[str]:
    s = str(imp or "").strip().lower()
    if s == "high":
        return "H"
    if s == "medium" and INCLUDE_MEDIUM:
        return "M"
    return None


def normalize_title_key(title: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(title or "").lower())


def fetch_tv_month(
    sess: requests.Session,
    year: int,
    month: int,
) -> Tuple[List[List[Any]], bool]:
    last_day = calendar.monthrange(year, month)[1]
    from_iso = f"{year:04d}-{month:02d}-01T00:00:00.000Z"
    to_iso = f"{year:04d}-{month:02d}-{last_day:02d}T23:59:59.000Z"
    params = {
        "from": from_iso,
        "to": to_iso,
        "countries": TV_COUNTRIES,
    }

    last_err = ""
    for attempt in range(MAX_RETRIES):
        try:
            resp = sess.get(TV_CALENDAR_URL, params=params, timeout=25)
            if resp.status_code in (429, 500, 502, 503, 504):
                last_err = f"HTTP {resp.status_code}"
                time.sleep(min(20.0, (1.8 ** attempt) * 1.4 + random.uniform(0.2, 0.8)))
                continue
            resp.raise_for_status()
            payload = resp.json()
            raw_list = payload.get("result") if isinstance(payload, dict) else payload
            if not isinstance(raw_list, list):
                return [], True

            rows: List[List[Any]] = []
            for item in raw_list:
                if not isinstance(item, dict):
                    continue
                imp = map_tv_importance(item.get("importance"))
                if not imp:
                    continue
                ts = parse_iso_utc(item.get("date"))
                if not ts:
                    continue

                ccy = str(item.get("currency") or "").strip().upper()
                if not ccy or ccy not in ALLOWED_CCYS:
                    ctry = str(item.get("country") or "").strip().upper()
                    ccy = COUNTRY_TO_CCY.get(ctry, "")
                if ccy not in ALLOWED_CCYS:
                    continue

                title = str(item.get("title") or item.get("indicator") or "").strip()
                if not title:
                    continue

                unit = item.get("unit")
                scale = item.get("scale")
                actual = format_tv_value(item.get("actual"), unit, scale)
                forecast = format_tv_value(item.get("forecast"), unit, scale)
                previous = format_tv_value(item.get("previous"), unit, scale)

                rows.append([ts, ccy, imp, title, actual, forecast, previous])
            return rows, True
        except Exception as exc:
            last_err = f"{exc.__class__.__name__}: {exc}"
            if attempt + 1 < MAX_RETRIES:
                time.sleep(min(18.0, (1.8 ** attempt) * 1.2 + random.uniform(0.2, 0.7)))

    print(f"  [warn] TradingView calendar failed for {year}-{month:02d}: {last_err}", file=sys.stderr)
    return [], False


def fetch_ff_weekly(sess: requests.Session) -> List[List[Any]]:
    out: List[List[Any]] = []
    for url in FF_WEEK_URLS:
        try:
            resp = sess.get(url, timeout=20)
            if not resp.ok:
                continue
            data = resp.json()
            if not isinstance(data, list):
                continue
            for item in data:
                if not isinstance(item, dict):
                    continue
                imp = map_ff_impact(item.get("impact"))
                if not imp:
                    continue
                ccy = str(item.get("country") or "").strip().upper()
                if ccy not in ALLOWED_CCYS:
                    continue
                ts = parse_iso_utc(item.get("date"))
                if not ts:
                    continue
                title = str(item.get("title") or "").strip()
                if not title:
                    continue
                actual = str(item.get("actual") or "").strip()
                forecast = str(item.get("forecast") or "").strip()
                previous = str(item.get("previous") or "").strip()
                out.append([ts, ccy, imp, title, actual, forecast, previous])
        except Exception:
            continue
    return out


def load_existing_year(path: Path) -> List[List[Any]]:
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        raw = data.get("events") if isinstance(data, dict) else data
        if not isinstance(raw, list):
            return []
        rows: List[List[Any]] = []
        for r in raw:
            if isinstance(r, list) and len(r) >= 4:
                ts = int(r[0])
                ccy = str(r[1]).upper()
                imp = "H" if str(r[2]).upper().startswith("H") else ("M" if str(r[2]).upper().startswith("M") else "")
                title = str(r[3]).strip()
                if ts > 0 and ccy in ALLOWED_CCYS and imp and title:
                    actual = str(r[4]) if len(r) > 4 and r[4] is not None else ""
                    forecast = str(r[5]) if len(r) > 5 and r[5] is not None else ""
                    previous = str(r[6]) if len(r) > 6 and r[6] is not None else ""
                    rows.append([ts, ccy, imp, title, actual, forecast, previous])
        return rows
    except Exception:
        return []


def merge_events(existing: List[List[Any]], incoming: List[List[Any]], year: int) -> List[List[Any]]:
    """Deduplicates & merges by (ts, currency, normalized_title), preferring populated actual/forecast/previous."""
    y_start = int(datetime.datetime(year, 1, 1, 0, 0, 0, tzinfo=datetime.timezone.utc).timestamp())
    y_end = int(datetime.datetime(year, 12, 31, 23, 59, 59, tzinfo=datetime.timezone.utc).timestamp())

    merged: Dict[Tuple[int, str, str], List[Any]] = {}

    def ingest(row: List[Any], prefer_new: bool) -> None:
        ts = int(row[0])
        if ts < y_start or ts > y_end:
            return
        ccy = str(row[1]).upper()
        imp = str(row[2]).upper()
        if ccy not in ALLOWED_CCYS or imp not in ("H", "M"):
            return
        if imp == "M" and not INCLUDE_MEDIUM:
            return
        title = str(row[3]).strip()
        if not title:
            return
        key = (ts, ccy, normalize_title_key(title))
        cur = merged.get(key)
        if not cur:
            merged[key] = [
                ts,
                ccy,
                imp,
                title,
                str(row[4] or "").strip(),
                str(row[5] or "").strip(),
                str(row[6] or "").strip(),
            ]
            return

        # Upgrade impact if either source marks High
        if imp == "H":
            cur[2] = "H"
        # Fill missing values, or overwrite if prefer_new and incoming has a value
        for idx in (4, 5, 6):
            new_val = str(row[idx] or "").strip()
            if new_val and (prefer_new or not cur[idx]):
                cur[idx] = new_val

    for r in existing:
        ingest(r, prefer_new=False)
    for r in incoming:
        ingest(r, prefer_new=True)

    result = list(merged.values())
    result.sort(key=lambda r: (r[0], r[1], 0 if r[2] == "H" else 1, r[3]))
    return result


def write_year_json(path: Path, year: int, events: List[List[Any]], now_utc: datetime.datetime) -> int:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "version": 1,
        "year": year,
        "updatedAt": now_utc.strftime("%Y-%m-%dT%H:%M:%SZ"),
        "count": len(events),
        "events": events,
    }
    raw = json.dumps(payload, separators=(",", ":"), ensure_ascii=False)
    path.write_text(raw, encoding="utf-8")
    return len(raw.encode("utf-8"))


def main() -> int:
    now_utc = datetime.datetime.now(datetime.timezone.utc)
    years = parse_years_input(INPUT_YEARS, now_utc)
    sess = make_session()

    print(
        f"[BarReplay Economic News Sync] Starting years={years}, "
        f"include_medium={INCLUDE_MEDIUM}, out_dir={OUT_DIR}"
    )

    ff_rows = fetch_ff_weekly(sess)
    if ff_rows:
        print(f"  [ff-weekly] Fetched {len(ff_rows)} current/next-week fallback events")

    total_written = 0
    failed_months = 0

    for yr in years:
        out_path = OUT_DIR / f"calendar_{yr}.json"
        existing = load_existing_year(out_path)
        fetched: List[List[Any]] = []

        for mo in range(1, 13):
            rows, ok = fetch_tv_month(sess, yr, mo)
            if not ok:
                failed_months += 1
            else:
                fetched.extend(rows)
            time.sleep(0.28 + random.uniform(0.05, 0.2))

        # Overlay FF weekly events that belong to this year
        fetched.extend(ff_rows)

        merged = merge_events(existing, fetched, yr)
        if not merged and existing:
            print(f"  [keep] {out_path}: keeping {len(existing)} existing events (no new events fetched)")
            continue

        size_bytes = write_year_json(out_path, yr, merged, now_utc)
        total_written += len(merged)
        print(
            f"  [saved] {out_path}: {len(merged):,} events "
            f"(prev={len(existing):,}, size={size_bytes / 1024.0:.1f} KB)"
        )

    print(
        f"[BarReplay Economic News Sync] DONE — total_events={total_written:,}, "
        f"failed_months={failed_months}"
    )
    return 0 if (total_written > 0 or failed_months == 0) else 1


if __name__ == "__main__":
    sys.exit(main())
