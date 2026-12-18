import subprocess
import sys
import shutil
import os

def _ensure(pip_name, import_name=None):
    import_name = import_name or pip_name
    try:
        __import__(import_name)
    except ImportError:
        print(f"📦 Installing missing package: {pip_name} ...")
        subprocess.run([sys.executable, "-m", "pip", "install", pip_name, "-q"], check=True)

_ensure("flask", "flask")
_ensure("requests", "requests")
_ensure("openpyxl", "openpyxl")
try:
    _ensure("fyers-apiv3", "fyers_apiv3")
except Exception as _e:
    print(f"⚠ fyers-apiv3 could not be installed ({_e}) - Yahoo will be used")

CLOUDFLARED_EXE = os.path.join(r"C:\Users\sheik\PycharmProjects\MyProject", "cloudflared.exe")

def _ensure_cloudflared():
    if shutil.which("cloudflared"):
        print("✅ cloudflared already on PATH, skipping download.")
        return "cloudflared"
    if os.path.exists(CLOUDFLARED_EXE):
        print("✅ cloudflared.exe already present, skipping download.")
        return CLOUDFLARED_EXE
    print("📦 Downloading cloudflared (Windows binary) ...")
    import urllib.request
    urllib.request.urlretrieve(
        "https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe",
        CLOUDFLARED_EXE
    )
    print(f"✅ cloudflared downloaded to {CLOUDFLARED_EXE}")
    return CLOUDFLARED_EXE

CLOUDFLARED_CMD = _ensure_cloudflared()

import ast
import json
import time
import logging
import threading
import socket
import re
import urllib.parse
import requests as _req_lib
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from flask import Flask, render_template_string, jsonify, request
import pandas as pd

log = logging.getLogger('werkzeug')
log.setLevel(logging.ERROR)
logging.basicConfig(level=logging.ERROR)

BASE_DIR = r"C:\Users\sheik\PycharmProjects\MyProject"
os.makedirs(BASE_DIR, exist_ok=True)

FUNDAMENTALS_CACHE_FILE = f"{BASE_DIR}/fundamentals_cache1.json"
CONDITION_MET_EXCEL = f"{BASE_DIR}/1hour_Condition_Met_Stocks.xlsx"

# ── Settings you may want to change ──────────────────────────
ACC_RECENT_DAYS   = 5          # show only rows whose FinalAcceptedDate is within the last N trading days (incl. today)
NSE_HOLIDAYS      = []         # add holidays like "2026-12-25" so they are skipped when counting the N trading days
TRADING_DAYS_5M   = 5          # 5m chart opens showing this many trading days (older candles still reachable by scrolling left)
ST_PERIOD         = 14         # Supertrend ATR period   (14, 2  as requested)
ST_MULT           = 2.0        # Supertrend multiplier
ST_CONNECT        = False      # False = each trend line ENDS at the flip (recommended). True = old behaviour (adds a joining point at the flip)
LIVE_TTL          = 1.0        # server never hits the data source more than once per second per stock+timeframe
SCREEN_TTL        = 45.0       # cache used by the filter / sort screening call (longer = Filter / Sort feel instant)
FULL_RELOAD_SEC   = 1800       # every 30 min the full history is re-downloaded; in between only the latest candles are fetched
FULL_RANGE        = {"5m": "1mo", "1d": "2y"}    # history kept (extra history = warm-up for EMAs / Supertrend)
INC_RANGE         = {"5m": "1d",  "1d": "5d"}    # small request used for every live tick
FETCH_5M_DEFAULT  = True         # "Fetch 5m" toggle when the page opens  (True = ON  -> 5m data is downloaded)
FETCH_1D_DEFAULT  = True         # "Fetch 1D" toggle when the page opens  (True = ON  -> 1D data is downloaded, same as 5m)

# ── Fyers (primary source) ────────────────────────────────────
# Put your credentials in ONE of these places (checked in this order):
#   1) the two variables below   2) env vars FYERS_CLIENT_ID / FYERS_ACCESS_TOKEN
#   3) the token file, e.g. token.txt containing   access_token = "eyJ..."
#      (also accepted: client_id = "...", JSON, 2 plain lines, or client_id:token)   - re-read automatically when the file changes
FYERS_CLIENT_ID    = "6KX2O3OQK4-100"      # your app id (needed by fyers.history together with the access token)
FYERS_ACCESS_TOKEN = ""                    # leave empty to read it from the token file below
FYERS_TOKEN_FILES  = [f"{BASE_DIR}/token.txt", "token.txt", f"{BASE_DIR}/fyers_access_token.txt"]   # first one that exists is used
# NOTE: SECRET_KEY is NOT used here - it is only needed when you generate a new access token (login flow), never for history/quotes.
FYERS_ENABLED      = True        # False = Yahoo only
PRINT_OHLC         = True        # console: print the latest candle(s) O/H/L/C/V + timestamp after EVERY fetch
OHLC_PRINT_CANDLES = 1           # how many of the latest candles to print per fetch (2 = last closed + live one)
FYERS_DEBUG        = True        # prints  DEBUG <stock>: s=..., candle_count=...  for every Fyers history call
FYERS_SLEEP        = 1.25        # MINIMUM GAP between the start of two Fyers history calls (global). 0.35s = ~170 calls/min (Fyers limit is 200/min, 10/s)
FYERS_RATE_PAUSE   = 60           # if Fyers answers "rate limit", hold ALL Fyers calls for this many seconds
FYERS_AUTH_PAUSE   = 300         # if the token is rejected, skip Fyers (use Yahoo) for this many seconds
FYERS_SYMBOL_PAUSE = 600         # if Fyers says a symbol is INVALID, skip Fyers for that symbol for this many seconds
FETCH_SUMMARY_EVERY = 25         # console: print "Fyers x | Yahoo y | failed z" after every N data fetches (0 = never)

# ── Stock list (plain NSE names, e.g. "RELIANCE") ───────────
stocks_file = f"{BASE_DIR}/matched_stocks1.txt"
STOCKS = []

def _to_plain_name(s):
    s = s.strip()
    return s.split(":")[1].replace("-EQ", "") if ":" in s else s.replace("-EQ", "")

if os.path.exists(stocks_file):
    with open(stocks_file, "r") as f:
        content = f.read().strip()
    try:
        if "STOCKS" in content:
            content = content.split("=", 1)[1].strip()
        raw = [s.strip() for s in ast.literal_eval(content)]
        STOCKS = [_to_plain_name(s) for s in raw]
    except Exception as e:
        print(f"❌ Failed to parse STOCKS: {e}")

def _parse_excel_date(date_val):
    if pd.isna(date_val):
        return ""
    return date_val.strftime("%Y-%m-%d") if hasattr(date_val, 'strftime') \
           else str(date_val).strip()[:10]

def _acc_cutoff():
    """Oldest accepted date still shown = first of the last ACC_RECENT_DAYS trading days."""
    today = pd.Timestamp(datetime.now().date())
    days = pd.bdate_range(end=today, periods=ACC_RECENT_DAYS, freq="C", holidays=NSE_HOLIDAYS)
    return days[0].strftime("%Y-%m-%d")

# ── One ENTRY per (stock, condition-met, accepted) row, only recently accepted ones ──
ENTRIES = []

def load_entries():
    global ENTRIES
    if not os.path.exists(CONDITION_MET_EXCEL):
        print(f"⚠ Condition met Excel not found: {CONDITION_MET_EXCEL}")
        return
    cutoff = _acc_cutoff()
    rows = []
    try:
        df = pd.read_excel(CONDITION_MET_EXCEL)
        df.columns = [c.strip() for c in df.columns]
        if "StockName" not in df.columns or "ConditionMetDate" not in df.columns:
            print(f"⚠ Excel columns not found. Got: {list(df.columns)}")
            return
        cols = set(df.columns)

        def g(row, col):
            return str(row[col]).strip() if col in cols and pd.notna(row[col]) else ""

        seen = set()
        for _, row in df.iterrows():
            sym = _to_plain_name(str(row["StockName"]))
            if STOCKS and sym not in STOCKS:
                continue
            cm = _parse_excel_date(row["ConditionMetDate"])
            acc = _parse_excel_date(row["FinalAcceptedDate"]) if "FinalAcceptedDate" in cols else ""
            if not cm or not acc or acc < cutoff:          # only recently accepted rows
                continue
            key = (sym, cm, acc)
            if key in seen:
                continue
            seen.add(key)
            ema = None
            if "EMADistancePct" in cols and pd.notna(row["EMADistancePct"]):
                try: ema = float(row["EMADistancePct"])
                except Exception: ema = None
            rows.append({
                "name": sym, "cm": cm, "acc": acc,
                "pattern": g(row, "PatternLabel"), "trade": g(row, "TradeStatus"),
                "updown": g(row, "UpDownMove"), "ema_dist": ema,
                "never_below": g(row, "CloseNeverBelow10EMA"),
            })
    except Exception as e:
        print(f"❌ Failed to load condition met Excel: {e}")
        return                                              # keep the previous ENTRIES if the file can't be read
    rows.sort(key=lambda r: r["name"])
    from itertools import groupby
    out = []
    for _, grp in groupby(rows, key=lambda r: r["name"]):
        out.extend(sorted(list(grp), key=lambda r: r["acc"], reverse=True))
    for i, r in enumerate(out):
        r["id"] = i
        r.update({"ltp": None, "pchange": None, "vol": 0, "above_box": None, "above200": None})
    ENTRIES = out
    print(f"✅ {len(ENTRIES)} chart rows ({len({e['name'] for e in ENTRIES})} unique stocks) accepted on/after {cutoff}")

load_entries()

# =============================================================
#  LIVE DATA  (Fyers first -> Yahoo Finance chart API as fallback, NSE ".NS" -> falls back to ".BO")
#  - first request per stock/timeframe downloads the full history (5m: 1 month, 1D: 2 years)
#  - every live tick afterwards only fetches the latest candles and merges them in (fast, light on rate limits)
#  - with Yahoo the last candle is also updated with Yahoo's regularMarketPrice, so LTP is as fresh as Yahoo has it
#  - the "1D Fyers" button downloads the 1D history ONCE from Fyers (same global FYERS_SLEEP gap as 5m)
# =============================================================
YF_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                            "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"}
LIVE_STORE = {}            # (name, tf) -> {"rows":{key:(o,h,l,c,v)}, "full_at":ts, "built_at":ts, "pinned":bool, "data":{...}}
_SUFFIX = {}               # name -> ".NS" / ".BO"  (remembers which one worked)
_key_locks = {}
_key_locks_guard = threading.Lock()

def _lock_for(k):
    with _key_locks_guard:
        if k not in _key_locks:
            _key_locks[k] = threading.Lock()
        return _key_locks[k]

def _utc(ts):
    return datetime.fromtimestamp(ts, tz=timezone.utc)

def _yf_fetch(name, tf, rng):
    """Returns (rows, tick, error). rows=[(key,o,h,l,c,v)], key = shifted epoch (5m) or 'YYYY-MM-DD' (1d)."""
    interval = "5m" if tf == "5m" else "1d"
    suffixes = [_SUFFIX[name]] if name in _SUFFIX else [".NS", ".BO"]
    last_err = "no data returned"
    for suffix in suffixes:
        sym = urllib.parse.quote(name + suffix, safe="")
        url = (f"https://query1.finance.yahoo.com/v8/finance/chart/{sym}"
               f"?interval={interval}&range={rng}&includePrePost=false")
        for _attempt in range(3):
            try:
                r = _req_lib.get(url, headers=YF_HEADERS, timeout=20)
                if r.status_code == 429:
                    time.sleep(1.5)
                    last_err = "Yahoo rate limit (429) - increase the refresh seconds"
                    continue
                if r.status_code != 200:
                    last_err = f"HTTP {r.status_code} for {name}{suffix}"
                    break
                res = (r.json().get("chart") or {}).get("result")
                if not res:
                    last_err = f"{name}{suffix} not found"
                    break
                res = res[0]
                meta = res.get("meta") or {}
                off = meta.get("gmtoffset", 19800)
                ts = res.get("timestamp") or []
                q = res["indicators"]["quote"][0]
                rows = []
                for i, t in enumerate(ts):
                    o, h, l, c = q["open"][i], q["high"][i], q["low"][i], q["close"][i]
                    if o is None or h is None or l is None or c is None:
                        continue
                    v = q["volume"][i] or 0
                    key = (t + off) if tf == "5m" else _utc(t + off).strftime("%Y-%m-%d")
                    rows.append((key, float(o), float(h), float(l), float(c), int(v)))
                if rows:
                    _SUFFIX[name] = suffix
                    return rows, (meta.get("regularMarketPrice"), meta.get("regularMarketTime"), off), None
                last_err = f"{name}{suffix}: empty candle list"
                break
            except Exception as ex:
                last_err = str(ex)
    return None, None, last_err

# ── Fyers fetch (primary) ─────────────────────────────────────
_fyers_state = {"client": None, "creds": None, "file_mtime": None}
_fyers_off_until = 0.0
_fyers_skip = {}                        # name -> time until which Fyers is skipped for that symbol
_RNG_DAYS = {"1d": 6, "5d": 10, "1mo": 31, "2y": 730}     # Yahoo-style range -> calendar days for Fyers
IST = timezone(timedelta(hours=5, minutes=30))

# rate-limit guard: calls may overlap, but two calls never START closer together than FYERS_SLEEP seconds
_fyers_gate = threading.Lock()
_fyers_next_slot = 0.0

def _fyers_wait_slot():
    global _fyers_next_slot
    with _fyers_gate:
        now = time.time()
        slot = max(now, _fyers_next_slot)
        _fyers_next_slot = slot + FYERS_SLEEP
    wait = slot - now
    if wait > 0:
        time.sleep(wait)

def _fyers_backoff(sec):
    """Hold every Fyers call for `sec` seconds (used after a rate-limit answer)."""
    global _fyers_next_slot
    with _fyers_gate:
        _fyers_next_slot = max(_fyers_next_slot, time.time() + sec)

def _token_file():
    for pth in FYERS_TOKEN_FILES:
        if pth and os.path.exists(pth):
            return pth
    return None

def _read_fyers_creds():
    cid, tok = FYERS_CLIENT_ID.strip(), FYERS_ACCESS_TOKEN.strip()
    if not (cid and tok):
        cid = cid or os.environ.get("FYERS_CLIENT_ID", "").strip()
        tok = tok or os.environ.get("FYERS_ACCESS_TOKEN", "").strip()
    pth = _token_file()
    if not tok and pth:
        try:
            txt = open(pth, "r", encoding="utf-8-sig").read().strip()
            fc = ft = ""
            if txt.startswith("{"):
                j = json.loads(txt)
                fc = str(j.get("client_id") or j.get("app_id") or "").strip()
                ft = str(j.get("access_token") or j.get("token") or "").strip()
            elif "=" in txt:                                   # access_token = "eyJ..."   (python-style lines)
                for line in txt.splitlines():
                    m = re.match(r"""^\s*([A-Za-z_ ]+?)\s*=\s*["']?(.*?)["']?\s*(#.*)?$""", line)
                    if not m:
                        continue
                    k, v = m.group(1).strip().lower().replace(" ", "_"), m.group(2).strip()
                    if k in ("access_token", "token", "fyers_access_token"):
                        ft = v
                    elif k in ("client_id", "app_id", "clientid", "fyers_client_id"):
                        fc = v
            else:
                parts = [x.strip().strip('"\'') for x in txt.splitlines() if x.strip()]
                if len(parts) >= 2:
                    fc, ft = parts[0], parts[1]
                elif len(parts) == 1 and ":" in parts[0]:
                    fc, ft = [x.strip() for x in parts[0].split(":", 1)]
                elif len(parts) == 1:
                    ft = parts[0]
            cid, tok = cid or fc, ft
        except Exception as ex:
            print(f"⚠ Could not read Fyers token file {pth}: {ex}")
    if tok and ":" in tok:                     # "client_id:token" pasted as the token
        a_, b_ = tok.split(":", 1)
        cid, tok = cid or a_, b_
    return cid, tok

def _get_fyers():
    """Returns a FyersModel (cached; rebuilt when the credentials / token file change) or None."""
    if not FYERS_ENABLED:
        return None
    try:
        pth = _token_file()
        mt = (pth, os.path.getmtime(pth)) if pth else None
    except OSError:
        mt = None
    if _fyers_state["client"] is not None and _fyers_state["file_mtime"] == mt:
        return _fyers_state["client"]
    cid, tok = _read_fyers_creds()
    if not (cid and tok):
        if _fyers_state["creds"] != "missing":
            print("⚠ Fyers credentials not set (FYERS_CLIENT_ID / FYERS_ACCESS_TOKEN / token file) - using Yahoo")
            _fyers_state["creds"] = "missing"
        _fyers_state["client"] = None
        return None
    try:
        from fyers_apiv3 import fyersModel
        _fyers_state["client"] = fyersModel.FyersModel(client_id=cid, is_async=False, token=tok, log_path="")
        _fyers_state["creds"] = (cid, tok)
        _fyers_state["file_mtime"] = mt
        global _fyers_off_until
        _fyers_off_until = 0.0                 # new token / new file -> lift any earlier auth pause
        print("✅ Fyers client ready - Fyers is the primary data source, Yahoo is the fallback")
    except Exception as ex:
        print(f"❌ Fyers client could not be created: {ex}")
        _fyers_state["client"] = None
        _fyers_state["creds"] = "error"
        return None
    return _fyers_state["client"]

def _fyers_fetch(name, tf, rng):
    """Same return as _yf_fetch: (rows, tick, error). tick is always None (Fyers history already includes the live candle)."""
    global _fyers_off_until
    if not FYERS_ENABLED:
        return None, None, "Fyers disabled (FYERS_ENABLED = False)"
    now = time.time()
    if now < _fyers_off_until:
        return None, None, f"Fyers paused for {int(_fyers_off_until - now)}s more (token / auth problem earlier)"
    if _fyers_skip.get(name, 0) > now:
        return None, None, f"Fyers skipped for {name} (symbol was rejected earlier)"
    fyers = _get_fyers()
    if fyers is None:
        return None, None, "Fyers not configured (client id / access token missing, or client could not be created)"
    stock = name
    days = _RNG_DAYS.get(rng, 31)
    resolution = "5" if tf == "5m" else "D"
    chunk = 90 if tf == "5m" else 365                  # Fyers limits: 100 days for intraday, 366 days for daily
    to_d = datetime.now(IST).date()
    cur = to_d - timedelta(days=days)
    rows, last_err, any_ok = {}, None, False
    while cur <= to_d:
        end = min(cur + timedelta(days=chunk - 1), to_d)
        req = {"symbol": f"NSE:{name}-EQ", "resolution": resolution, "date_format": "1",
               "range_from": cur.strftime("%Y-%m-%d"), "range_to": end.strftime("%Y-%m-%d"), "cont_flag": "1"}
        response = None
        for _attempt in range(2):                      # one automatic retry on a network / SDK exception
            _fyers_wait_slot()                         # same global time delay for 5m AND 1D (FYERS_SLEEP)
            try:
                response = fyers.history(req)
            except Exception as ex:
                response = {"s": "error", "message": f"exception: {ex}"}
                continue
            break
        if not isinstance(response, dict):
            response = {"s": "error", "message": str(response)}
        if FYERS_DEBUG:
            print(f"DEBUG {stock}: s={response.get('s')}, candle_count={len(response.get('candles') or [])}")
        s = response.get("s")
        if s == "ok":
            any_ok = True
            for c in response.get("candles") or []:
                try:
                    t, o, h, l, cl, v = c[0], c[1], c[2], c[3], c[4], c[5]
                except Exception:
                    continue
                if None in (o, h, l, cl):
                    continue
                key = (int(t) + 19800) if tf == "5m" else _utc(int(t) + 19800).strftime("%Y-%m-%d")
                rows[key] = (key, float(o), float(h), float(l), float(cl), int(v or 0))
        elif s == "no_data":
            any_ok = True                               # e.g. weekend / holiday window - not an error
        else:
            msg = str(response.get("message") or response)
            code = response.get("code")
            last_err = f"Fyers {code}: {msg}"
            low = msg.lower()
            if code in (-8, -15, -16, -17, 401) or "token" in low or "authenticate" in low or "expired" in low:
                _fyers_off_until = time.time() + FYERS_AUTH_PAUSE
                print(f"❌ FYERS AUTH PROBLEM ({last_err}) - using Yahoo for the next {FYERS_AUTH_PAUSE}s. "
                      f"Generate a new access token and save it in token.txt (it is re-read automatically).")
            elif code in (429,-360) or "limit" in low:
                _fyers_backoff(FYERS_RATE_PAUSE)
                print(f"⚠ FYERS RATE LIMIT hit on {stock} - holding all Fyers calls for {FYERS_RATE_PAUSE}s, "
                      f"this request falls back to Yahoo (raise FYERS_SLEEP if this repeats)")
            elif code == -300 or "symbol" in low:
                _fyers_skip[name] = time.time() + FYERS_SYMBOL_PAUSE
                print(f"⚠ FYERS rejected symbol NSE:{name}-EQ ({last_err}) - Yahoo will be used for it for {FYERS_SYMBOL_PAUSE}s")
            return None, None, last_err
        cur = end + timedelta(days=1)
    if not rows:
        if any_ok:
            return None, None, "Fyers: no candles in range (market holiday / no data)"
        return None, None, last_err or "Fyers: no data"
    return sorted(rows.values()), None, None

_fyers_fail_print = {}
_fetch_stats = {"Fyers": 0, "Yahoo": 0, "Failed": 0}

def _fyers_report_fail(name, tf, why):
    """Console: tell the user every time Fyers failed and Yahoo is being used."""
    if not FYERS_ENABLED:
        return
    why = str(why)
    if why.startswith("Fyers paused") or why.startswith("Fyers not configured"):
        now = time.time()                               # same message for every stock -> print it at most every 30 s
        if now - _fyers_fail_print.get("generic", 0) < 30:
            return
        _fyers_fail_print["generic"] = now
    print(f"❌ FYERS FAILED  {name:<12} {tf:<2} -> {why}   |  falling back to Yahoo")

def _print_fetch_summary():
    n = sum(_fetch_stats.values())
    if FETCH_SUMMARY_EVERY and n and n % FETCH_SUMMARY_EVERY == 0:
        print(f"📊 Data source summary: Fyers {_fetch_stats['Fyers']} | Yahoo {_fetch_stats['Yahoo']} | both failed {_fetch_stats['Failed']}")

def _fetch(name, tf, rng, prefer=None):
    """5m: Fyers first, Yahoo as fallback.   1d: Yahoo first, Fyers as fallback  (unless prefer == "Fyers": Fyers first).
    Returns (rows, tick, error, source, fallback_error)
    fallback_error = why the FIRST-choice source failed (None when it worked)."""
    if tf == "5m" or prefer == "Fyers":
        (n1, f1), (n2, f2) = ("Fyers", _fyers_fetch), ("Yahoo", _yf_fetch)
    else:
        (n1, f1), (n2, f2) = ("Yahoo", _yf_fetch), ("Fyers", _fyers_fetch)

    rows, tick, err1 = f1(name, tf, rng)
    if rows:
        _fetch_stats[n1] += 1
        _print_fetch_summary()
        return rows, tick, None, n1, None
    if n1 == "Fyers":
        _fyers_report_fail(name, tf, err1)
    else:
        print(f"⚠ YAHOO FAILED  {name:<12} {tf:<2} -> {err1}   |  falling back to Fyers")

    rows, tick, err2 = f2(name, tf, rng)
    if rows:
        _fetch_stats[n2] += 1
        _print_fetch_summary()
        return rows, tick, None, n2, err1

    _fetch_stats["Failed"] += 1
    err = f"{n1}: {err1} | {n2}: {err2}"
    print(f"❌ FETCH FAILED {name} {tf} -> {err}")
    _print_fetch_summary()
    return None, None, err, None, err1


def _fyers_selftest():
    """Start-up check so you know immediately whether Fyers works."""
    if not FYERS_ENABLED:
        print("ℹ️  Fyers is disabled (FYERS_ENABLED = False) - Yahoo only")
        return
    rows, _t, err = _fyers_fetch("RELIANCE", "5m", "1d")
    if rows:
        last = rows[-1]
        print(f"✅ Fyers self-test OK: {len(rows)} candles, latest {_utc(last[0]).strftime('%Y-%m-%d %H:%M')} close {last[4]}")
    else:
        print(f"❌ Fyers self-test FAILED: {err}")
        print("   -> every chart will use Yahoo until this is fixed (most common reason: expired access token in token.txt - Fyers tokens last one day)")

def _ema_list(vals, span):
    out, e, k = [], None, 2.0 / (span + 1)
    for i, v in enumerate(vals):
        e = v if e is None else (v * k + e * (1 - k))
        out.append(round(e, 2) if i >= span - 1 else None)
    return out

def _supertrend_lists(H, L, C, period, mult):
    """Standard Supertrend (same maths as TradingView): Wilder ATR seeded with the SMA of the first `period`
    true ranges, ratcheting final bands, direction flips when the close crosses the opposite band.
    Returns two lists: green (up-trend line = lower band) and red (down-trend line = upper band).
    A green value and a red value are NEVER present on the same candle (unless ST_CONNECT = True)."""
    n = len(C)
    green, red = [None] * n, [None] * n
    if n < period + 1:
        return green, red
    tr = [0.0] * n
    for i in range(n):
        tr[i] = (H[i] - L[i]) if i == 0 else max(H[i] - L[i], abs(H[i] - C[i-1]), abs(L[i] - C[i-1]))
    atr = [0.0] * n
    atr[period - 1] = sum(tr[:period]) / period
    for i in range(period, n):
        atr[i] = (atr[i-1] * (period - 1) + tr[i]) / period

    fu, fl, dr = [0.0] * n, [0.0] * n, [1] * n
    s = period - 1                                   # first candle that has a valid ATR
    for i in range(s, n):
        hl2 = (H[i] + L[i]) / 2.0
        bu, bl = hl2 + mult * atr[i], hl2 - mult * atr[i]
        if i == s:
            fu[i], fl[i], dr[i] = bu, bl, 1
        else:
            fu[i] = bu if (bu < fu[i-1] or C[i-1] > fu[i-1]) else fu[i-1]
            fl[i] = bl if (bl > fl[i-1] or C[i-1] < fl[i-1]) else fl[i-1]
            if C[i] > fu[i-1]:
                dr[i] = 1
            elif C[i] < fl[i-1]:
                dr[i] = -1
            else:
                dr[i] = dr[i-1]
        if dr[i] == 1:
            green[i] = round(fl[i], 2)
        else:
            red[i] = round(fu[i], 2)
    if ST_CONNECT:                                   # optional: at a flip, give the NEW colour the old band value of the previous candle
        for i in range(s + 1, n):
            if dr[i] != dr[i-1]:
                if dr[i] == 1:
                    green[i-1] = round(fu[i-1], 2)
                else:
                    red[i-1] = round(fl[i-1], 2)
    return green, red

def _key_date(k):
    return _utc(k).strftime("%Y-%m-%d") if isinstance(k, int) else k

def _apply_tick(rows, tf, tick):
    """Pull the last candle's close to Yahoo's latest traded price (if it belongs to that candle)."""
    if not rows or not tick:
        return
    price, rmt, off = tick
    if price is None or rmt is None:
        return
    last = max(rows)
    o, h, l, c, v = rows[last]
    t = rmt + (off or 19800)
    if tf == "5m":
        ok = isinstance(last, int) and last <= t < last + 300
    else:
        ok = last == _utc(t).strftime("%Y-%m-%d")
    if ok:
        rows[last] = (o, max(h, price), min(l, price), float(price), v)

def _build(name, tf, rows):
    keys = sorted(rows)
    O = [rows[k][0] for k in keys]; H = [rows[k][1] for k in keys]
    L = [rows[k][2] for k in keys]; C = [rows[k][3] for k in keys]
    V = [rows[k][4] for k in keys]
    n = len(keys)
    st_g, st_r = _supertrend_lists(H, L, C, ST_PERIOD, ST_MULT)
    data = {
        "symbol": name, "tf": tf, "times": keys,
        "o": [round(x, 2) for x in O], "h": [round(x, 2) for x in H],
        "l": [round(x, 2) for x in L], "c": [round(x, 2) for x in C], "v": V,
        "ema10": _ema_list(C, 10), "ema20": _ema_list(C, 20),
        "st_green": st_g, "st_red": st_r,
        "st_cfg": f"{ST_PERIOD},{ST_MULT:g}",
        "server_time": datetime.now().strftime("%H:%M:%S"),
    }
    if tf == "5m":
        dates = [_key_date(k) for k in keys]
        uniq = sorted(set(dates))
        pick = uniq[-TRADING_DAYS_5M] if len(uniq) >= TRADING_DAYS_5M else uniq[0]
        data["show_from"] = next(i for i, d in enumerate(dates) if d >= pick)
        data["ema200_last"] = _ema_list(C, 200)[-1]      # used only for the "Above 200 EMA" filter (5m, close) - not drawn
        last_date = dates[-1]
        day_idx = [i for i, d in enumerate(dates) if d == last_date]
        vol = sum(V[i] for i in day_idx)
        prev = None
        dd = LIVE_STORE.get((name, "1d"))
        if dd:
            dt_, dc_ = dd["data"]["times"], dd["data"]["c"]
            if dt_:
                if dt_[-1] == last_date and len(dc_) > 1:
                    prev = dc_[-2]
                elif dt_[-1] < last_date:
                    prev = dc_[-1]
        if prev is None:
            j = day_idx[0] - 1
            prev = C[j] if j >= 0 else O[day_idx[0]]
    else:
        cutoff = (datetime.strptime(keys[-1], "%Y-%m-%d") - timedelta(days=365)).strftime("%Y-%m-%d")
        data["show_from"] = next((i for i, k in enumerate(keys) if k >= cutoff), 0)
        prev = C[-2] if n > 1 else O[-1]
        vol = V[-1]
    ltp = C[-1]
    data["quote"] = {"ltp": round(ltp, 2), "prev": round(prev, 2) if prev else None,
                     "chg_pct": round((ltp - prev) / prev * 100, 2) if prev else 0, "vol": vol}
    return data

def _print_ohlc(name, tf, src, data):
    """Console validation: latest candle(s) of this fetch with their timestamp."""
    if not PRINT_OHLC:
        return
    T = data["times"]; n = len(T)
    for i in range(max(0, n - OHLC_PRINT_CANDLES), n):
        ts = _utc(T[i]).strftime("%Y-%m-%d %H:%M") if isinstance(T[i], int) else T[i]
        print(f"[{datetime.now().strftime('%H:%M:%S')}] {name:<12} {tf:<2} {str(src):<5} candle {ts} | "
              f"O {data['o'][i]}  H {data['h'][i]}  L {data['l'][i]}  C {data['c'][i]}  V {data['v'][i]}")

def get_live(name, tf, ttl=LIVE_TTL, force_full=False, prefer=None):
    """prefer == "Fyers" (1D only): one-time full history download from Fyers first (Yahoo only as fallback).
    The history then stays pinned to that download: the 30-min automatic full reload is skipped for it,
    live ticks only merge the newest candles in."""
    if tf == "1d":
        ttl = max(ttl, 10.0)
    if prefer == "Fyers" and tf == "1d":
        force_full = True
    else:
        prefer = None
    k = (name, tf)
    with _lock_for(k):
        st = LIVE_STORE.get(k)
        now = time.time()
        if st and not force_full and now - st["built_at"] < ttl:
            return st["data"]
        need_full = force_full or not st or (now - st["full_at"] > FULL_RELOAD_SEC and not st.get("pinned"))
        rows, tick, err, src, ferr = _fetch(name, tf, FULL_RANGE[tf] if need_full else INC_RANGE[tf], prefer)
        if not rows:
            if st:                                             # keep showing the old data, flag it as stale
                d = dict(st["data"]); d["stale"] = err
                return d
            print(f"❌ Live {name} {tf} failed: {err}")
            return {"error": f"Could not download {name} {tf}: {err}"}
        if need_full:
            merged = {r[0]: r[1:] for r in rows}
            full_at = now
            pinned = (prefer == "Fyers" and src == "Fyers")
        else:
            merged = st["rows"]
            for r in rows:
                merged[r[0]] = r[1:]
            full_at = st["full_at"]
            pinned = bool(st.get("pinned"))
        _apply_tick(merged, tf, tick)
        data = _build(name, tf, merged)
        data["source"] = src
        data["fallback_error"] = ferr                                # why the first-choice source failed (None if it worked) - shown as a tooltip on the chart time stamp
        _print_ohlc(name, tf, src, data)
        LIVE_STORE[k] = {"rows": merged, "full_at": full_at, "built_at": time.time(), "pinned": pinned, "data": data}
        return data

def _screen_one(nm, L, src="c", use5m=True, use1d=False):
    """Screening needs the 5m feed (LTP, % change, EMA flags, 200 EMA). The 1D feed is used only when the 5m feed is OFF
    or fails AND the 1D toggle is ON.  A timeframe whose toggle is OFF is never downloaded."""
    err5 = "5m fetch is OFF"
    if use5m:
        d5 = get_live(nm, "5m", ttl=SCREEN_TTL)
        if not d5.get("error"):
            q = d5["quote"]
            ltp = q["ltp"]
            em = _ema_list(d5[src], L)[-1]
            above_box = (ltp > em) if em is not None else None
            above200 = (ltp > d5["ema200_last"]) if d5.get("ema200_last") is not None else None
            return {"ltp": ltp, "pchg": q["chg_pct"], "vol": q["vol"], "above_box": above_box, "above200": above200}
        err5 = d5.get("error") or "no 5m data"
    if not use1d:
        return {"error": err5}
    d1 = get_live(nm, "1d", ttl=SCREEN_TTL)
    if d1.get("error"):
        return {"error": f"{err5} | {d1.get('error')}"}
    q = d1["quote"]
    return {"ltp": q["ltp"], "pchg": q["chg_pct"], "vol": q["vol"], "above_box": None, "above200": None}

fundamentals_cache = {}
def load_fundamentals_from_file():
    if not os.path.exists(FUNDAMENTALS_CACHE_FILE):
        return
    try:
        with open(FUNDAMENTALS_CACHE_FILE, "r") as f:
            fundamentals_cache.update(json.load(f))
        print(f"✅ Fundamentals loaded from file for {len(fundamentals_cache)} stocks")
    except Exception as e:
        print(f"⚠ Failed to load fundamentals cache file: {e}")

# ── Flask ─────────────────────────────────────────────────────
app = Flask(__name__)

@app.route("/")
def index():
    load_entries()                       # re-reads the Excel so the "last 5 days" window is always current
    return render_template_string(HTML, entries=ENTRIES,
                                  fetch_defaults={"5m": FETCH_5M_DEFAULT, "1d": FETCH_1D_DEFAULT})

@app.route("/api/live")
def api_live():
    sym = request.args.get("symbol", "")
    tf = request.args.get("tf", "5m")
    if tf not in ("5m", "1d"):
        return jsonify({"error": f"Unknown timeframe '{tf}'"})
    if sym not in {e["name"] for e in ENTRIES}:
        return jsonify({"error": f"{sym} is not in the stock list"})
    try:
        ttl = float(request.args.get("ttl", LIVE_TTL))      # filter / sort pass a larger ttl so cached data is reused
    except ValueError:
        ttl = LIVE_TTL
    ttl = max(0.0, min(120.0, ttl))
    prefer = "Fyers" if (request.args.get("src", "").lower() == "fyers" and tf == "1d") else None   # "1D Fyers" button
    return jsonify(get_live(sym, tf, ttl=ttl, force_full=request.args.get("full") == "1", prefer=prefer))

@app.route("/api/screen")
def api_screen():
    try:
        L = max(1, min(500, int(request.args.get("len", 50))))
    except ValueError:
        L = 50
    src = request.args.get("src", "c")
    if src not in ("c", "o", "h", "l"):
        src = "c"
    use5m = request.args.get("f5", "1") == "1"            # Fetch 5m toggle
    use1d = request.args.get("f1", "0") == "1"            # Fetch 1D toggle
    if not (use5m or use1d):
        return jsonify({})                                # both OFF -> nothing is downloaded
    names = sorted({e["name"] for e in ENTRIES})
    out = {}
    def one(nm):
        try:
            return nm, _screen_one(nm, L, src, use5m, use1d)
        except Exception as ex:
            return nm, {"error": str(ex)}
    with ThreadPoolExecutor(max_workers=12) as ex:
        for nm, res in ex.map(one, names):
            out[nm] = res
    return jsonify(out)

@app.route("/api/fundamentals_all")
def api_fundamentals_all():
    return jsonify(fundamentals_cache)

# =============================================================
#  HTML  (lightweight-charts, live 5m + 1D)
# =============================================================

# ── startup ───────────────────────────────────────────────────
HTML = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Stock Charts Live</title>
<script src="https://unpkg.com/lightweight-charts@4.1.3/dist/lightweight-charts.standalone.production.js"></script>
<style>
  :root {
    --bg:#000000; --surface:#111111; --border:#2a2a2a;
    --accent:#3b82f6; --accent2:#10b981;
    --text:#e5e7eb; --muted:#9ca3af; --green:#22c55e; --red:#ef4444; --yellow:#f59e0b;
    --font:'Inter','Segoe UI',system-ui,sans-serif;
    --info-w:230px; --gap-w:40px; --row-sep:#262626; --table-w:1900px; --head-h:150px;
  }
  * { box-sizing:border-box; margin:0; padding:0; }
  html,body { min-height:100%; background:var(--bg); color:var(--text); font-family:var(--font); font-size:13px; }
  body { min-width:max-content; }
  #stickyHead { position:sticky; top:0; z-index:200; width:var(--table-w); }
  #topbar {
    position:sticky; left:0; z-index:2; width:min(var(--table-w), calc(100vw - 17px)); background:var(--surface);
    border-bottom:1px solid var(--border); padding:7px 14px 0;
    box-shadow:0 1px 4px rgba(0,0,0,.5);
  }
  .tb-row { display:flex; align-items:center; gap:6px 10px; flex-wrap:wrap; padding-bottom:7px; }
  #topbar .brand { font-size:15px; font-weight:700; color:var(--accent); letter-spacing:.5px; }
  #topbar .sep   { width:1px; height:20px; background:var(--border); }
  .mode-badge { font-size:11px; font-weight:700; padding:3px 9px; border-radius:10px;
    background:#3b0f0f; color:#fca5a5; border:1px solid #7f1d1d; }
  .sort-wrap { display:flex; align-items:center; gap:6px; }
  .sort-wrap label { color:var(--muted); font-size:11px; white-space:nowrap; }
  #sortSelect, #filterSelect, #customEmaSrc, #customEmaLen, #boxEmaLen, #boxEmaSrc, #refreshSecs, #alertPct, #alertCandles { background:#1a1a1a; color:var(--text); border:1px solid var(--border);
    border-radius:6px; padding:4px 8px; font-size:12px; cursor:pointer; outline:none; }
  #customEmaLen, #boxEmaLen { width:62px; cursor:text; }
  #customEmaLen:focus { border-color:#38bdf8; }
  #boxEmaLen:focus, #boxEmaSrc:focus { border-color:#ffffff; }
  #refreshSecs:focus { border-color:#ef4444; }
  #alertPct:focus, #alertCandles:focus { border-color:#22c55e; }
  .ema-swatch { display:inline-block; width:16px; height:3px; border-radius:2px; background:#38bdf8; }
  .live-dot { width:8px; height:8px; border-radius:50%; background:#6b7280; display:inline-block; }
  .live-dot.on { background:#22c55e; box-shadow:0 0 6px #22c55e; animation:pulse 1.4s infinite; }
  .live-dot.busy { background:#f59e0b; box-shadow:0 0 6px #f59e0b; }
  @keyframes pulse { 0%{opacity:1} 50%{opacity:.35} 100%{opacity:1} }
  .search-wrap { position:relative; display:flex; align-items:center; }
  #searchInput { background:#1a1a1a; color:var(--text); border:1px solid var(--border);
    border-radius:6px; padding:4px 24px 4px 8px; font-size:12px; width:190px; outline:none; }
  #searchInput:focus { border-color:var(--accent); }
  #searchInput::placeholder { color:#6b7280; }
  #searchClear { position:absolute; right:4px; background:none; border:none; color:var(--muted);
    cursor:pointer; font-size:12px; padding:2px 4px; display:none; }
  #searchClear:hover { color:var(--red); }
  .btn { display:inline-flex; align-items:center; gap:5px; padding:5px 11px; border-radius:6px;
    font-size:12px; font-weight:500; border:1px solid transparent; cursor:pointer;
    transition:all .15s; white-space:nowrap; }
  .btn-load { background:#1c1440; color:#c4b5fd; border-color:#3f2f6b; }
  .btn-global { background:#062a1f; color:#34d399; border-color:#0f5c43; }
  .btn-global-hard { background:#2a1606; color:#fb923c; border-color:#7c2d12; }
  .btn-alert-off { background:#1a1a1a; color:#9ca3af; border-color:#2a2a2a; }
  .btn-fetch { background:#1a1a1a; color:#9ca3af; border-color:#2a2a2a; }
  .btn-fetch.on { background:#062a1f; color:#34d399; border-color:#0f5c43; }
  .btn-fyers1d { background:#2a1606; color:#fb923c; border-color:#7c2d12; }
  .btn-hidebar { background:#1a1a1a; color:#fbbf24; border-color:#5c4008; }
  .btn-hidecol { background:#1a1a1a; color:#f472b6; border-color:#5b1d3f; }
  .btn-hidecol.is-hidden { background:#2a0f1c; color:#fda4af; border-color:#9f1239; }
  .btn:hover { opacity:.8; transform:translateY(-1px); }
  .btn:active { transform:translateY(0); opacity:1; }
  .btn.loading { opacity:.5; pointer-events:none; }
  .btn-sm { display:inline-flex; align-items:center; gap:3px; padding:2px 7px; border-radius:4px;
    font-size:10px; font-weight:600; border:1px solid var(--border); background:#1a1a1a;
    color:var(--muted); cursor:pointer; transition:all .15s; white-space:nowrap; }
  .btn-sm:hover { border-color:var(--accent); color:var(--accent); background:#0d1f38; }
  .btn-sm.loading { opacity:.45; pointer-events:none; }
  .btn-refresh { color:#34d399; background:#062a1f; border-color:#0f5c43; font-size:11px; }
  .btn-refresh.loading { animation:spin-pulse 1s linear infinite; }
  @keyframes spin-pulse { 0%{opacity:.35} 50%{opacity:.8} 100%{opacity:.35} }

  /* small live-control group */
  .mini { gap:4px; }
  .mini label { font-size:10px; }
  .mini.btn, .mini .btn { padding:2px 7px; font-size:10px; gap:3px; border-radius:5px; }
  #refreshSecs, #alertPct, #alertCandles { font-size:10px; padding:2px 5px; border-radius:5px; cursor:text; }
  #refreshSecs { width:46px; }
  #alertPct { width:42px; }
  #alertCandles { width:38px; }
  #nextTick { font-size:10px; color:var(--muted); min-width:52px; white-space:nowrap; }
  #statusBadge { margin-left:auto; font-size:10px; color:var(--muted); max-width:340px;
    white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }

  /* main (always visible) row: adjustable height */
  #mainRow { overflow-y:auto; overflow-x:hidden; }
  #mainRow::-webkit-scrollbar { width:6px; }
  #mainRow::-webkit-scrollbar-thumb { background:#3a3a3a; border-radius:3px; }

  /* hideable controls panel (Fetch toggles, Alert, both EMA boxes + pane / gap / canvas size controls) */
  #topExtra { display:flex; align-items:center; gap:8px 10px; flex-wrap:wrap;
    border-top:1px solid var(--border); padding:7px 0; overflow-y:auto; overflow-x:hidden; }
  #topExtra::-webkit-scrollbar { width:6px; }
  #topExtra::-webkit-scrollbar-thumb { background:#3a3a3a; border-radius:3px; }
  #topExtra.collapsed { display:none; }
  #tbResizer, #rowResizer { height:7px; margin:0 -14px; cursor:ns-resize; background:transparent; position:relative; touch-action:none; }
  #tbResizer::after, #rowResizer::after { content:''; position:absolute; left:50%; top:2px; width:46px; height:3px; margin-left:-23px;
    border-radius:2px; background:#3a3a3a; }
  #tbResizer:hover, #tbResizer.drag, #rowResizer:hover, #rowResizer.drag { background:rgba(59,130,246,.25); }
  #tbResizer:hover::after, #tbResizer.drag::after, #rowResizer:hover::after, #rowResizer.drag::after { background:#3b82f6; }
  #tbResizer.off { display:none; }
  .h-ctrl { display:flex; align-items:center; gap:4px; }
  .h-ctrl label { color:var(--muted); font-size:10px; white-space:nowrap; }

  #sizeBar {
    flex:0 0 100%; width:100%;
    background:#0d0d0d; border:1px solid var(--border); border-radius:6px; padding:5px 10px;
    display:flex; align-items:center; gap:8px 16px; flex-wrap:wrap;
  }
  .tf-size-group { display:flex; align-items:center; gap:8px; padding:3px 9px;
    background:var(--surface); border:1px solid var(--border); border-radius:7px; }
  .tf-size-label { font-size:11px; font-weight:700; color:var(--accent); min-width:20px; text-align:center; }
  .size-ctrl { display:flex; align-items:center; gap:4px; }
  .size-ctrl label { color:var(--muted); font-size:10px; white-space:nowrap; }
  .step-btn { width:19px; height:19px; border-radius:4px; border:1px solid var(--border);
    background:#1a1a1a; color:var(--text); font-size:13px; line-height:1; cursor:pointer;
    display:flex; align-items:center; justify-content:center; font-weight:700; transition:all .12s; }
  .step-btn:hover { border-color:var(--accent); color:var(--accent); background:#0d1f38; }
  .size-val { font-size:10px; color:var(--text); min-width:34px; text-align:center;
    background:#1a1a1a; border:1px solid var(--border); border-radius:4px; padding:1px 3px; }
  #colHeader { display:flex; align-items:stretch; background:#0d0d0d;
    border-bottom:2px solid var(--border); min-width:max-content; }
  .ch-info { flex:0 0 var(--info-w); min-width:var(--info-w); padding:5px 10px;
    font-size:10px; font-weight:700; letter-spacing:.6px; color:var(--muted);
    text-transform:uppercase; border-right:2px solid var(--border); display:flex; align-items:center;
    position:sticky; left:0; z-index:185; background:#0d0d0d; }
  .info-resizer { position:absolute; top:0; right:-5px; width:10px; height:100%; cursor:col-resize; z-index:6; touch-action:none; }
  .info-resizer:hover, .info-resizer.drag { background:rgba(59,130,246,.45); }
  body.resizing { cursor:col-resize; user-select:none; }
  body.resizing-v { cursor:ns-resize; user-select:none; }
  .ch-tf { flex:0 0 auto; padding:5px 10px; font-size:11px; font-weight:700; letter-spacing:.8px;
    color:var(--muted); text-transform:uppercase; border-right:1px solid var(--border);
    display:flex; align-items:center; overflow:hidden; white-space:nowrap; text-overflow:ellipsis; }
  .ch-tf:last-child { border-right:none; }
  .ch-gap  { flex:0 0 var(--gap-w); width:var(--gap-w); background:#0d0d0d; border-right:1px solid var(--border); }
  .col-gap { flex:0 0 var(--gap-w); width:var(--gap-w); background:#050505; border-right:1px solid var(--border); }

  /* hide a whole timeframe column (header + every row cell + the gap between them) */
  body.hide-5m #chtf-5m, body.hide-5m .chart-cell[data-tf="5m"],
  body.hide-1d #chtf-1d, body.hide-1d .chart-cell[data-tf="1d"],
  body.hide-5m .col-gap, body.hide-1d .col-gap,
  body.hide-5m #chgap,   body.hide-1d #chgap { display:none; }

  #stockTable { min-width:max-content; }
  .stock-row { display:flex; align-items:stretch; border-bottom:2px solid var(--row-sep);
    background:var(--surface); min-width:max-content; scroll-margin-top:calc(var(--head-h, 150px) + 6px); }
  .stock-row:hover { background:#161616; }
  .info-strip { flex:0 0 var(--info-w); min-width:var(--info-w); max-width:var(--info-w); padding:10px 10px 8px 12px;
    border-right:2px solid var(--border); display:flex; flex-direction:column; gap:3px; overflow-x:hidden;
    justify-content:flex-start; background:#0c0c0c; position:sticky; left:0; z-index:10; }
  .info-top { display:flex; align-items:center; justify-content:space-between; gap:6px; }
  .info-name { font-size:14px; font-weight:700; color:var(--accent); letter-spacing:.3px; }
  .pattern-badge { font-size:10px; font-weight:700; color:#fb923c; letter-spacing:.3px;
    display:none; width:fit-content; }
  .info-ltp  { font-size:13px; font-weight:600; color:var(--text); }
  .info-chg  { font-size:11px; font-weight:600; padding:2px 6px; border-radius:4px;
    display:inline-block; width:fit-content; }
  .chg-up { background:#0f3320; color:var(--green); }
  .chg-dn { background:#3a1414; color:var(--red); }
  .info-vol { font-size:9.5px; color:var(--muted); }
  .btn-hide-row { color:#fca5a5; background:#2a1010; border-color:#5c1d1d; }
  .btn-hide-row:hover { border-color:#ef4444; color:#ef4444; background:#3a1414; }
  .btn-show-row { color:#34d399; background:#062a1f; border-color:#0f5c43; }
  .stock-row.row-hidden { background:#0a0a0a; }
  .hidden-note { display:flex; align-items:center; padding:0 18px; color:#6b7280; font-size:11px; font-style:italic; }
  .stock-links { display:flex; gap:5px; margin-top:4px; flex-wrap:wrap; }
  .stock-link {
    display:inline-flex; align-items:center; gap:3px;
    font-size:9px; font-weight:600; padding:2px 6px; border-radius:4px;
    text-decoration:none; border:1px solid; transition:all .15s; white-space:nowrap;
  }
  .stock-link:hover { opacity:.75; transform:translateY(-1px); }
  .link-screener { color:#2dd4bf; background:#0a2a26; border-color:#0f5c50; }
  .link-tv       { color:#60a5fa; background:#0d1f38; border-color:#1e3a5f; }

.ev-wrap { margin-top:5px; border-top:1px solid var(--border); padding-top:4px; }
.ev-title { font-size:9px; font-weight:700; color:#fbbf24; letter-spacing:.5px; text-transform:uppercase; margin-bottom:3px; }
.ev-list { position:relative; display:flex; flex-direction:column; gap:3px; overflow-y:auto; padding-right:3px; }
.ev-list::-webkit-scrollbar { width:5px; }
.ev-list::-webkit-scrollbar-thumb { background:#3a3a3a; border-radius:3px; }
.ev-item { flex:0 0 auto; border:1px solid var(--border); border-radius:4px; padding:3px 5px;
  background:#111; font-size:9px; line-height:1.5; }
.ev-item .ev-dates { display:flex; gap:8px; flex-wrap:wrap; }
.ev-item .ev-lbl { color:#9ca3af; font-weight:600; }
.ev-item .ev-acc { color:#22d3ee; font-weight:700; }
.ev-item .ev-badges { display:flex; gap:4px; align-items:center; flex-wrap:wrap; margin-top:2px; }
.ev-item.current { border-color:#f97316; background:#3a1d07; box-shadow:0 0 0 1px #f97316 inset; }
.ev-item.current .ev-acc, .ev-item.current .ev-lbl { color:#fb923c; }

  .fund-header { display:flex; align-items:center; justify-content:space-between;
    margin-top:5px; border-top:1px solid var(--border); padding-top:4px; }
  .fund-header-label { font-size:9px; font-weight:700; color:#22d3ee; letter-spacing:.5px; text-transform:uppercase; }
  .news-loading { font-size:9px; color:var(--muted); font-style:italic; padding:3px 0; }
  .chart-cell { flex:0 0 auto; border-right:1px solid var(--border); padding:6px 6px 4px;
    display:flex; flex-direction:column; gap:0; background:var(--bg); }
  .chart-cell:last-child { border-right:none; }
  .cell-label { font-size:9.5px; font-weight:600; letter-spacing:.8px; color:var(--muted);
    text-transform:uppercase; display:flex; align-items:center; justify-content:space-between;
    margin-bottom:3px; gap:3px 6px; flex-wrap:wrap; width:0; min-width:100%; }
  .cell-title { display:inline-flex; align-items:center; gap:4px; white-space:nowrap; }
  .cell-label-btns { display:flex; align-items:center; gap:4px; margin-left:auto; }
  .cur-info { color:#fbbf24; font-weight:700; letter-spacing:0; text-transform:none; margin-left:4px; }
  .upd { font-size:9.5px; font-weight:700; letter-spacing:0; text-transform:none; padding:1px 5px; border-radius:3px;
    background:#0a2a33; color:#22d3ee; border:1px solid #155e75; white-space:nowrap; }
  .upd.warn { background:#332405; color:#fbbf24; border-color:#5c4008; }
  .upd.err  { background:#3a1414; color:#f87171; border-color:#7f1d1d; }
  .upd.off  { background:#1a1a1a; color:#9ca3af; border-color:#2a2a2a; }
  .st-dir { font-size:9px; padding:1px 5px; border-radius:3px; font-weight:700; letter-spacing:0; text-transform:none; white-space:nowrap; }
  .st-bull { background:#0f3320; color:var(--green); }
  .st-bear { background:#3a1414; color:var(--red); }
  .chart-wrap { border:1px solid var(--border); border-radius:4px; overflow:hidden; position:relative; }
  .chart-pending { display:flex; align-items:center; justify-content:center;
    color:var(--muted); font-size:11px; font-style:italic; text-align:center; padding:0 8px;
    background:#111111; border:1px dashed var(--border); border-radius:4px; }
  #moreWrap { position:sticky; left:0; width:100vw; padding:16px 0 40px; display:flex;
    justify-content:center; align-items:center; gap:12px; }
  #moreWrap .btn { font-size:13px; padding:8px 20px; }
  #moreInfo { color:var(--muted); font-size:12px; }
  #emptyMsg { position:sticky; left:0; width:100vw; padding:60px 0; text-align:center;
    color:var(--muted); font-size:14px; display:none; }

  #alertBox { position:fixed; top:8px; left:50%; transform:translateX(-50%); z-index:1000;
    display:flex; flex-direction:column; gap:6px; width:min(560px,94vw); pointer-events:none; }
  .alert-banner { pointer-events:auto; display:flex; align-items:center; gap:10px; cursor:pointer;
    background:#052e16; border:1px solid #22c55e; color:#bbf7d0; border-radius:8px; padding:9px 12px;
    font-size:13px; box-shadow:0 4px 18px rgba(0,0,0,.65); animation:alertIn .25s ease-out; }
  .alert-banner .al-name { font-size:15px; font-weight:800; color:#ffffff; letter-spacing:.4px; }
  .alert-banner .al-pct { font-weight:800; color:#4ade80; }
  .alert-banner .al-meta { color:#86efac; font-size:11px; margin-left:auto; white-space:nowrap; }
  .alert-banner .al-x { background:none; border:none; color:#86efac; font-size:15px; cursor:pointer; padding:0 2px; }
  .alert-banner .al-x:hover { color:#ffffff; }
  @keyframes alertIn { from { transform:translateY(-14px); opacity:0; } to { transform:translateY(0); opacity:1; } }
</style>
</head>
<body>

<div id="alertBox"></div>

<div id="stickyHead">
<div id="topbar">

  <!-- ALWAYS VISIBLE ROW (adjustable height) -->
  <div id="mainRow">
  <div class="tb-row">
    <span class="brand">📈 StockDash</span>
    <span class="mode-badge">⚡ LIVE · accepted last 5 days</span>
    <div class="sep"></div>
    <div class="search-wrap">
      <input id="searchInput" type="text" placeholder="🔍 Search stock… (e.g. tcs, infy)" autocomplete="off" spellcheck="false"/>
      <button id="searchClear" title="Clear search (Esc)">✕</button>
    </div>
    <div class="sep"></div>
    <div class="sort-wrap">
      <label>Sort:</label>
      <select id="sortSelect">
        <option value="az">A → Z</option>
        <option value="change_desc">% Change: High → Low</option>
        <option value="price_asc">Price: Low → High</option>
        <option value="accept_date">Acceptance: Recent → Old</option>
      </select>
    </div>
    <div class="sort-wrap" title="Filters work on the data already loaded - nothing is downloaded when you pick one. The list is re-filtered with fresh data after every refresh cycle.">
      <label>Filter:</label>
      <select id="filterSelect">
        <option value="all">All Stocks</option>
        <option value="box" id="optBox">Above EMA 50 Low (5m)</option>
        <option value="e200" id="optE200">Above 200 EMA (5m)</option>
        <option value="both" id="optBoth">Above 200 EMA + EMA 50 Low (5m)</option>
      </select>
    </div>
    <div class="sep"></div>

    <!-- live controls: always visible, small -->
    <div class="sort-wrap mini" title="All visible (not hidden) charts re-fetch live data every N seconds. Rows scrolled far off-screen pause until you scroll back.">
      <span class="live-dot" id="liveDot"></span>
      <label style="color:#fca5a5;font-weight:700">Refresh</label>
      <input id="refreshSecs" type="number" min="1" max="3600" step="1" value="10"/>
      <label>sec</label>
      <button class="btn btn-global" id="btnLive" onclick="toggleLive()">⏸ Pause</button>
      <span id="nextTick">—</span>
    </div>
    <div class="sep"></div>
    <div class="sort-wrap mini">
      <button class="btn btn-load" id="btnFixBlank" onclick="renderBlankCharts()" title="Fetch + draw any chart that is still blank">🧩 Render Blank Charts</button>
      <button class="btn btn-global" id="btnRefreshAll" onclick="refreshVisible(false)" title="Fetch every shown (non-hidden) chart right now. Shift+click = full re-download">🔄 Refresh View</button>
      <button class="btn btn-global-hard" id="btnRedownloadAll" onclick="refreshVisible(true)" title="Force a full re-download of history for every shown chart">⬇ Re-download View</button>
      <button class="btn btn-load" id="btnUnhide" onclick="unhideAll()" title="Show every stock row you hid">👁 Show hidden (0)</button>
    </div>
    <div class="sep"></div>
    <div class="sort-wrap mini" title="Hide a whole timeframe column. A hidden column is not fetched or updated until you show it again.">
      <button class="btn btn-hidecol" id="btnHide5m" onclick="toggleCol('5m')">🙈 Hide 5m column</button>
      <button class="btn btn-hidecol" id="btnHide1d" onclick="toggleCol('1d')">🙈 Hide 1D column</button>
    </div>
    <div class="sep"></div>
    <button class="btn btn-hidebar mini" id="btnToggleBar" onclick="toggleTopExtra()" title="Hide / show the other controls (Fetch 5m / 1D / 1D Fyers, Alert, both EMA boxes, pane / canvas sizes)">▲ Hide controls</button>
    <div class="h-ctrl" id="rCtrl" title="Height of this top row. You can also drag the handle right below this row. Double-click the handle = auto height.">
      <label>Top row</label>
      <button class="step-btn" onclick="stepRowH(-20)">−</button>
      <span class="size-val" id="val-row-h">auto</span>
      <button class="step-btn" onclick="stepRowH(20)">+</button>
    </div>
    <div class="h-ctrl" id="hCtrl" title="Height of the controls panel. You can also drag the handle at the bottom edge of this bar. Double-click the handle = auto height.">
      <label>Controls</label>
      <button class="step-btn" onclick="stepExtraH(-20)">−</button>
      <span class="size-val" id="val-extra-h">auto</span>
      <button class="step-btn" onclick="stepExtraH(20)">+</button>
    </div>
    <span id="statusBadge">—</span>
  </div>
  </div>

  <div id="rowResizer" title="Drag to change the top row height · double-click = auto"></div>

  <!-- HIDEABLE PANEL -->
  <div id="topExtra">
    <div class="sort-wrap" title="Switch data fetching ON / OFF per timeframe. When OFF, nothing is downloaded or updated for that timeframe (no auto refresh, no manual refresh, no screening).">
      <label style="color:#34d399;font-weight:700">Fetch:</label>
      <button class="btn btn-fetch" id="btnFetch5m" onclick="toggleFetch('5m')">Fetch 5m</button>
      <button class="btn btn-fetch" id="btnFetch1d" onclick="toggleFetch('1d')">Fetch 1D</button>
      <button class="btn btn-fyers1d" id="btnFyers1d" onclick="fetch1dFyers()" title="ONE-TIME download of the 1D history for every shown chart from Fyers (Yahoo only if Fyers fails). Uses the same Fyers time delay (FYERS_SLEEP) as the 5m charts, so it can take a while.">⬇ 1D Fyers</button>
    </div>
    <div class="sep"></div>

    <div class="sort-wrap mini" title="Banner alert at the top when a stock's price rises by at least X % within the last N candles of the 5m chart (live candles only; hidden rows are not checked).">
      <button class="btn btn-global" id="btnAlert" onclick="toggleAlert()">🔔 Alert ON</button>
      <label>Up ≥</label>
      <input id="alertPct" type="number" min="0.1" max="50" step="0.1" value="2"/>
      <label>% in</label>
      <input id="alertCandles" type="number" min="1" max="20" step="1" value="3"/>
      <label>candles</label>
    </div>
    <div class="sep"></div>

    <div class="sort-wrap" title="Live-configurable EMA drawn on every 5m + 1D chart (white, thick). Also used by the 'Above EMA' filter on the 5m chart.">
      <span class="ema-swatch" style="background:#ffffff;height:3px"></span>
      <label style="color:#ffffff;font-weight:700">EMA:</label>
      <label>Length</label>
      <input id="boxEmaLen" type="number" min="1" max="500" step="1" value="50"/>
      <label>Source</label>
      <select id="boxEmaSrc">
        <option value="c">Close</option>
        <option value="o">Open</option>
        <option value="h">High</option>
        <option value="l" selected>Low</option>
      </select>
    </div>
    <div class="sep"></div>

    <div class="sort-wrap" title="One extra EMA line (sky blue) on every chart. Change length or source and the charts redraw instantly. 10 / 20 EMA are always shown.">
      <span class="ema-swatch"></span>
      <label style="color:#38bdf8;font-weight:700">Custom EMA:</label>
      <label>Length</label>
      <input id="customEmaLen" type="number" min="1" max="500" step="1" value="200"/>
      <label>Source</label>
      <select id="customEmaSrc">
        <option value="c">Close</option>
        <option value="o">Open</option>
        <option value="h">High</option>
        <option value="l" selected>Low</option>
      </select>
    </div>

    <!-- PANE / GAP / CANVAS SIZE CONTROLS -->
    <div id="sizeBar">
      <div class="tf-size-group">
        <span class="tf-size-label" style="color:#fbbf24">Left</span>
        <div class="size-ctrl"><label>Pane Width</label>
          <button class="step-btn" onclick="stepInfoW(-20)">−</button>
          <span class="size-val" id="val-info-w">230px</span>
          <button class="step-btn" onclick="stepInfoW(20)">+</button></div>
        <span style="color:var(--muted);font-size:10px">or drag the handle at the right edge of the “Stock” header</span>
      </div>
      <div class="tf-size-group" title="Empty space between the 5 Min and the 1 Day chart. Put the mouse here and use the wheel to scroll the page without zooming a chart.">
        <span class="tf-size-label" style="color:#a78bfa">Gap</span>
        <div class="size-ctrl"><label>after 5m</label>
          <button class="step-btn" onclick="stepGap(-10)">−</button>
          <span class="size-val" id="val-gap">40px</span>
          <button class="step-btn" onclick="stepGap(10)">+</button></div>
      </div>
      <div class="tf-size-group">
        <span class="tf-size-label" style="color:#f472b6">5m</span>
        <div class="size-ctrl"><label>Canvas Width</label>
          <button class="step-btn" onclick="stepSize('5m','width',-40)">−</button>
          <span class="size-val" id="val-5m-width">820px</span>
          <button class="step-btn" onclick="stepSize('5m','width',40)">+</button></div>
        <div class="size-ctrl"><label>Canvas Height</label>
          <button class="step-btn" onclick="stepSize('5m','h',-30)">−</button>
          <span class="size-val" id="val-5m-h">500px</span>
          <button class="step-btn" onclick="stepSize('5m','h',30)">+</button></div>
        <button class="btn-sm" onclick="applyAll('5m')">Apply to all 5m</button>
      </div>
      <div class="tf-size-group">
        <span class="tf-size-label" style="color:#34d399">1D</span>
        <div class="size-ctrl"><label>Canvas Width</label>
          <button class="step-btn" onclick="stepSize('1d','width',-40)">−</button>
          <span class="size-val" id="val-1d-width">820px</span>
          <button class="step-btn" onclick="stepSize('1d','width',40)">+</button></div>
        <div class="size-ctrl"><label>Canvas Height</label>
          <button class="step-btn" onclick="stepSize('1d','h',-30)">−</button>
          <span class="size-val" id="val-1d-h">500px</span>
          <button class="step-btn" onclick="stepSize('1d','h',30)">+</button></div>
        <button class="btn-sm" onclick="applyAll('1d')">Apply to all 1D</button>
      </div>
    </div>
  </div>

  <div id="tbResizer" title="Drag to change the controls panel height · double-click = auto"></div>
</div>

<div id="colHeader">
  <div class="ch-info">Stock<div class="info-resizer" id="infoResizer" title="Drag to change the left pane width"></div></div>
  <div class="ch-tf" id="chtf-5m" style="width:835px">5 Min · Live (5+ trading days)</div>
  <div class="ch-gap" id="chgap"></div>
  <div class="ch-tf" id="chtf-1d" style="width:834px">1 Day · Live</div>
</div>

</div><!-- /stickyHead -->

<div id="stockTable"></div>
<div id="emptyMsg">No charts match your search / filters.</div>
<div id="moreWrap" style="display:none">
  <button class="btn btn-load" id="btnMore" onclick="viewMore()">⬇ View more</button>
  <span id="moreInfo"></span>
</div>

<script>
const ENTRIES = {{ entries | tojson }};
const TF_LIST = ['5m','1d'];
const TF_NAME = { '5m': '5 Min', '1d': '1 Day' };
const PAGE_SIZE = 50;
const SCREEN_FRESH_MS = 30000;
const entryMap = {};
const eventsByName = {};
ENTRIES.forEach(e => { entryMap[e.id] = e; (eventsByName[e.name] = eventsByName[e.name] || []).push(e); });
const UNIQUE = [];
(function () { const seen = new Set(); ENTRIES.forEach(e => { if (!seen.has(e.name)) { seen.add(e.name); UNIQUE.push(e); } }); })();

const CUSTOM_EMA_COLOR = '#38bdf8';
const SRC_LABEL = { c: 'Close', o: 'Open', h: 'High', l: 'Low' };
const customEma = { len: 200, src: 'l' };      // blue line  : EMA 200 Low
const boxEma    = { len: 50,  src: 'l' };      // white line : EMA 50  Low
const live = { on: true, secs: 10 };
const FETCH_DEFAULTS = {{ fetch_defaults | tojson }};
const fetchCfg = { '5m': !!FETCH_DEFAULTS['5m'], '1d': !!FETCH_DEFAULTS['1d'] };
const colHidden = { '5m': false, '1d': false };
const alertCfg = { on: true, pct: 2, n: 3 };
const ALERT_COOLDOWN_MS = 15 * 60 * 1000;
const ALERT_SHOW_MS = 30 * 1000;
let infoW = 230;
let gapW = 40;
let extraHidden = false;
let extraH = null;
let rowH = null;
try {
  // new storage keys (…2) so older saved EMA values (42 / 50 Close) do not override the new defaults 200 Low / 50 Low
  const saved = JSON.parse(localStorage.getItem('customEma2') || 'null');
  if (saved && saved.len >= 1 && saved.len <= 500 && SRC_LABEL[saved.src]) { customEma.len = Math.round(saved.len); customEma.src = saved.src; }
  const sb = JSON.parse(localStorage.getItem('boxEma2') || 'null');
  if (sb && sb.len >= 1 && sb.len <= 500) { boxEma.len = Math.round(sb.len); if (SRC_LABEL[sb.src]) boxEma.src = sb.src; }
  const sl = JSON.parse(localStorage.getItem('liveCfg') || 'null');
  if (sl && sl.secs >= 1 && sl.secs <= 3600) live.secs = Math.round(sl.secs);
  const sa = JSON.parse(localStorage.getItem('alertCfg') || 'null');
  if (sa) {
    if (typeof sa.on === 'boolean') alertCfg.on = sa.on;
    if (sa.pct >= 0.1 && sa.pct <= 50) alertCfg.pct = Number(sa.pct);
    if (sa.n >= 1 && sa.n <= 20) alertCfg.n = Math.round(sa.n);
  }
  const iw = Number(localStorage.getItem('infoW'));
  if (iw >= 160 && iw <= 700) infoW = Math.round(iw);
  const gwRaw = localStorage.getItem('gapW');
  if (gwRaw !== null && Number(gwRaw) >= 0 && Number(gwRaw) <= 300) gapW = Math.round(Number(gwRaw));
  extraHidden = localStorage.getItem('tbHidden') === '1';
  const eh = localStorage.getItem('tbExtraH');
  if (eh !== null && Number(eh) >= 30 && Number(eh) <= 600) extraH = Math.round(Number(eh));
  const rh = localStorage.getItem('tbRowH');
  if (rh !== null && Number(rh) >= 30 && Number(rh) <= 600) rowH = Math.round(Number(rh));
  const ch = JSON.parse(localStorage.getItem('colHidden') || 'null');
  if (ch) { colHidden['5m'] = !!ch['5m']; colHidden['1d'] = !!ch['1d']; }
} catch (err) {}
document.getElementById('customEmaLen').value = customEma.len;
document.getElementById('customEmaSrc').value = customEma.src;
document.getElementById('boxEmaLen').value = boxEma.len;
document.getElementById('boxEmaSrc').value = boxEma.src;
document.getElementById('refreshSecs').value = live.secs;
document.getElementById('alertPct').value = alertCfg.pct;
document.getElementById('alertCandles').value = alertCfg.n;

let hiddenSet = new Set();
try { hiddenSet = new Set(JSON.parse(localStorage.getItem('hiddenRows') || '[]')); } catch (err) {}
function hkey(id) { const e = entryMap[id]; return `${e.name}|${e.acc}`; }
function isHidden(id) { return hiddenSet.has(hkey(id)); }
function saveHidden() { try { localStorage.setItem('hiddenRows', JSON.stringify([...hiddenSet])); } catch (err) {} updateHiddenCount(); }
function updateHiddenCount() {
  document.getElementById('btnUnhide').textContent = `👁 Show hidden (${hiddenSet.size})`;
}

const chartData = {};
const fundMap   = {};
const chartReg  = {};
const inView    = new Set();
let filterMode = 'all', sortMode = 'az';
let searchTerms = [];
let viewList = [];
let shownCount = 0;
let screenDone = false, screenPromise = null;
let screenAt = 0, screenKey = '';

// default canvas for both timeframes: 820 x 500
const sizeState = { '5m': { width:820, h:500 }, '1d': { width:820, h:500 } };

function setStatus(msg) { const el = document.getElementById('statusBadge'); el.textContent = msg; el.title = msg; }
function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }
function shownEntries() { return viewList.slice(0, shownCount); }
function hms() { return new Date().toTimeString().slice(0, 8); }
function dateOf(t) { return typeof t === 'number' ? new Date(t * 1000).toISOString().slice(0, 10) : t; }
function fmtCandle(t) { return typeof t === 'number' ? new Date(t * 1000).toISOString().slice(5, 16).replace('T', ' ') : t; }

// ── Top bar: hide / show the controls panel + adjustable heights (top row AND controls panel) ──
function applyTopExtra() {
  const box = document.getElementById('topExtra');
  const btn = document.getElementById('btnToggleBar');
  const rz  = document.getElementById('tbResizer');
  const hc  = document.getElementById('hCtrl');
  box.classList.toggle('collapsed', extraHidden);
  rz.classList.toggle('off', extraHidden);
  hc.style.display = extraHidden ? 'none' : 'flex';
  btn.textContent = extraHidden ? '▼ Show controls' : '▲ Hide controls';
  if (extraH == null) { box.style.height = ''; box.style.maxHeight = ''; }
  else { box.style.height = extraH + 'px'; box.style.maxHeight = ''; }
  document.getElementById('val-extra-h').textContent = extraH == null ? 'auto' : extraH + 'px';
}
function toggleTopExtra() {
  extraHidden = !extraHidden;
  try { localStorage.setItem('tbHidden', extraHidden ? '1' : '0'); } catch (err) {}
  applyTopExtra();
}
function setExtraH(px) {
  if (px == null) {
    extraH = null;
    try { localStorage.removeItem('tbExtraH'); } catch (err) {}
  } else {
    extraH = Math.max(30, Math.min(600, Math.round(px)));
    try { localStorage.setItem('tbExtraH', String(extraH)); } catch (err) {}
  }
  applyTopExtra();
}
function stepExtraH(d) {
  const box = document.getElementById('topExtra');
  const base = extraH != null ? extraH : box.offsetHeight;
  setExtraH(base + d);
}

// top row height
function applyRowH() {
  const box = document.getElementById('mainRow');
  box.style.height = rowH == null ? '' : rowH + 'px';
  document.getElementById('val-row-h').textContent = rowH == null ? 'auto' : rowH + 'px';
}
function setRowH(px) {
  if (px == null) {
    rowH = null;
    try { localStorage.removeItem('tbRowH'); } catch (err) {}
  } else {
    rowH = Math.max(30, Math.min(600, Math.round(px)));
    try { localStorage.setItem('tbRowH', String(rowH)); } catch (err) {}
  }
  applyRowH();
}
function stepRowH(d) {
  const box = document.getElementById('mainRow');
  const base = rowH != null ? rowH : box.offsetHeight;
  setRowH(base + d);
}

function makeVResizer(handleId, boxId, getH, setH) {
  const h = document.getElementById(handleId);
  const box = document.getElementById(boxId);
  let startY = 0, startH = 0, dragging = false;
  h.addEventListener('pointerdown', ev => {
    dragging = true; startY = ev.clientY; startH = box.offsetHeight;
    h.setPointerCapture(ev.pointerId); h.classList.add('drag'); document.body.classList.add('resizing-v');
    ev.preventDefault();
  });
  h.addEventListener('pointermove', ev => { if (dragging) setH(startH + (ev.clientY - startY)); });
  const stop = ev => {
    if (!dragging) return;
    dragging = false; h.classList.remove('drag'); document.body.classList.remove('resizing-v');
    try { h.releasePointerCapture(ev.pointerId); } catch (err) {}
  };
  h.addEventListener('pointerup', stop);
  h.addEventListener('pointercancel', stop);
  h.addEventListener('dblclick', () => setH(null));
}
makeVResizer('tbResizer', 'topExtra', null, setExtraH);
makeVResizer('rowResizer', 'mainRow', null, setRowH);

function syncHeader() {
  const h5 = document.getElementById('chtf-5m'), h1 = document.getElementById('chtf-1d');
  if (h5) h5.style.width = (sizeState['5m'].width + 15) + 'px';
  if (h1) h1.style.width = (sizeState['1d'].width + 14) + 'px';
  const w5 = colHidden['5m'] ? 0 : (sizeState['5m'].width + 15);
  const w1 = colHidden['1d'] ? 0 : (sizeState['1d'].width + 14);
  const gp = (colHidden['5m'] || colHidden['1d']) ? 0 : gapW;
  // never narrower than 1000px, so the top bar stays usable even when both columns are hidden
  const total = Math.max(1000, infoW + w5 + gp + w1);
  document.documentElement.style.setProperty('--table-w', total + 'px');
}

// ── Hide / show a whole timeframe column ──
function applyColVis() {
  document.body.classList.toggle('hide-5m', colHidden['5m']);
  document.body.classList.toggle('hide-1d', colHidden['1d']);
  for (const tf of TF_LIST) {
    const b = document.getElementById('btnHide' + tf);
    if (!b) continue;
    b.textContent = colHidden[tf] ? `👁 Show ${FETCH_LABEL[tf]} column` : `🙈 Hide ${FETCH_LABEL[tf]} column`;
    b.classList.toggle('is-hidden', colHidden[tf]);
  }
  syncHeader();
}
async function toggleCol(tf) {
  colHidden[tf] = !colHidden[tf];
  try { localStorage.setItem('colHidden', JSON.stringify(colHidden)); } catch (err) {}
  applyColVis();
  if (colHidden[tf]) { setStatus(`🙈 ${TF_NAME[tf]} column hidden — it is not fetched or updated until you show it again`); return; }
  for (const key of Object.keys(chartReg)) {          // charts drawn while hidden: give them their size back
    const [idStr, t] = key.split('_');
    if (t === tf) { try { chartReg[key].chart.resize(sizeState[tf].width, sizeState[tf].h); } catch (err) {} }
  }
  const jobs = collectJobs(shownEntries(), { inViewOnly: true, blankOrCached: true, onlyTf: tf });
  if (!jobs.length) { setStatus(`👁 ${TF_NAME[tf]} column shown`); return; }
  setStatus(`👁 ${TF_NAME[tf]} column shown — loading ${jobs.length} chart feed(s)…`);
  let ok = 0;
  await runPool(jobs, 6, async j => { if (await refreshJob(j)) ok++; });
  setStatus(`👁 ${TF_NAME[tf]} column shown ✓ ${hms()} — ${ok}/${jobs.length} feeds loaded`);
}

function stepSize(tf, dim, delta) {
  if (dim === 'width') {
    sizeState[tf].width = Math.max(300, Math.min(3000, sizeState[tf].width + delta));
    document.getElementById(`val-${tf}-width`).textContent = sizeState[tf].width + 'px';
  } else {
    sizeState[tf].h = Math.max(120, Math.min(1200, sizeState[tf].h + delta));
    document.getElementById(`val-${tf}-h`).textContent = sizeState[tf].h + 'px';
  }
}

function applyAll(tf) {
  for (const e of shownEntries()) {
    if (isHidden(e.id)) continue;
    const container = document.getElementById(`chartdiv-${e.id}-${tf}`);
    if (container) { container.style.width = sizeState[tf].width + 'px'; container.style.height = sizeState[tf].h + 'px'; }
    const reg = chartReg[`${e.id}_${tf}`];
    if (reg) { reg.chart.resize(sizeState[tf].width, sizeState[tf].h); }
  }
  syncHeader();
  setStatus(`Applied canvas size to all visible ${tf} charts`);
}

function setInfoW(px) {
  infoW = Math.max(160, Math.min(700, Math.round(px)));
  document.documentElement.style.setProperty('--info-w', infoW + 'px');
  document.getElementById('val-info-w').textContent = infoW + 'px';
  try { localStorage.setItem('infoW', String(infoW)); } catch (err) {}
  syncHeader();
}
function stepInfoW(d) { setInfoW(infoW + d); }

function setGapW(px) {
  gapW = Math.max(0, Math.min(300, Math.round(px)));
  document.documentElement.style.setProperty('--gap-w', gapW + 'px');
  const v = document.getElementById('val-gap'); if (v) v.textContent = gapW + 'px';
  try { localStorage.setItem('gapW', String(gapW)); } catch (err) {}
  syncHeader();
}
function stepGap(d) { setGapW(gapW + d); }

(function initResizer() {
  const h = document.getElementById('infoResizer');
  let startX = 0, startW = 0, dragging = false;
  h.addEventListener('pointerdown', ev => {
    dragging = true; startX = ev.clientX; startW = infoW;
    h.setPointerCapture(ev.pointerId); h.classList.add('drag'); document.body.classList.add('resizing');
    ev.preventDefault();
  });
  h.addEventListener('pointermove', ev => { if (dragging) setInfoW(startW + (ev.clientX - startX)); });
  const stop = ev => {
    if (!dragging) return;
    dragging = false; h.classList.remove('drag'); document.body.classList.remove('resizing');
    try { h.releasePointerCapture(ev.pointerId); } catch (err) {}
  };
  h.addEventListener('pointerup', stop);
  h.addEventListener('pointercancel', stop);
})();

function makeStockLinks(name) {
  const screenerUrl = `https://www.screener.in/company/${name}/consolidated/`;
  const tvUrl       = `https://in.tradingview.com/symbols/NSE-${name}/`;
  return `
    <div class="stock-links">
      <a class="stock-link link-screener" href="${screenerUrl}" target="_blank" rel="noopener">📊 Screener</a>
      <a class="stock-link link-tv" href="${tvUrl}" target="_blank" rel="noopener">📈 TV</a>
    </div>`;
}

function setActiveEvent(id, evId) {
  const list = document.getElementById(`evlist-${id}`);
  if (!list) return;
  let active = null;
  list.querySelectorAll('.ev-item').forEach(el => {
    const on = +el.dataset.evid === evId;
    el.classList.toggle('current', on);
    if (on) active = el;
  });
  if (active) {
    if (active.offsetTop < list.scrollTop || active.offsetTop + active.offsetHeight > list.scrollTop + list.clientHeight)
      list.scrollTop = Math.max(0, active.offsetTop - 4);
  }
}
function fitEventList(id) {
  const list = document.getElementById(`evlist-${id}`);
  if (!list) return;
  const items = list.querySelectorAll('.ev-item');
  if (items.length <= 5) { list.style.maxHeight = ''; return; }
  const last = items[4];
  list.style.maxHeight = (last.offsetTop + last.offsetHeight + 2) + 'px';
}
function eventItemHTML(ev) {
  return `<div class="ev-item" data-evid="${ev.id}">
    <div class="ev-dates">
      <span><span class="ev-lbl">CM:</span> ${ev.cm || '—'}</span>
      <span><span class="ev-lbl">Acc:</span> <span class="ev-acc">${ev.acc || '—'}</span></span>
    </div>
    <div class="ev-badges">${tradeBadge(ev.trade)}${moveBadge(ev.updown)}</div>
  </div>`;
}

async function fetchAllFundamentals() {
  try {
    const r = await fetch('/api/fundamentals_all');
    const d = await r.json();
    for (const [name, data] of Object.entries(d)) {
      if (data.error) continue;
      fundMap[name] = data;
    }
  } catch(e) {}
}

function renderFundamentals(id, d) {
  const el = document.getElementById(`fund-unified-${id}`);
  if (!el) return;
  const signal = d.signal || '—';
  const signalColor = {'Strong':'#4ade80','Moderate':'#facc15','Weak':'#fb923c','Avoid':'#f87171'}[signal] || '#9ca3af';
  const signalBg    = {'Strong':'#0f3320','Moderate':'#332b05','Weak':'#3a1f05','Avoid':'#3a1414'}[signal] || '#1a1a1a';
  const bdMap = {};
  (d.breakdown || []).forEach(b => { bdMap[b.metric] = b; });
  function verdict(metric) {
    const b = bdMap[metric]; if (!b) return '';
    const m = b.display.match(/(✅|⚠|❌|➖)\s*.+$/); return m ? ' ' + m[0] : '';
  }
  function fmtGrowth(g) { return g == null ? '' : ` (${g > 0 ? '+' : ''}${g}% YoY)`; }
  function row(label, val) {
    if (val == null || val === '—') return '';
    return `<div style="display:flex;gap:3px;align-items:baseline;font-size:9px;line-height:1.5">
      <span style="color:#9ca3af;font-weight:600;min-width:52px;flex-shrink:0">${label}</span>
      <span style="color:#e5e7eb;font-weight:500;word-break:break-word">${val}</span>
    </div>`;
  }
  const peVal   = d.pe   != null ? `${Number(d.pe).toFixed(1)}x${verdict('PE')}`   : null;
  const pbVal   = d.pb   != null ? `${Number(d.pb).toFixed(1)}x${verdict('PB')}`   : null;
  const pegVal  = d.peg  != null ? `${Number(d.peg).toFixed(2)}${d.peg_calculated ? ' ~est' : ''}${verdict('PEG')}` : null;
  const roeVal  = d.roe  != null ? `${d.roe}%${verdict('ROE')}`                    : null;
  const deVal   = d.de   != null ? `${Number(d.de).toFixed(2)}x${verdict('D/E')}`  : null;
  const marginVal = d.pm != null ? `${d.pm}%${verdict('Margin')}`                  : null;
  const patVal = d.pat_cr != null ? `₹${d.pat_cr}Cr${fmtGrowth(d.pat_growth ?? null)}${verdict('PAT Growth') || verdict('PAT (Qtr)')}` : null;
  const revVal = d.rev_cr != null ? `₹${d.rev_cr}Cr${fmtGrowth(d.rev_growth ?? null)}${verdict('Rev Growth') || verdict('Revenue')}` : null;
  const epsVal = d.eps_trend_signal && d.eps_trend_signal !== 'Insufficient Data'
    ? `${d.eps_trend_signal}${d.eps_cagr != null ? ` (${d.eps_cagr}% CAGR)` : ''}${verdict('EPS Trend')}` : null;
  const epsHistStr = (d.eps_history || []).map(e => `${e.year}:₹${e.eps}`).join(' → ');
  el.innerHTML = `
    <div style="font-size:10px;font-weight:700;padding:2px 8px;border-radius:10px;
      background:${signalBg};color:${signalColor};border:1px solid ${signalColor}40;
      display:inline-block;margin-bottom:3px">
      ${signal} (${d.score > 0 ? '+' : ''}${d.score})
    </div>
    ${row('MCap', d.mcap || null)}${row('PE', peVal)}${row('PB', pbVal)}${row('PEG', pegVal)}
    ${row('ROE', roeVal)}${row('D/E', deVal)}${row('PAT Qtr', patVal)}${row('Revenue', revVal)}
    ${row('EPS Trend', epsVal)}${row('EPS History', epsHistStr || null)}${row('Margin', marginVal)}`;
}

function tradeBadge(t) {
  if (!t) return '';
  let color = '#9ca3af', bg = '#1a1a1a', border = '#2a2a2a';
  if (t === 'TG Hit')      { color = '#4ade80'; bg = '#0f3320'; border = '#166534'; }
  else if (t === 'SL Hit') { color = '#f87171'; bg = '#3a1414'; border = '#7f1d1d'; }
  return `<span style="font-size:9px;font-weight:700;padding:0 5px;border-radius:3px;color:${color};background:${bg};border:1px solid ${border};white-space:nowrap">${t}</span>`;
}
function classifyMove(v) {
  const s = (v || '').toLowerCase().trim();
  if (!s) return '';
  if (s.startsWith('up')) return 'up';
  if (s.startsWith('down')) {
    if (s.includes('not recovered')) return 'down_not_recovered';
    if (s.includes('recover'))       return 'down_recovered';
    return 'down_other';
  }
  return '';
}
function moveBadge(v) {
  const c = classifyMove(v);
  if (!c) return '';
  let color = '#9ca3af', bg = '#1a1a1a', border = '#2a2a2a';
  if (c === 'up')                      { color = '#4ade80'; bg = '#0f3320'; border = '#166534'; }
  else if (c === 'down_not_recovered') { color = '#f87171'; bg = '#3a1414'; border = '#7f1d1d'; }
  else if (c === 'down_recovered')     { color = '#fbbf24'; bg = '#332405'; border = '#5c4008'; }
  else if (c === 'down_other')         { color = '#fb923c'; bg = '#3a1f05'; border = '#7c2d12'; }
  return `<span style="font-size:9px;font-weight:700;padding:0 5px;border-radius:3px;color:${color};background:${bg};border:1px solid ${border};white-space:nowrap">${v}</span>`;
}

const FETCH_LABEL = { '5m': '5m', '1d': '1D' };
function fetchOffMsg(tf) { return `⏸ ${TF_NAME[tf]} fetch is OFF — click “Fetch ${FETCH_LABEL[tf]}” in the controls panel to load it`; }
function updateFetchUI() {
  for (const tf of TF_LIST) {
    const b = document.getElementById('btnFetch' + tf);
    if (!b) continue;
    b.className = 'btn btn-fetch' + (fetchCfg[tf] ? ' on' : '');
    b.textContent = `${fetchCfg[tf] ? '⬇' : '⏸'} Fetch ${FETCH_LABEL[tf]}: ${fetchCfg[tf] ? 'ON' : 'OFF'}`;
  }
}
function syncFetchPlaceholders(tf) {
  const on = fetchCfg[tf];
  for (const e of shownEntries()) {
    if (isHidden(e.id)) continue;
    const has = !!chartReg[`${e.id}_${tf}`];
    if (!on) {
      if (!has) showPending(e.id, tf, fetchOffMsg(tf));
      setStamp(e.id, tf, 'off', '⏸ off', `Fetch ${FETCH_LABEL[tf]} is OFF - nothing is downloaded or updated (chart keeps its last data)`);
    } else if (has) {
      setStamp(e.id, tf, 'off', '💾 old data', 'Showing last data - waiting for the next refresh');
    } else {
      showPending(e.id, tf, 'Loading…');
      setStamp(e.id, tf, '', '🕒 waiting…', '');
    }
  }
}
async function toggleFetch(tf) {
  fetchCfg[tf] = !fetchCfg[tf];
  updateFetchUI();
  syncFetchPlaceholders(tf);
  if (!fetchCfg[tf]) { setStatus(`⏸ Fetch ${FETCH_LABEL[tf]} OFF — no ${FETCH_LABEL[tf]} data is downloaded or updated`); return; }
  const jobs = collectJobs(shownEntries(), { inViewOnly: true, blankOrCached: true, onlyTf: tf });
  setStatus(`▶ Fetch ${FETCH_LABEL[tf]} ON — loading ${jobs.length} chart feed(s)…`);
  let ok = 0;
  await runPool(jobs, 6, async j => { if (await refreshJob(j)) ok++; });
  setStatus(`Fetch ${FETCH_LABEL[tf]} ON ✓ ${hms()} — ${ok}/${jobs.length} feeds loaded`);
  if (!screenDone || needsScreenView()) rescreen().then(() => { updateShownQuotes(); if (needsScreenView()) refreshView(false); });
}

// ── "1D Fyers": ONE-TIME 1D history download from Fyers for every shown chart (server applies the same FYERS_SLEEP delay as 5m) ──
let fy1dRunning = false;
async function fetch1dFyers() {
  if (fy1dRunning) { setStatus('1D Fyers download is already running…'); return; }
  const jobs = collectJobs(shownEntries(), { onlyTf: '1d', force: true });
  if (!jobs.length) { setStatus('1D Fyers: no visible charts to download'); return; }
  fy1dRunning = true;
  const btn = document.getElementById('btnFyers1d');
  btn.classList.add('loading');
  let done = 0, ok = 0, fy = 0, yh = 0;
  try {
    setStatus(`⬇ 1D Fyers: 0/${jobs.length} (Fyers delay applies, this takes a while)…`);
    await runPool(jobs, 4, async j => {
      if (await refreshJob(j, true, null, 'fyers')) ok++;
      const d = chartData[`${j.name}_1d`];
      if (d && d.source === 'Fyers') fy++; else if (d && d.source === 'Yahoo') yh++;
      done++;
      setStatus(`⬇ 1D Fyers: ${done}/${jobs.length} · Fyers ${fy} · Yahoo fallback ${yh}…`);
    });
    setStatus(`1D Fyers done ✓ ${hms()} — ${ok}/${jobs.length} loaded · Fyers ${fy} · Yahoo fallback ${yh}`);
  } finally { fy1dRunning = false; btn.classList.remove('loading'); }
}

const REFRESH_TITLE = 'Refresh this chart now. Shift+click = full re-download of history';

function chartCell(e, tf) {
  const id = e.id;
  const cell = document.createElement('div');
  cell.className = 'chart-cell'; cell.id = `cell-${id}-${tf}`;
  cell.dataset.tf = tf;
  cell.innerHTML = `
    <div class="cell-label">
      <span class="cell-title">
        <span id="stdir-${id}-${tf}" class="st-dir"></span>
        <span>${TF_NAME[tf]}<span class="cur-info" id="cur-${id}-${tf}"></span></span>
      </span>
      <div class="cell-label-btns">
        <span class="upd ${fetchCfg[tf] ? '' : 'off'}" id="upd-${id}-${tf}">${fetchCfg[tf] ? '🕒 waiting…' : '⏸ off'}</span>
        <button class="btn-sm btn-refresh" data-refresh="${id}-${tf}" onclick="refreshChart(${id},'${tf}',event)" title="${REFRESH_TITLE}">↻</button>
      </div>
    </div>
    <div class="chart-wrap" id="chartdiv-${id}-${tf}" style="width:${sizeState[tf].width}px;height:${sizeState[tf].h}px">
      <div class="chart-pending" style="width:100%;height:100%">${fetchCfg[tf] ? 'Loading…' : fetchOffMsg(tf)}</div>
    </div>`;
  return cell;
}

function buildRow(e) {
  const id = e.id;
  const row = document.createElement('div');
  row.id = `row-${id}`;
  row.dataset.id = id;

  const ltpTxt = e.ltp != null ? '₹' + Number(e.ltp).toFixed(2) : '—';
  const pch = e.pchange;
  const chgTxt = pch != null ? `${pch >= 0 ? '+' : ''}${pch.toFixed(2)}%` : '—';
  const chgCls = pch != null ? (pch >= 0 ? 'chg-up' : 'chg-dn') : '';
  const volTxt = e.ltp != null ? 'Vol: ' + (e.vol || 0).toLocaleString() : '';

  if (isHidden(id)) {
    row.className = 'stock-row row-hidden';
    row.innerHTML = `
      <div class="info-strip" id="info-${id}">
        <div class="info-top">
          <div class="info-name">${e.name}</div>
          <button class="btn-sm btn-show-row" onclick="toggleRowHide(${id})" title="Show this stock row again">👁 Show</button>
        </div>
        <div class="info-ltp" id="ltp-${id}">${ltpTxt}</div>
        <div class="info-chg ${chgCls}" id="chg-${id}">${chgTxt}</div>
        <div class="info-vol" id="vol-${id}">${volTxt}</div>
      </div>
      <div class="hidden-note">🙈 ${e.name} (accepted ${e.acc}) hidden — 5m + 1D charts are not loading or updating</div>`;
    return row;
  }

  row.className = 'stock-row';
  row.innerHTML = `
    <div class="info-strip" id="info-${id}">
      <div class="info-top">
        <div class="info-name">${e.name}</div>
        <button class="btn-sm btn-hide-row" onclick="toggleRowHide(${id})" title="Hide this whole stock row (both charts stop updating)">🙈 Hide</button>
      </div>
      <div class="pattern-badge" id="pattern-${id}" style="${e.pattern ? 'display:block' : ''}">${e.pattern || ''}</div>
      <div class="info-ltp" id="ltp-${id}">${ltpTxt}</div>
      <div class="info-chg ${chgCls}" id="chg-${id}">${chgTxt}</div>
      <div class="info-vol" id="vol-${id}">${volTxt}</div>
      ${makeStockLinks(e.name)}
      <div class="ev-wrap">
        <div class="ev-title">📅 Events (${(eventsByName[e.name] || []).filter(x => x.cm || x.acc).length})</div>
        <div class="ev-list" id="evlist-${id}">
          ${(eventsByName[e.name] || []).filter(x => x.cm || x.acc).map(eventItemHTML).join('') || '<div class="news-loading">No events</div>'}
        </div>
      </div>
      <div class="fund-header"><span class="fund-header-label">📊 Fundamentals</span></div>
      <div id="fund-unified-${id}" style="margin-top:3px;font-size:9px;line-height:1.5;color:#e5e7eb;">
        <div class="news-loading">No cached fundamentals</div>
      </div>
    </div>`;
  for (const tf of TF_LIST) {
    row.appendChild(chartCell(e, tf));
    if (tf === '5m') {
      const g = document.createElement('div');
      g.className = 'col-gap';
      g.title = 'Scroll here to move the page up / down without zooming a chart';
      row.appendChild(g);
    }
  }
  return row;
}

function disposeChart(key) {
  const reg = chartReg[key];
  if (reg && reg.chart) { try { reg.chart.remove(); } catch(e) {} }
  delete chartReg[key];
}
function showPending(id, tf, msg) {
  const c = document.getElementById(`chartdiv-${id}-${tf}`);
  if (c) c.innerHTML = `<div class="chart-pending" style="width:100%;height:100%">${msg}</div>`;
}

function calcEMA(vals, span) {
  const k = 2 / (span + 1);
  let e = null;
  return vals.map((v, i) => {
    e = e === null ? v : v * k + e * (1 - k);
    return i >= span - 1 ? +e.toFixed(2) : null;
  });
}

function calcPivots(d, tf) {
  const T = d.times, n = T.length; if (n < 2) return null;
  const keyOf = t => { const s = dateOf(t);
    return tf === '1d' ? (+s.slice(0,4)) * 12 + (+s.slice(5,7))
                       : (+s.slice(0,4)) * 10000 + (+s.slice(5,7)) * 100 + (+s.slice(8,10)); };
  const keys = T.map(keyOf);
  const cur = keys[n - 1];
  let best = -1;
  for (let i = 0; i < n; i++) if (keys[i] < cur && keys[i] > best) best = keys[i];
  if (best < 0) return null;
  let H = -Infinity, L = Infinity, Cl = null;
  for (let i = 0; i < n; i++) {
    if (keys[i] === best) { H = Math.max(H, d.h[i]); L = Math.min(L, d.l[i]); Cl = d.c[i]; }
  }
  const PP = (H + L + Cl) / 3, diff = H - L;
  return { PP, R1:PP+0.382*diff, R2:PP+0.618*diff, R3:PP+1.0*diff, S1:PP-0.382*diff, S2:PP-0.618*diff, S3:PP-1.0*diff };
}

class SessionBreaks {
  constructor() {
    this._pairs = []; this._chart = null; this._req = null;
    const self = this;
    this._view = { zOrder() { return 'bottom'; }, renderer() { return { draw(target) { self._draw(target); } }; } };
  }
  attached(p) { this._chart = p.chart; this._req = p.requestUpdate; }
  detached() { this._chart = null; this._req = null; }
  setPairs(pairs) { this._pairs = pairs; if (this._req) this._req(); }
  updateAllViews() {}
  paneViews() { return [this._view]; }
  _draw(target) {
    if (!this._chart || !this._pairs.length) return;
    const ts = this._chart.timeScale();
    target.useBitmapCoordinateSpace(({ context, bitmapSize, horizontalPixelRatio: hr }) => {
      context.save();
      context.strokeStyle = 'rgba(156,163,175,0.6)';
      context.lineWidth = Math.max(1, Math.round(hr));
      context.setLineDash([2 * hr, 3 * hr]);
      for (const [tPrev, tNext] of this._pairs) {
        const a = ts.timeToCoordinate(tPrev), b = ts.timeToCoordinate(tNext);
        if (a == null && b == null) continue;
        const x = (a != null && b != null) ? (a + b) / 2 : (b != null ? b : a);
        const px = Math.round(x * hr) + 0.5;
        context.beginPath(); context.moveTo(px, 0); context.lineTo(px, bitmapSize.height); context.stroke();
      }
      context.restore();
    });
  }
}

class SupertrendLines {
  constructor() {
    this._segs = []; this._chart = null; this._series = null; this._req = null;
    const self = this;
    this._view = { zOrder() { return 'top'; }, renderer() { return { draw(target) { self._draw(target); } }; } };
  }
  attached(p) { this._chart = p.chart; this._series = p.series; this._req = p.requestUpdate; }
  detached() { this._chart = null; this._series = null; this._req = null; }
  setSegments(segs) { this._segs = segs; if (this._req) this._req(); }
  updateAllViews() {}
  paneViews() { return [this._view]; }
  _draw(target) {
    if (!this._chart || !this._series || !this._segs.length) return;
    const ts = this._chart.timeScale(), sr = this._series;
    target.useMediaCoordinateSpace(({ context }) => {
      context.save();
      context.lineWidth = 2; context.lineJoin = 'round'; context.lineCap = 'butt'; context.setLineDash([]);
      for (const seg of this._segs) {
        context.strokeStyle = seg.color;
        context.beginPath();
        let started = false;
        for (const [t, v] of seg.pts) {
          const x = ts.timeToCoordinate(t), y = sr.priceToCoordinate(v);
          if (x == null || y == null) { started = false; continue; }
          if (!started) { context.moveTo(x, y); started = true; } else { context.lineTo(x, y); }
        }
        context.stroke();
      }
      context.restore();
    });
  }
}
function stSegments(T, g, r) {
  const segs = [];
  const run = (arr, color) => {
    let cur = null;
    for (let i = 0; i < T.length; i++) {
      if (arr[i] != null) {
        if (!cur) { cur = { color, pts: [] }; segs.push(cur); }
        cur.pts.push([T[i], arr[i]]);
      } else { cur = null; }
    }
  };
  run(g, '#16a34a'); run(r, '#dc2626');
  return segs;
}

function captureView(reg) {
  try {
    const range = reg.chart.timeScale().getVisibleLogicalRange();
    return range ? { from: range.from, to: range.to } : null;
  } catch (err) { return null; }
}
function restoreView(reg, view, newLast) {
  let from = view.from, to = view.to;
  if (to >= reg.last - 0.5) { const shift = newLast - reg.last; from += shift; to += shift; }
  try { reg.chart.timeScale().setVisibleLogicalRange({ from, to }); } catch (err) {}
}

function createChartReg(container, tf) {
  const chart = LightweightCharts.createChart(container, {
    width: sizeState[tf].width, height: sizeState[tf].h,
    layout: { background: { color: '#000000' }, textColor: '#d1d5db', fontSize: 10 },
    grid: { vertLines: { color: 'rgba(255,255,255,0.06)' }, horzLines: { color: 'rgba(255,255,255,0.06)' } },
    rightPriceScale: { borderVisible: false, scaleMargins: { top: 0.08, bottom: 0.22 } },
    timeScale: { borderVisible: false, timeVisible: tf === '5m', secondsVisible: false, rightOffset: 2,
      fixLeftEdge: true, fixRightEdge: true, lockVisibleTimeRangeOnResize: true },
    crosshair: { mode: LightweightCharts.CrosshairMode.Normal },
    handleScroll: { mouseWheel: true, pressedMouseMove: true, horzTouchDrag: true, vertTouchDrag: false },
    handleScale: { mouseWheel: true, pinch: true, axisPressedMouseMove: { time: true, price: false }, axisDoubleClickReset: true },
  });
  const candleSeries = chart.addCandlestickSeries({
    upColor: '#16a34a', downColor: '#dc2626',
    borderUpColor: '#16a34a', borderDownColor: '#dc2626',
    wickUpColor: '#16a34a', wickDownColor: '#dc2626',
  });
  const volSeries = chart.addHistogramSeries({ priceFormat: { type: 'volume' }, priceScaleId: 'vol' });
  chart.priceScale('vol').applyOptions({ scaleMargins: { top: 0.82, bottom: 0 } });
  const line = (color, w) => chart.addLineSeries({ color, lineWidth: w, priceLineVisible: false, lastValueVisible: false });
  const reg = {
    chart, candleSeries, volSeries,
    ema20: line('#fbbf24', 1), ema10: line('#a5b4fc', 1),
    emaBox: line('#ffffff', 2),
    emaCustom: line(CUSTOM_EMA_COLOR, 1.5),
    st: null,
    priceLines: [], initialized: false, last: 0, sessions: null,
  };
  if (typeof candleSeries.attachPrimitive === 'function') {
    try { reg.st = new SupertrendLines(); candleSeries.attachPrimitive(reg.st); }
    catch (err) { reg.st = null; console.warn('Supertrend layer unavailable:', err); }
    if (tf === '5m') {
      try { reg.sessions = new SessionBreaks(); candleSeries.attachPrimitive(reg.sessions); }
      catch (err) { reg.sessions = null; console.warn('Session breaks unavailable:', err); }
    }
  }
  return reg;
}

function lineData(T, arr) {
  const out = [];
  for (let i = 0; i < T.length; i++) if (arr[i] != null) out.push({ time: T[i], value: arr[i] });
  return out;
}

function drawChart(id, tf, d) {
  const container = document.getElementById(`chartdiv-${id}-${tf}`);
  if (!container || !d || d.error || !d.times || !d.times.length) return;
  const key = `${id}_${tf}`;
  let reg = chartReg[key];
  if (!reg) {
    container.innerHTML = '';
    container.style.width  = sizeState[tf].width + 'px';
    container.style.height = sizeState[tf].h + 'px';
    reg = createChartReg(container, tf);
    chartReg[key] = reg;
  }
  const e = entryMap[id], T = d.times, n = T.length;
  const prevView = reg.initialized ? captureView(reg) : null;

  reg.candleSeries.setData(T.map((t, i) => ({ time: t, open: d.o[i], high: d.h[i], low: d.l[i], close: d.c[i] })));
  reg.volSeries.setData(T.map((t, i) => ({ time: t, value: d.v[i],
    color: d.c[i] >= d.o[i] ? 'rgba(22,163,74,0.45)' : 'rgba(220,38,38,0.45)' })));
  reg.ema10.setData(lineData(T, d.ema10));
  reg.ema20.setData(lineData(T, d.ema20));
  reg.emaBox.setData(lineData(T, calcEMA(d[boxEma.src], boxEma.len)));
  reg.emaCustom.setData(lineData(T, calcEMA(d[customEma.src], customEma.len)));
  if (reg.st) reg.st.setSegments(stSegments(T, d.st_green, d.st_red));

  if (tf === '5m' && reg.sessions) {
    const pairs = [];
    for (let i = 1; i < n; i++) if (dateOf(T[i]) !== dateOf(T[i - 1])) pairs.push([T[i - 1], T[i]]);
    reg.sessions.setPairs(pairs);
  }

  reg.priceLines.forEach(pl => { try { reg.candleSeries.removePriceLine(pl); } catch (err) {} });
  reg.priceLines = [];
  const pv = calcPivots(d, tf);
  if (pv) {
    const pvColors = {PP:'#cbd5e1',R1:'#22c55e',R2:'#16a34a',R3:'#15803d',S1:'#ef4444',S2:'#dc2626',S3:'#b91c1c'};
    Object.entries(pv).forEach(([k, v]) => {
      reg.priceLines.push(reg.candleSeries.createPriceLine({
        price: v, color: pvColors[k] || '#94a3b8', lineWidth: 1,
        lineStyle: LightweightCharts.LineStyle.Dashed, axisLabelVisible: false, title: '',
      }));
    });
  }

  if (tf === '1d') {
    const markers = [], seenM = new Set();
    for (const ev of (eventsByName[e.name] || [e])) {
      if (ev.cm && T.includes(ev.cm) && !seenM.has('c' + ev.cm))   { seenM.add('c' + ev.cm);  markers.push({ time: ev.cm,  position: 'belowBar', color: '#d97706', shape: 'arrowUp',   text: 'CM' }); }
      if (ev.acc && T.includes(ev.acc) && !seenM.has('a' + ev.acc)) { seenM.add('a' + ev.acc); markers.push({ time: ev.acc, position: 'aboveBar', color: '#22d3ee', shape: 'arrowDown', text: 'ACC' }); }
    }
    markers.sort((a, b) => (a.time > b.time ? 1 : a.time < b.time ? -1 : 0));
    reg.candleSeries.setMarkers(markers);
  }

  if (!reg.initialized) {
    try { reg.chart.timeScale().setVisibleLogicalRange({ from: d.show_from || 0, to: n - 1 + 3 }); }
    catch (err) { reg.chart.timeScale().fitContent(); }
    reg.initialized = true;
  } else if (prevView) {
    restoreView(reg, prevView, n - 1);
  }
  reg.last = n - 1;

  const dir = d.st_green[n - 1] != null ? 1 : (d.st_red[n - 1] != null ? -1 : 0);
  const sd = document.getElementById(`stdir-${id}-${tf}`);
  if (sd) {
    const cfg = d.st_cfg ? `ST ${d.st_cfg} ` : '';
    sd.title = d.st_cfg ? `Supertrend (ATR period, multiplier) = ${d.st_cfg}` : '';
    if (dir === 1)       { sd.className = 'st-dir st-bull'; sd.textContent = cfg + '▲ Bull'; }
    else if (dir === -1) { sd.className = 'st-dir st-bear'; sd.textContent = cfg + '▼ Bear'; }
    else                 { sd.className = 'st-dir'; sd.textContent = ''; }
  }
  const ci = document.getElementById(`cur-${id}-${tf}`);
  if (ci) ci.textContent = fmtCandle(T[n - 1]);
  if (!document.getElementById(`evlist-${id}`)?.querySelector('.current')) setActiveEvent(id, id);
}

function setStamp(id, tf, cls, text, title) {
  const el = document.getElementById(`upd-${id}-${tf}`);
  if (!el) return;
  el.className = 'upd ' + cls;
  el.textContent = text;
  el.title = title || '';
}

function updateQuoteDom(id, e) {
  const ltpEl = document.getElementById(`ltp-${id}`);
  const chgEl = document.getElementById(`chg-${id}`);
  const volEl = document.getElementById(`vol-${id}`);
  if (!ltpEl || !chgEl || !volEl || e.ltp == null) return;
  ltpEl.textContent = '₹' + Number(e.ltp).toFixed(2);
  const p = e.pchange || 0;
  chgEl.textContent = `${p >= 0 ? '+' : ''}${p.toFixed(2)}%`;
  chgEl.className = 'info-chg ' + (p >= 0 ? 'chg-up' : 'chg-dn');
  volEl.textContent = 'Vol: ' + (e.vol || 0).toLocaleString();
}

const alertLast = {};
function beep() {
  try {
    const AC = window.AudioContext || window.webkitAudioContext; if (!AC) return;
    const ctx = new AC(), o = ctx.createOscillator(), g = ctx.createGain();
    o.type = 'sine'; o.frequency.value = 880; g.gain.value = 0.08;
    o.connect(g); g.connect(ctx.destination); o.start(); o.stop(ctx.currentTime + 0.25);
    setTimeout(() => { try { ctx.close(); } catch (err) {} }, 600);
  } catch (err) {}
}
function gotoStock(name) {
  const r = shownEntries().find(x => x.name === name);
  const el = r && document.getElementById(`row-${r.id}`);
  if (el) { el.scrollIntoView({ behavior: 'smooth', block: 'start' }); return; }
  searchInput.value = name; applySearch();
}
function showBanner(name, pct, k, ltp) {
  const box = document.getElementById('alertBox');
  while (box.children.length >= 5) box.removeChild(box.firstChild);
  const el = document.createElement('div');
  el.className = 'alert-banner';
  el.innerHTML = `<span style="font-size:16px">🚀</span>
    <span class="al-name">${name}</span>
    <span class="al-pct">+${pct.toFixed(2)}%</span>
    <span>in ${k} candle${k > 1 ? 's' : ''} (5m)</span>
    <span class="al-meta">₹${Number(ltp).toFixed(2)} · ${hms()}</span>
    <button class="al-x" title="Close">✕</button>`;
  el.addEventListener('click', () => { gotoStock(name); });
  el.querySelector('.al-x').addEventListener('click', ev => { ev.stopPropagation(); el.remove(); });
  box.appendChild(el);
  setTimeout(() => el.remove(), ALERT_SHOW_MS);
  beep();
}
function checkAlert(name, d) {
  if (!alertCfg.on || d.tf !== '5m' || !d.times || !d.times.length) return;
  const T = d.times, n = T.length;
  if (Date.now() / 1000 + 19800 - T[n - 1] > 900) return;
  let best = null;
  for (let k = 1; k <= Math.min(alertCfg.n, n); k++) {
    const base = d.o[n - k];
    if (!base) continue;
    const pct = (d.c[n - 1] - base) / base * 100;
    if (!best || pct > best.pct) best = { pct, k };
  }
  if (!best || best.pct < alertCfg.pct) return;
  const now = Date.now();
  if (alertLast[name] && now - alertLast[name] < ALERT_COOLDOWN_MS) return;
  alertLast[name] = now;
  showBanner(name, best.pct, best.k, d.c[n - 1]);
}
function updateAlertUI() {
  const b = document.getElementById('btnAlert');
  b.textContent = alertCfg.on ? '🔔 Alert ON' : '🔕 Alert OFF';
  b.className = 'btn ' + (alertCfg.on ? 'btn-global' : 'btn-alert-off');
}
function saveAlert() { try { localStorage.setItem('alertCfg', JSON.stringify(alertCfg)); } catch (err) {} }
function toggleAlert() {
  alertCfg.on = !alertCfg.on; saveAlert(); updateAlertUI();
  setStatus(alertCfg.on ? `Alert ON: up ≥ ${alertCfg.pct}% within ${alertCfg.n} candles` : 'Alert OFF');
}
function applyAlertInputs() {
  const p = Number(document.getElementById('alertPct').value);
  const n = Math.round(Number(document.getElementById('alertCandles').value));
  if (!(p >= 0.1 && p <= 50) || !(n >= 1 && n <= 20)) {
    setStatus('Alert: % must be 0.1–50 and candles 1–20');
    document.getElementById('alertPct').value = alertCfg.pct; document.getElementById('alertCandles').value = alertCfg.n; return;
  }
  alertCfg.pct = p; alertCfg.n = n; saveAlert();
  setStatus(`Alert set: up ≥ ${p}% within ${n} candles`);
}
document.getElementById('alertPct').addEventListener('change', applyAlertInputs);
document.getElementById('alertCandles').addEventListener('change', applyAlertInputs);

function updateEntryFlags(name, tf, d) {
  const q = d.quote;
  for (const e of (eventsByName[name] || [])) {
    if (q) { e.ltp = q.ltp; e.pchange = q.chg_pct; e.vol = q.vol; }
    if (tf === '5m' && q) {
      const em = calcEMA(d[boxEma.src], boxEma.len); const last = em[em.length - 1];
      e.above_box = last != null ? q.ltp > last : null;
      e.above200 = d.ema200_last != null ? q.ltp > d.ema200_last : null;
    }
    updateQuoteDom(e.id, e);
  }
  if (tf === '5m') checkAlert(name, d);
}

async function fetchLive(name, tf, full = false, ttl = null, src = null) {
  try {
    const r = await fetch(`/api/live?symbol=${encodeURIComponent(name)}&tf=${tf}${full ? '&full=1' : ''}${ttl != null ? '&ttl=' + ttl : ''}${src ? '&src=' + src : ''}`);
    return await r.json();
  } catch (err) { return { error: 'Request failed: ' + err }; }
}

async function refreshJob(job, full = false, ttl = null, src = null) {
  if (!src && !fetchCfg[job.tf]) return false;        // an explicit "1D Fyers" click works even if the 1D toggle is OFF
  const d = await fetchLive(job.name, job.tf, full, ttl, src);
  const stamp = hms();
  if (!d.error) { chartData[`${job.name}_${job.tf}`] = d; updateEntryFlags(job.name, job.tf, d); }
  for (const id of job.ids) {
    if (!document.getElementById(`row-${id}`) || isHidden(id)) continue;
    if (d.error) {
      if (!chartReg[`${id}_${job.tf}`]) showPending(id, job.tf, d.error);
      setStamp(id, job.tf, 'err', `❌ ${stamp}`, d.error);
      continue;
    }
    try { drawChart(id, job.tf, d); const rg = chartReg[`${id}_${job.tf}`]; if (rg) rg.cached = false; }
    catch (err) { console.error('Draw failed', job.name, job.tf, err); }
    if (d.stale) setStamp(id, job.tf, 'warn', `⚠ ${stamp}`, 'Stale data - last fetch failed: ' + d.stale);
    else         setStamp(id, job.tf, d.fallback_error ? 'warn' : '', `🕒 ${stamp}${d.source ? ' ' + d.source[0] : ''}`, 'Last refreshed ' + stamp + (d.source ? ' · source: ' + d.source : '') + (d.fallback_error ? ' · ' + (d.source === 'Yahoo' ? 'FYERS' : 'YAHOO') + ' FAILED (fallback used): ' + d.fallback_error : ''));
  }
  return !d.error;
}

function collectJobs(list, opts = {}) {
  const jobs = new Map();
  for (const e of list) for (const tf of TF_LIST) {
    if (isHidden(e.id)) continue;
    if (opts.onlyTf && tf !== opts.onlyTf) continue;
    if (!opts.force && colHidden[tf]) continue;       // hidden column = not fetched
    if (!opts.force && !fetchCfg[tf]) continue;
    if (opts.inViewOnly && !inView.has(e.id)) continue;
    if (opts.blankOnly && chartReg[`${e.id}_${tf}`]) continue;
    if (opts.blankOrCached) { const rg = chartReg[`${e.id}_${tf}`]; if (rg && !rg.cached) continue; }
    const k = e.name + '|' + tf;
    if (!jobs.has(k)) jobs.set(k, { name: e.name, tf, ids: [] });
    jobs.get(k).ids.push(e.id);
  }
  return [...jobs.values()];
}

async function runPool(items, limit, fn) {
  let i = 0;
  const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (i < items.length) {
      const it = items[i++];
      try { await fn(it); } catch (err) { console.error(err); }
    }
  });
  await Promise.all(workers);
}

let tickRunning = false, countdown = live.secs;

function setLiveUI(state) {
  const dot = document.getElementById('liveDot');
  dot.className = 'live-dot ' + (state === 'busy' ? 'busy' : (live.on ? 'on' : ''));
  document.getElementById('btnLive').textContent = live.on ? '⏸ Pause' : '▶ Resume';
  const nt = document.getElementById('nextTick');
  nt.textContent = !live.on ? 'paused' : (state === 'busy' ? 'fetching…' : `next in ${countdown}s`);
}

// after every refresh cycle: re-screen ALL stocks with the new data, then re-apply the active filter / sort
let refilterRunning = false;
async function afterTickRefilter() {
  if (refilterRunning || !needsScreenView()) return;
  if (!fetchCfg['5m'] && !fetchCfg['1d']) return;
  refilterRunning = true;
  try {
    await rescreen(true);
    updateShownQuotes();
    reapplyIfChanged();
  } finally { refilterRunning = false; }
}

async function liveTick() {
  if (tickRunning) return;
  tickRunning = true; setLiveUI('busy');
  let didFetch = false;
  try {
    const jobs = collectJobs(shownEntries(), { inViewOnly: true });
    if (!jobs.length) {
      setStatus(`⏸ Live tick ${hms()} · nothing fetched (${(!fetchCfg['5m'] && !fetchCfg['1d']) ? 'both fetches are OFF' : 'no visible charts for the enabled timeframes'})`);
      return;
    }
    let ok = 0;
    await runPool(jobs, 6, async j => { if (await refreshJob(j)) ok++; });
    didFetch = true;
    setStatus(`🟢 Live tick ${hms()} · ${ok}/${jobs.length} feeds updated · every ${live.secs}s`);
  } finally {
    tickRunning = false;
    if (didFetch) afterTickRefilter();               // not awaited: the countdown keeps running
  }
}

setInterval(async () => {
  if (!live.on) { setLiveUI(); return; }
  if (tickRunning) return;
  countdown--;
  if (countdown <= 0) {
    await liveTick();
    countdown = live.secs;
  }
  setLiveUI();
}, 1000);

function toggleLive() {
  live.on = !live.on;
  countdown = live.secs;
  setLiveUI();
  setStatus(live.on ? `Live resumed · every ${live.secs}s` : 'Live paused — charts keep their last data');
}

document.getElementById('refreshSecs').addEventListener('change', function () {
  let s = Math.round(Number(this.value));
  if (!(s >= 1 && s <= 3600)) { setStatus('Refresh seconds must be between 1 and 3600'); this.value = live.secs; return; }
  live.secs = s; countdown = s;
  try { localStorage.setItem('liveCfg', JSON.stringify({ secs: s })); } catch (err) {}
  setLiveUI();
  setStatus(`Auto refresh set to every ${s}s`);
});

async function refreshChart(id, tf, ev) {
  const e = entryMap[id];
  if (!e) return;
  if (isHidden(id)) { setStatus(`${e.name} is hidden — click Show first`); return; }
  if (!fetchCfg[tf]) { setStatus(`${e.name} ${tf}: fetch is OFF — switch on “Fetch ${FETCH_LABEL[tf]}” first`); return; }
  const full = !!(ev && ev.shiftKey);
  const btns = document.querySelectorAll(`[data-refresh="${id}-${tf}"]`);
  btns.forEach(b => b.classList.add('loading'));
  try {
    setStatus(`${e.name} ${tf}: ${full ? 're-downloading history' : 'refreshing'}…`);
    const ids = shownEntries().filter(r => r.name === e.name && !isHidden(r.id)).map(r => r.id);
    const ok = await refreshJob({ name: e.name, tf, ids: ids.length ? ids : [id] }, full);
    setStatus(ok ? `${e.name} ${tf}: refreshed ✓ ${hms()}` : `${e.name} ${tf}: refresh failed (see chart message)`);
  } finally { btns.forEach(b => b.classList.remove('loading')); }
}

let globalRefreshRunning = false;
async function refreshVisible(force) {
  if (globalRefreshRunning) { setStatus('A global refresh is already running…'); return; }
  if (!force && window.event && window.event.shiftKey) force = true;
  const jobs = collectJobs(shownEntries());
  if (!jobs.length) { setStatus('Nothing to refresh (no visible charts, or the timeframe fetch is OFF / column hidden)'); return; }
  globalRefreshRunning = true;
  const btnA = document.getElementById('btnRefreshAll'), btnB = document.getElementById('btnRedownloadAll');
  btnA.classList.add('loading'); btnB.classList.add('loading');
  try {
    let done = 0, ok = 0;
    await runPool(jobs, 6, async j => {
      if (await refreshJob(j, force)) ok++;
      done++; setStatus(`${force ? 'Re-download' : 'Refresh'} ${done}/${jobs.length}…`);
    });
    setStatus(`${force ? 'Re-download' : 'Refresh'} done ✓ ${hms()} — ${ok}/${jobs.length} feeds ok`);
    rescreen().then(() => { updateShownQuotes(); if (needsScreenView()) reapplyIfChanged(); });
  } finally {
    btnA.classList.remove('loading'); btnB.classList.remove('loading');
    globalRefreshRunning = false;
  }
}

async function renderBlankCharts() {
  const btn = document.getElementById('btnFixBlank');
  btn.classList.add('loading');
  try {
    const jobs = collectJobs(shownEntries(), { blankOnly: true });
    if (!jobs.length) { setStatus('No blank charts to render (a timeframe with fetch OFF / column hidden is skipped) ✓'); return; }
    let done = 0, ok = 0;
    await runPool(jobs, 6, async j => {
      if (await refreshJob(j, true)) ok++;
      done++; setStatus(`Rendering blanks ${done}/${jobs.length}…`);
    });
    setStatus(`Blank charts: ${ok}/${jobs.length} rendered ✓`);
  } finally { btn.classList.remove('loading'); }
}

function rebuildRow(id) {
  const old = document.getElementById(`row-${id}`);
  if (!old) return;
  const e = entryMap[id];
  TF_LIST.forEach(tf => disposeChart(`${id}_${tf}`));
  rowObserver.unobserve(old); inView.delete(id);
  const row = buildRow(e);
  old.replaceWith(row);
  rowObserver.observe(row);
  const f = fundMap[e.name];
  if (f) renderFundamentals(id, f);
  fitEventList(id); setActiveEvent(id, id);
  if (!isHidden(id)) {
    for (const tf of TF_LIST) {
      const d = chartData[`${e.name}_${tf}`];
      if (d && !d.error) { try { drawChart(id, tf, d); setStamp(id, tf, '', `🕒 ${d.server_time || hms()}`, 'Cached data'); } catch (err) {} }
    }
  }
}
function toggleRowHide(id) {
  const k = hkey(id);
  if (hiddenSet.has(k)) hiddenSet.delete(k); else hiddenSet.add(k);
  saveHidden();
  rebuildRow(id);
}
function unhideAll() {
  if (!hiddenSet.size) { setStatus('No hidden rows'); return; }
  hiddenSet.clear(); saveHidden();
  refreshView(false);
}

function redrawAll() {
  for (const key of Object.keys(chartReg)) {
    const [idStr, tf] = key.split('_');
    const id = +idStr, e = entryMap[id];
    const d = chartData[`${e.name}_${tf}`];
    if (d) drawChart(id, tf, d);
  }
}

function updateBoxLabels() {
  const s = ` ${SRC_LABEL[boxEma.src]}`;
  document.getElementById('optBox').textContent  = `Above EMA ${boxEma.len}${s} (5m)`;
  document.getElementById('optE200').textContent = 'Above 200 EMA (5m)';
  document.getElementById('optBoth').textContent = `Above 200 EMA + EMA ${boxEma.len}${s} (5m)`;
}
updateBoxLabels();

// re-computes the "Above EMA" flag from the 5m data already in the browser (no download)
function recomputeFlagsFromCache() {
  for (const name of Object.keys(eventsByName)) {
    const d = chartData[`${name}_5m`];
    if (!d || d.error || !d.quote) continue;
    const em = calcEMA(d[boxEma.src], boxEma.len); const last = em[em.length - 1];
    const v = last != null ? d.quote.ltp > last : null;
    for (const e of eventsByName[name]) e.above_box = v;
  }
}

function applyBoxEma() {
  const el = document.getElementById('boxEmaLen');
  const len = Math.round(Number(el.value));
  if (!(len >= 1 && len <= 500)) { setStatus('EMA length must be between 1 and 500'); el.value = boxEma.len; return; }
  boxEma.len = len; boxEma.src = document.getElementById('boxEmaSrc').value;
  try { localStorage.setItem('boxEma2', JSON.stringify(boxEma)); } catch (err) {}
  updateBoxLabels();
  redrawAll();
  recomputeFlagsFromCache();                         // uses saved data only - no download
  setStatus(`EMA ${len} (${SRC_LABEL[boxEma.src]}) applied to ${Object.keys(chartReg).length} charts · filter uses saved data, full re-screen at the next refresh`);
  if (filterMode === 'box' || filterMode === 'both') refreshView(false);
}
document.getElementById('boxEmaLen').addEventListener('change', applyBoxEma);
document.getElementById('boxEmaLen').addEventListener('keydown', ev => { if (ev.key === 'Enter') applyBoxEma(); });
document.getElementById('boxEmaSrc').addEventListener('change', applyBoxEma);

function applyCustomEma() {
  const lenEl = document.getElementById('customEmaLen');
  const srcEl = document.getElementById('customEmaSrc');
  const len = Math.round(Number(lenEl.value));
  if (!(len >= 1 && len <= 500)) { setStatus('Custom EMA length must be between 1 and 500'); lenEl.value = customEma.len; return; }
  customEma.len = len; customEma.src = srcEl.value;
  try { localStorage.setItem('customEma2', JSON.stringify(customEma)); } catch (err) {}
  redrawAll();
  setStatus(`Custom EMA ${customEma.len} (${SRC_LABEL[customEma.src]}) applied to ${Object.keys(chartReg).length} charts`);
}
document.getElementById('customEmaLen').addEventListener('change', applyCustomEma);
document.getElementById('customEmaLen').addEventListener('keydown', ev => { if (ev.key === 'Enter') applyCustomEma(); });
document.getElementById('customEmaSrc').addEventListener('change', applyCustomEma);

async function loadScreen(force = false) {
  if (!fetchCfg['5m'] && !fetchCfg['1d']) { setStatus('Screening skipped: both fetches are OFF'); return; }
  const key = `${boxEma.len}|${boxEma.src}|${+fetchCfg['5m']}${+fetchCfg['1d']}`;
  if (!force && screenDone && key === screenKey && Date.now() - screenAt < SCREEN_FRESH_MS) return;
  if (screenPromise) return screenPromise;
  screenPromise = (async () => {
    setStatus('Screening: fetching live 5m prices for all stocks…');
    const t0 = Date.now();
    try {
      const r = await fetch(`/api/screen?len=${boxEma.len}&src=${boxEma.src}&f5=${+fetchCfg['5m']}&f1=${+fetchCfg['1d']}`);
      const m = await r.json();
      for (const e of ENTRIES) {
        const s = m[e.name];
        if (!s || s.error) continue;
        e.ltp = s.ltp; e.pchange = s.pchg; e.vol = s.vol; e.above_box = s.above_box; e.above200 = s.above200;
      }
      screenDone = true; screenKey = key; screenAt = Date.now();
      setStatus(`Screening done ✓ ${hms()} (${((Date.now() - t0) / 1000).toFixed(1)}s)`);
    } catch (err) { setStatus('Screening failed: ' + err); }
    finally { screenPromise = null; }
  })();
  return screenPromise;
}
async function rescreen(force = false) { if (screenPromise) await screenPromise; await loadScreen(force); }
function updateShownQuotes() { shownEntries().forEach(e => updateQuoteDom(e.id, e)); }
function needsScreenView() { return filterMode !== 'all' || sortMode === 'change_desc' || sortMode === 'price_asc'; }

function parseSearch(text) {
  return (text || '').toLowerCase().split(/[,\s]+/).map(s => s.trim()).filter(Boolean);
}

function passesFilters(e) {
  if (searchTerms.length) {
    const nm = e.name.toLowerCase();
    if (!searchTerms.some(t => nm.includes(t))) return false;
  }
  if (filterMode === 'box'  && e.above_box !== true) return false;
  if (filterMode === 'e200' && e.above200 !== true) return false;
  if (filterMode === 'both' && !(e.above_box === true && e.above200 === true)) return false;
  return true;
}

function sortComparator(ea, eb) {
  const tie = ea.id - eb.id;
  switch (sortMode) {
    case 'price_asc':    return (ea.ltp ?? 1e12) - (eb.ltp ?? 1e12) || tie;
    case 'change_desc':  return (eb.pchange ?? -1e9) - (ea.pchange ?? -1e9) || tie;
    case 'accept_date':  return (eb.acc || '').localeCompare(ea.acc || '') || ea.name.localeCompare(eb.name) || tie;
    default:             return ea.name.localeCompare(eb.name) || (eb.acc || '').localeCompare(ea.acc || '') || tie;
  }
}

// Applies filter / sort / search to the data we already have. NOTHING is downloaded here.
function refreshView(scrollTop = true) {
  viewList = UNIQUE.filter(passesFilters);
  viewList.sort(sortComparator);
  shownCount = Math.min(PAGE_SIZE, viewList.length);
  renderTable();
  if (scrollTop) window.scrollTo(0, 0);
}

// Used after each refresh cycle: rebuild the table only if the new data changed the result list / order
function reapplyIfChanged() {
  const nl = UNIQUE.filter(passesFilters).sort(sortComparator);
  const cnt = Math.min(Math.max(shownCount, PAGE_SIZE), nl.length);
  const a = nl.slice(0, cnt).map(x => x.id).join(',');
  const b = viewList.slice(0, shownCount).map(x => x.id).join(',');
  if (nl.length === viewList.length && a === b) return;
  viewList = nl;
  shownCount = cnt;
  renderTable();
  setStatus(`Refresh data changed the filtered list ✓ ${hms()} — ${viewList.length} charts`);
}

function renderTable() {
  rowObserver.disconnect();
  inView.clear();
  Object.keys(chartReg).forEach(disposeChart);
  const table = document.getElementById('stockTable');
  table.innerHTML = '';
  appendRows(0, shownCount);
  document.getElementById('emptyMsg').style.display = viewList.length ? 'none' : 'block';
  updateMoreUI();
  updateStatusSummary();
  updateHiddenCount();
}

function appendRows(from, to) {
  const table = document.getElementById('stockTable');
  const frag = document.createDocumentFragment();
  const rows = [];
  for (let i = from; i < to; i++) {
    const e = viewList[i];
    const row = buildRow(e);
    frag.appendChild(row);
    rows.push(row);
    const f = fundMap[e.name];
    if (f) renderFundamentals(e.id, f);
  }
  table.appendChild(frag);
  for (let i = from; i < to; i++) {
    const e = viewList[i], id = e.id;
    fitEventList(id);
    setActiveEvent(id, id);
    if (!isHidden(id)) {
      for (const tf of TF_LIST) {
        const d = chartData[`${e.name}_${tf}`];
        if (d && !d.error) {
          try { drawChart(id, tf, d); const rg = chartReg[`${id}_${tf}`]; if (rg) rg.cached = true;
                if (fetchCfg[tf]) setStamp(id, tf, 'off', `💾 ${d.server_time || hms()}`, 'Saved data - updates at the next refresh');
                else setStamp(id, tf, 'off', `⏸ ${d.server_time || hms()}`, 'Saved data - fetch is OFF'); } catch (err) {}
        }
      }
    }
  }
  rows.forEach(r => rowObserver.observe(r));
}

function viewMore() {
  const from = shownCount;
  shownCount = Math.min(shownCount + PAGE_SIZE, viewList.length);
  appendRows(from, shownCount);
  updateMoreUI();
  updateStatusSummary();
}

function updateMoreUI() {
  const wrap = document.getElementById('moreWrap');
  const remaining = viewList.length - shownCount;
  if (remaining > 0) {
    wrap.style.display = 'flex';
    const next = Math.min(PAGE_SIZE, remaining);
    document.getElementById('btnMore').textContent = `⬇ View more (next ${next})`;
    document.getElementById('moreInfo').textContent = `Showing ${shownCount} of ${viewList.length} · ${remaining} remaining`;
  } else {
    wrap.style.display = 'none';
  }
}

const FILTER_LABEL = () => ({ all: '', box: document.getElementById('optBox').textContent, e200: document.getElementById('optE200').textContent, both: document.getElementById('optBoth').textContent })[filterMode];
function updateStatusSummary() {
  if (!viewList.length) { setStatus(filterMode !== 'all' ? `No charts match filter: ${FILTER_LABEL()}` : 'No charts match this search'); return; }
  const filtered = filterMode !== 'all' || searchTerms.length;
  setStatus(filtered
    ? `${filterMode !== 'all' ? FILTER_LABEL() + ' · ' : ''}${viewList.length} of ${UNIQUE.length} charts · showing ${shownCount}`
    : `Showing ${shownCount} of ${UNIQUE.length} charts`);
}

const searchInput = document.getElementById('searchInput');
const searchClear = document.getElementById('searchClear');
let searchTimer = null;
function applySearch() {
  searchTerms = parseSearch(searchInput.value);
  searchClear.style.display = searchInput.value ? 'block' : 'none';
  refreshView();
}
searchInput.addEventListener('input', () => {
  searchClear.style.display = searchInput.value ? 'block' : 'none';
  clearTimeout(searchTimer);
  searchTimer = setTimeout(applySearch, 250);
});
searchInput.addEventListener('keydown', (ev) => {
  if (ev.key === 'Enter') { clearTimeout(searchTimer); applySearch(); }
  else if (ev.key === 'Escape') { searchInput.value = ''; clearTimeout(searchTimer); applySearch(); }
});
searchClear.addEventListener('click', () => { searchInput.value = ''; applySearch(); searchInput.focus(); });

// Filter / Sort: applied instantly on the data we already have - no screening call, no chart download.
// The next refresh cycle brings new data and re-applies the same filter / sort (see afterTickRefilter).
document.getElementById('filterSelect').addEventListener('change', function () {
  filterMode = this.value;
  refreshView(true);
});
document.getElementById('sortSelect').addEventListener('change', function () {
  sortMode = this.value;
  refreshView(true);
});

// A row scrolling into view only downloads charts that are still BLANK. Charts that already have saved data
// keep it and are updated by the normal refresh cycle (so applying a filter never triggers a re-download).
const rowObserver = new IntersectionObserver((items) => {
  for (const it of items) {
    const id = +it.target.dataset.id;
    if (it.isIntersecting) {
      inView.add(id);
      const jobs = collectJobs([entryMap[id]], { blankOnly: true });
      if (jobs.length) runPool(jobs, 2, j => refreshJob(j));
    } else {
      inView.delete(id);
    }
  }
}, { rootMargin: '500px 0px' });

window.addEventListener('DOMContentLoaded', async () => {
  setInfoW(infoW);
  setGapW(gapW);
  applyColVis();
  applyTopExtra();
  applyRowH();
  const sh = document.getElementById('stickyHead');
  const setHeadH = () => document.documentElement.style.setProperty('--head-h', sh.offsetHeight + 'px');
  setHeadH();
  if (window.ResizeObserver) new ResizeObserver(setHeadH).observe(sh);
  updateHiddenCount();
  updateAlertUI();
  setLiveUI();
  updateFetchUI();
  updateBoxLabels();
  await fetchAllFundamentals();
  refreshView(false);
  await loadScreen();
  updateShownQuotes();
  if (needsScreenView()) refreshView(false);
});
</script>
</body>
</html>
"""
if __name__ == "__main__":
    print(f"✅ Loaded {len(STOCKS)} stocks")
    load_fundamentals_from_file()
    print("ℹ️  LIVE mode: 5m charts use Fyers first (Yahoo fallback), 1D charts use Yahoo first (Fyers fallback). 5m and 1D are both ON by default - use the Fetch toggles. The '1D Fyers' button downloads 1D history once from Fyers.")
    _fyers_selftest()

    time.sleep(1)

    def get_free_port(preferred=5000):
        try:
            s = socket.socket(); s.bind(("", preferred)); s.close(); return preferred
        except OSError:
            s = socket.socket(); s.bind(("", 0)); port = s.getsockname()[1]; s.close(); return port

    PORT = get_free_port(5000)

    threading.Thread(
        target=lambda: app.run(host="0.0.0.0", port=PORT, debug=False, use_reloader=False, threaded=True),
        daemon=True
    ).start()
    print("✅ Flask server started")

    tunnel_process = subprocess.Popen(
        [CLOUDFLARED_CMD, "tunnel", "--protocol", "http2", "--url", f"http://localhost:{PORT}"],
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True
    )

    public_url = None
    print("\n⏳ Starting Cloudflare tunnel…")

    _tunnel_url_holder = {"url": None}

    def _drain_tunnel_output():
        for line in tunnel_process.stdout:
            if _tunnel_url_holder["url"] is None:
                match = re.search(r"https://[-a-zA-Z0-9]+\.trycloudflare\.com", line)
                if match:
                    _tunnel_url_holder["url"] = match.group(0)
                    print(f"🔗 Tunnel found: {_tunnel_url_holder['url']}")
            print(f"[cloudflared] {line.rstrip()}")

    threading.Thread(target=_drain_tunnel_output, daemon=True).start()

    for _ in range(40):
        if _tunnel_url_holder["url"]:
            break
        time.sleep(0.5)

    public_url = _tunnel_url_holder["url"]
    print("⏳ Waiting for URL to become reachable…")

    if public_url:
        reachable = False
        for attempt in range(45):
            time.sleep(2)
            try:
                resp = _req_lib.get(public_url, timeout=6)
                if resp.status_code < 500:
                    reachable = True
                    break
            except Exception:
                pass
            if (attempt + 1) % 5 == 0:
                print(f"  … still waiting ({(attempt+1)*2}s elapsed)")
        print()
        if reachable:
            print("=" * 55)
            print("✅  URL IS LIVE — OPEN FROM ANY DEVICE:")
            print(f"    {public_url}")
            print("=" * 55)
        else:
            print(f"⚠️  URL did not respond within 90s: {public_url}")
            print("   It may still come up — try opening manually.")

    print("\n⏳ Server running… (keep this cell active)")
    while True:
        time.sleep(60)