
import os
import warnings

if not hasattr(warnings, "_original_showwarning"):
    warnings._original_showwarning = warnings.showwarning
def _filtered_showwarning(message, category, filename, lineno, file=None, line=None):
    # Silently swallow the jupyter_client utcnow() DeprecationWarning specifically;
    # let every other warning behave exactly as it normally would.
    if category is DeprecationWarning and "utcnow" in str(message):
        return
    warnings._original_showwarning(message, category, filename, lineno, file, line)


warnings.showwarning = _filtered_showwarning
warnings.simplefilter("ignore", category=DeprecationWarning)

import subprocess
import sys
import importlib

def ensure_packages(packages):
    for pkg_name, import_name in packages.items():
        try:
            importlib.import_module(import_name)
        except ImportError:
            print(f"📦 Installing missing package: {pkg_name}")
            subprocess.check_call([sys.executable, "-m", "pip", "install", pkg_name, "--quiet"])

ensure_packages({
    "yfinance": "yfinance",
    "pandas_market_calendars": "pandas_market_calendars",
    "jugaad-data": "jugaad_data",
    "fyers-apiv3": "fyers_apiv3",
    "openpyxl": "openpyxl",
})

import time
import random
import threading
from datetime import datetime, timedelta, time as dtime
from zoneinfo import ZoneInfo
import pandas as pd
import yfinance as yf
import pandas_market_calendars as mcal
from jugaad_data.nse import stock_df
from fyers_apiv3 import fyersModel
from concurrent.futures import ThreadPoolExecutor, as_completed

import logging
logging.captureWarnings(False)
warnings.showwarning = _filtered_showwarning
warnings.filterwarnings("ignore", category=DeprecationWarning, module="jupyter_client.session")

IST = ZoneInfo("Asia/Kolkata")
MARKET_OPEN_TIME = dtime(9, 15, 0)
MARKET_CLOSE_TIME = dtime(15, 30, 0)

BASE_DIR = r"C:\Users\sheik\PycharmProjects\MyProject"
os.makedirs(BASE_DIR, exist_ok=True)

# ── Fyers client (used as the primary fallback for recent missing sessions) ──
FYERS_CLIENT_ID = "6KX2O3OQK4-100"
_token_file = f"{BASE_DIR}/token.txt"
_access_token = ""
if os.path.exists(_token_file):
    with open(_token_file, "r") as f:
        _token_content = f.read().strip()
    if "access_token" in _token_content:
        try:
            _token_content = _token_content.split("=", 1)[1].strip().strip('"').strip("'")
        except Exception:
            pass
    _access_token = _token_content.strip()

_log_dir = f"{BASE_DIR}/logs/"
os.makedirs(_log_dir, exist_ok=True)

FYERS_AVAILABLE = bool(_access_token)
fyers = fyersModel.FyersModel(
    client_id=FYERS_CLIENT_ID,
    token=_access_token,
    is_async=False,
    log_path=_log_dir,
) if FYERS_AVAILABLE else None

if not FYERS_AVAILABLE:
    print("⚠️ No Fyers access_token found at token.txt — Fyers fallback disabled, jugaad-data only")

# Real NSE trading calendar — no manual holiday list needed
NSE_CAL = mcal.get_calendar("NSE")


def get_ist_now():
    return datetime.now(IST)


def is_trading_day(check_date):
    """True if check_date is a genuine NSE trading day, per the real exchange calendar."""
    d = pd.Timestamp(check_date).date()
    sched = NSE_CAL.schedule(start_date=d, end_date=d)
    return not sched.empty


def is_market_open(ist_now=None):
    if ist_now is None:
        ist_now = get_ist_now()
    if not is_trading_day(ist_now.date()):
        return False
    return MARKET_OPEN_TIME <= ist_now.time() <= MARKET_CLOSE_TIME


# ─────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────
OUTPUT_FILE = f"{BASE_DIR}/1hour_Condition_Met_Stocks.xlsx"
TXT_FILE = f"{BASE_DIR}/matched_stocks1.txt"

LOOKBACK_SESSIONS = 160
FETCH_CALENDAR_DAYS = 1000
EMA_LENGTH = 10
EMA50_LENGTH = 50            # 50 EMA on daily LOW (used for the below-200EMA acceptance rule)
EMA200_LENGTH = 200          # 200 EMA on daily CLOSE
SUPERTREND_PERIOD = 14
SUPERTREND_MULTIPLIER = 2
MAX_WORKERS = 4

# When the gap-down candle is BELOW 200EMA, the accepted candle must also CLOSE above 50EMA(Low).
# Set False to go back to the old behaviour (price condition only).
REQUIRE_ABOVE_50EMA_BELOW_200 = True

# NEW: (below-200EMA branch) if the candidate candle is the FIRST candle that closed above 50EMA(Low),
# it is only a TRIGGER candle. Final accept happens on a LATER candle that CLOSES ABOVE the trigger
# candle's HIGH. Set False to accept directly on the trigger candle (previous behaviour).
CONFIRM_NEXT_CLOSE_ABOVE_TRIGGER_HIGH = True

# NEW: True  -> confirmation only when the candidate is the FIRST close above 50EMA(Low)
#               (since the gap-down candle). If an earlier candle already closed above 50EMA, normal accept.
#      False -> confirmation is applied to EVERY below-200EMA candidate.
CONFIRM_ONLY_IF_FIRST_50EMA_CLOSE = True

# How many recent calendar days to check/backfill via NSE fallback
FALLBACK_LOOKBACK_DAYS = 15

# Breakout tolerance: a later close within this % below PrevDay High still counts
# (e.g. 0.0052 = 0.52%). Used in BOTH 200EMA branches now.
BREAKOUT_TOLERANCE_PCT = 0.0152

# If True, the OLD behaviour comes back: when the gap-down candle is NOT above its own-day
# 10EMA(Low), the later close must be strictly ABOVE PrevDay High (no tolerance).
# Default False = tolerance always applies (as per your new rule).
STRICT_IF_BELOW_10EMA = False

# only keep rows in the final output whose FinalAcceptedDate falls
# within this many days of today (rescued by Daily Supertrend if older).
RECENT_ACCEPTED_LOOKBACK_DAYS = 120

# number of candles (including the FinalAcceptedDate candle itself)
# used for the Prev5Close and Prev5EMALines columns.
PREV_CANDLES_WINDOW = 5

# after FinalAcceptedDate, entry = NEXT candle's open. We then check
# whether price hit +9% or -9% (from that entry price) first.
ENTRY_MOVE_PCT = 0.09

# ─────────────────────────────────────────
# RATE LIMIT HANDLING (yfinance 429 protection)
# ─────────────────────────────────────────
MIN_REQUEST_INTERVAL = 0.8
MAX_RETRIES = 5
BASE_BACKOFF_SECONDS = 5

_rate_lock = threading.Lock()
_last_request_time = [0.0]


def _rate_limited_wait():
    with _rate_lock:
        now = time.time()
        elapsed = now - _last_request_time[0]
        if elapsed < MIN_REQUEST_INTERVAL:
            time.sleep(MIN_REQUEST_INTERVAL - elapsed)
        _last_request_time[0] = time.time()


def fetch_with_retry(func, symbol, max_retries=MAX_RETRIES, base_delay=BASE_BACKOFF_SECONDS):
    for attempt in range(max_retries):
        _rate_limited_wait()
        try:
            return func()
        except Exception as e:
            msg = str(e)
            is_rate_limit = ("Too Many Requests" in msg) or ("Rate limited" in msg) or ("429" in msg)
            if is_rate_limit and attempt < max_retries - 1:
                delay = base_delay * (2 ** attempt) + random.uniform(0, 2)
                print(f"⏳ {symbol} → rate limited, retrying in {delay:.1f}s")
                time.sleep(delay)
                continue
            raise
    raise RuntimeError(f"{symbol} → exceeded max retries")


# ─────────────────────────────────────────
# STOCK LIST (10 stocks for testing — replace with your full list later)
# ─────────────────────────────────────────
YSTOCKS=['AARTIDRUGS.NS','AARTIIND.NS','ACI.NS','ADVENZYMES.NS','AEGISVOPAK.NS','AEQUS.NS','AEROENTER.NS','AEROFLEX.NS','AEROPLANE.NS','AFCONS.NS','AGIIL.NS','AHLUCONT.NS','AJMERA.NS','ALEMBICLTD.NS','ALGOQUANT.NS','ANANTRAJ.NS','ANDHRAPAP.NS','ANDHRSUGAR.NS','AONESTEELS.NS','APCOTEXIND.NS','APEX.NS','APOLLO.NS','APOLLOPIPE.NS','APOLLOTYRE.NS','ARCIL.NS','ARFIN.NS','ARIHANTCAP.NS','ARIS.NS','ARKADE.NS','ARMEE.NS','ARTEMISMED.NS','ARVIND.NS','ASHAPURMIN.NS','ASHOKA.NS','ASIANENE.NS','ATGL.NS','AURUM.NS','AVANTEL.NS','AVL.NS','AVTNPL.NS','AWHCL.NS','AWL.NS','AYMSYNTEX.NS','BAGMANE.NS','BAJAJCON.NS','BAJAJHCARE.NS','BAJEL.NS','BALMLAWRIE.NS','BALUFORGE.NS','BANSALWIRE.NS','BECTORFOOD.NS','BELRISE.NS','BEPL.NS','BERGEPAINT.NS','BFUTILITIE.NS','BHARATSE.NS','BIKAJI.NS','BIOCON.NS','BIRET.NS','BLACKBUCK.NS','BLEL.NS','BLKASHYAP.NS','BLS.NS','BLSE.NS','BLSPOLY.NS','BLUEJET.NS','BLUSPRING.NS','BODALCHEM.NS','BOMDYEING.NS','BONDADA.NS','BOROLTD.NS','BORORENEW.NS','BRIGHOTEL.NS','BSOFT.NS','BUILDPRO.NS','CAMLINFINE.NS','CAMPUS.NS','CANHLIFE.NS','CANTABIL.NS','CAPACITE.NS','CAPINVIT.NS','CASTROLIND.NS','CCAVENUE.NS','CEIGALL.NS','CELLO.NS','CHAMBLFERT.NS','CIEINDIA.NS','CMPDI.NS','CMRGREEN.NS','CMSINFO.NS','COHANCE.NS','COMSYN.NS','CONCOR.NS','CONFIPET.NS','CORDELIA.NS','CRAMC.NS','CROMPTON.NS','CRYSTALCP.NS','CUPID.NS','DABUR.NS','DALMIASUG.NS','DAMCAPITAL.NS','DBCORP.NS','DBOL.NS','DBREALTY.NS','DCAL.NS','DCXINDIA.NS','DECNGOLD.NS','DEEDEV.NS','DEEPA.NS','DELHIVERY.NS','DELTACORP.NS','DHAMPURSUG.NS','DWARKESH.NS','E2E.NS','EBGNG.NS','EIEL.NS','EIHOTEL.NS','EKC.NS','ELECON.NS','ELECTCAST.NS','ELEVATE.NS','ELLEN.NS','EMAMILTD.NS','EMIL.NS','EMMVEE.NS','EMSLIMITED.NS','EMUDHRA.NS','ENGINERSIN.NS','EPACK.NS','EPACKPEB.NS','EPL.NS','EUREKAFORB.NS','EUROPRATIK.NS','EXIDEIND.NS','FDC.NS','FEDDERSHOL.NS','FILATEX.NS','FINPIPE.NS','FIRSTCRY.NS','FIVESTAR.NS','FOODLINK.NS','FSL.NS','FUSIONCX.NS','GAEL.NS','GAJA.NS','GANDHAR.NS','GARUDA.NS','GATEWAY.NS','GENESYS.NS','GENUSPOWER.NS','GEOJITFSL.NS','GHCL.NS','GHCLTEXTIL.NS','GICRE.NS','GIPCL.NS','GKENERGY.NS','GKSL.NS','GLASSWALL.NS','GMDCLTD.NS','GNA.NS','GNFC.NS','GOCOLORS.NS','GODIGIT.NS','GOKULAGRO.NS','GOLDIAM.NS','GOODLUCK.NS','GOPAL.NS','GPIL.NS','GPPL.NS','GRAUWEIL.NS','GREAVESCOT.NS','GREENLAM.NS','GREENPANEL.NS','GREENPLY.NS','GRMOVER.NS','GSFC.NS','GSPCROP.NS','GSPLTRANS.NS','GUJENERGY.NS','HAPPSTMNDS.NS','HDFIRE.NS','HEGAM.NS','HEIDELBERG.NS','HEMIPROP.NS','HERITGFOOD.NS','HEROMOTORS.NS','HEXT.NS','HFCL.NS','HIKAL.NS','HINDCOPPER.NS','HINDOILEXP.NS','HINDWAREAP.NS','HITECH.NS','HONASA.NS','HUBTOWN.NS','HUHTAMAKI.NS','ICICILIFE.NS','IEX.NS','IFCI.NS','IGIL.NS','IGL.NS','IIFLCAPS.NS','INDIACEM.NS','INDIAGLYCO.NS','INDOCO.NS','INDSWFTLAB.NS','INDUSINVIT.NS','INFOBEAN.NS','INOXGREEN.NS','INOXWIND.NS','INTERARCH.NS','IOLCP.NS','IONEXCHANG.NS','IRCON.NS','IRCTC.NS','IRISDOREME.NS','ITCHOTELS.NS','ITI.NS','IVALUE.NS','IXIGO.NS','JAGRAN.NS','JAIBALAJI.NS','JAICORPLTD.NS','JAINREC.NS','JAMNAAUTO.NS','JASH.NS','JAYBARMARU.NS','JAYKAY.NS','JAYNECOIND.NS','JGCHEM.NS','JINDALSAW.NS','JINDRILL.NS','JKLAKSHMI.NS','JKPAPER.NS','JKSHAH.NS','JKTYRE.NS','JLHL.NS','JMFINANCIL.NS','JSLL.NS','JSWCEMENT.NS','JSWDULUX.NS','JTLIND.NS','JWL.NS','JYOTHYLAB.NS','KALAMANDIR.NS','KANSAINER.NS','KARAMTARA.NS','KEC.NS','KIRIINDUS.NS','KISSHT.NS','KLBRENG-B.NS','KMCSHIL.NS','KNACK.NS','KNRCON.NS','KOLTEPATIL.NS','KOPRAN.NS','KPEL.NS','KPITTECH.NS','KRBL.NS','KROSS.NS','KRT.NS','KUSUMGAR.NS','LALITHAA.NS','LASERPOWER.NS','LATENTVIEW.NS','LCL.NS','LEAPIND.NS','LLOYDSENGG.NS','LLOYDSENT.NS','LOTUSDEV.NS','LTFOODS.NS','LUMINO.NS','LXCHEM.NS','MAHLIFE.NS','MAHLOG.NS','MAHSEAMLES.NS','MANAKCOAT.NS','MANAKSTEEL.NS','MANALIPETC.NS','MANINFRA.NS','MANYAVAR.NS','MARINE.NS','MARKSANS.NS','MARSONS.NS','MASTERTR.NS','MEDIASSIST.NS','MENONBE.NS','MIDHANI.NS','MILKYMIST.NS','MMTC.NS','MOBIKWIK.NS','MOIL.NS','MOL.NS','MOREPENLAB.NS','MOSCHIP.NS','MRPL.NS','MUKANDLTD.NS','MUNJALAU.NS','NACLIND.NS','NATIONALUM.NS','NAVA.NS','NAVKARCORP.NS','NAVNETEDUL.NS','NAZARA.NS','NBCC.NS','NCC.NS','NELCAST.NS','NEWGEN.NS','NHIT.NS','NIACL.NS','NIITLTD.NS','NIITMTS.NS','NITCO.NS','NIVABUPA.NS','NMDC.NS','NOCIL.NS','NRBBEARING.NS','NRL.NS','NUVOCO.NS','NXST.NS','NXT-INFRA.NS','OAL.NS','OIL.NS','ONEPOINT.NS','ORIANA.NS','ORICONENT.NS','ORIENTCABL.NS','ORIENTCEM.NS','ORIENTELEC.NS','ORIENTHOT.NS','OSWALPUMPS.NS','PACEDIGITK.NS','PANACEABIO.NS','PANAMAPET.NS','PANORAMA.NS','PARACABLES.NS','PARAGMILK.NS','PARKHOSPS.NS','PATANJALI.NS','PDSL.NS','PENIND.NS','PETRONET.NS','PGINVIT.NS','PICCADIL.NS','PINELABS.NS','PNCINFRA.NS','PNGSREVA.NS','POCL.NS','PPLPHARMA.NS','PRABHA.NS','PRAJIND.NS','PRAKASH.NS','PRANAV.NS','PRINCEPIPE.NS','PROZONER.NS','PRSMJOHNSN.NS','PTC.NS','PWL.NS','QUESS.NS','RAILTEL.NS','RAJOOENG.NS','RALLIS.NS','RAMCOIND.NS','RATNAVEER.NS','RCF.NS','REDINGTON.NS','REDTAPE.NS','REFEX.NS','RELAXO.NS','RELIGARE.NS','RELINFRA.NS','RESPONIND.NS','RGL.NS','RHIM.NS','RIIT.NS','RIR.NS','RITES.NS','ROLEXRINGS.NS','ROTO.NS','ROUTE.NS','RSL.NS','RSYSTEMS.NS','RVNL.NS','SAIL.NS','SAIPARENT.NS','SAKSOFT.NS','SAMBHV.NS','SAMHI.NS','SANDHAR.NS','SANDUMA.NS','SANGHVIMOV.NS','SANSTAR.NS','SAPPHIRE.NS','SARDAEN.NS','SCI.NS','SDBL.NS','SEIL.NS','SERVOTECH.NS','SETL.NS','SFCTECH.NS','SHADOWFAX.NS','SHAKTIPUMP.NS','SHALBY.NS','SHALPAINTS.NS','SHANKESH.NS','SHANTIGOLD.NS','SHAREINDIA.NS','SHIPROCKET.NS','SHK.NS','SHREEPUSHK.NS','SHRINGARMS.NS','SHRIRAMPPS.NS','SHUKRAMED.NS','SILVERTUC.NS','SIRCA.NS','SKIPPER.NS','SKMEGGPROD.NS','SKYWAYS.NS','SMSPHARMA.NS','SMT.NS','SOLARWORLD.NS','SOMANYCERA.NS','SONATSOFTW.NS','SPARC.NS','SPMLINFRA.NS','SPORTKING.NS','SSWL.NS','STALLION.NS','STARCEMENT.NS','STEAMHOUSE.NS','STUDDS.NS','SULA.NS','SUMICHEM.NS','SUNFLAG.NS','SUNTECK.NS','SURAKSHA.NS','SURYAROSNI.NS','SUVEN.NS','SWANCORP.NS','SWARAJ.NS','SWIGGY.NS','SYNGENE.NS','TALBROAUTO.NS','TARIL.NS','TEMBO.NS','TEMPSENS.NS','TENNIND.NS','TEXINFRA.NS','TEXRAIL.NS','TFCILTD.NS','TGVSL.NS','THOMASCOOK.NS','THYROCARE.NS','TIMETECHNO.NS','TIRUPATIFL.NS','TNPETRO.NS','TRANSRAILL.NS','TRITURBINE.NS','TRIVENI.NS','TRIVENIPT.NS','TRUALT.NS','TTKPRESTIG.NS','TURTLEMINT.NS','TVSINVIT.NS','UDS.NS','UNIECOM.NS','UNITEDPOLY.NS','URBANCO.NS','USHAMART.NS','UTLSOLAR.NS','UTTAMSUGAR.NS','VAIBHAVGBL.NS','VARMORA.NS','VESUVIUS.NS','VGUARD.NS','VIDYAWIRES.NS','VIKRAMSOLR.NS','VIKRAN.NS','VINCOFE.NS','VIYASH.NS','VMARCIND.NS','VMM.NS','VRLLOG.NS','VTL.NS','WAKEFIT.NS','WALCHANNAG.NS','WEBELSOLAR.NS','WELSPUNLIV.NS','XTRANET.NS','YATRA.NS','ZAGGLE.NS','ZEEL.NS','ZETWERK.NS']


def convert_to_fyers(symbol):
    if symbol.endswith(".NS"):
        return f"NSE:{symbol.replace('.NS', '')}-EQ"
    return symbol


# Built once from YSTOCKS — e.g. "DANISH.NS" -> "NSE:DANISH-EQ".
FYERS_SYMBOL_MAP = {s: convert_to_fyers(s) for s in YSTOCKS}


# ─────────────────────────────────────────
# FALLBACK FETCH #1 — FYERS (primary, has today's session, needs valid token)
# ─────────────────────────────────────────
_FYERS_INVALID_SYMBOLS = set()


def fetch_missing_from_fyers(symbol, missing_dates):
    if not FYERS_AVAILABLE:
        return pd.DataFrame()

    fyers_symbol = FYERS_SYMBOL_MAP.get(symbol, convert_to_fyers(symbol))

    if fyers_symbol in _FYERS_INVALID_SYMBOLS:
        print(f"⏭️ {symbol} → skipping Fyers ({fyers_symbol} already flagged invalid), going to jugaad/NSE")
        return pd.DataFrame()

    start = min(missing_dates)
    end = max(missing_dates)
    try:
        resp = fyers.history(data={
            "symbol": fyers_symbol,
            "resolution": "D",
            "date_format": "1",
            "range_from": start.strftime("%Y-%m-%d"),
            "range_to": end.strftime("%Y-%m-%d"),
            "cont_flag": "1",
        })

        if not isinstance(resp, dict) or resp.get("s") != "ok":
            code = resp.get("code") if isinstance(resp, dict) else None
            if code == -300:
                print(f"⚠️ {symbol} → Fyers doesn't recognize {fyers_symbol} (code -300), won't retry this run")
                _FYERS_INVALID_SYMBOLS.add(fyers_symbol)
            else:
                print(f"⚠️ {symbol} → Fyers fallback error for {fyers_symbol}: {resp}")
            return pd.DataFrame()

        candles = resp.get("candles", [])
        if not candles:
            print(f"⚠️ {symbol} → Fyers fallback returned 0 candles for {fyers_symbol}")
            return pd.DataFrame()

        raw = pd.DataFrame(candles, columns=["Epoch", "Open", "High", "Low", "Close", "Volume"])
        raw["Datetime"] = (
            pd.to_datetime(raw["Epoch"], unit="s", utc=True)
            .dt.tz_convert(IST)
            .dt.tz_localize(None)
            .dt.normalize()
        )
        raw = raw[["Datetime", "Open", "High", "Low", "Close", "Volume"]]

        print(f"✅ {symbol} → Fyers fallback returned {len(raw)} row(s):")
        for _, r in raw.iterrows():
            print(f"    {r['Datetime'].date()} O={r['Open']:.2f} H={r['High']:.2f} L={r['Low']:.2f} C={r['Close']:.2f} V={int(r['Volume'])}")

        return raw
    except Exception as e:
        print(f"⚠️ {symbol} → Fyers fallback fetch failed: {e}")
        return pd.DataFrame()


# ─────────────────────────────────────────
# FALLBACK FETCH #2 — jugaad-data / NSE (secondary, older gaps only)
# ─────────────────────────────────────────
def fetch_missing_from_jugaad(symbol, missing_dates):
    base = symbol.replace(".NS", "")
    start = pd.Timestamp(min(missing_dates)).date()
    end = pd.Timestamp(max(missing_dates)).date()
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", category=UserWarning)
            raw = stock_df(symbol=base, from_date=start, to_date=end, series="EQ")
        if raw is None or raw.empty:
            return pd.DataFrame()
        raw = raw.rename(columns={
            "DATE": "Datetime", "OPEN": "Open", "HIGH": "High",
            "LOW": "Low", "CLOSE": "Close", "VOLUME": "Volume",
        })
        dt_series = pd.to_datetime(raw["Datetime"])
        if dt_series.dt.tz is not None:
            dt_series = dt_series.dt.tz_localize(None)
        raw["Datetime"] = dt_series
        raw = raw[["Datetime", "Open", "High", "Low", "Close", "Volume"]]

        print(f"✅ {symbol} → jugaad/NSE fallback returned {len(raw)} row(s):")
        for _, r in raw.iterrows():
            print(f"    {r['Datetime'].date()} O={r['Open']:.2f} H={r['High']:.2f} L={r['Low']:.2f} C={r['Close']:.2f} V={int(r['Volume'])}")

        return raw
    except Exception as e:
        print(f"⚠️ {symbol} → jugaad/NSE fallback fetch failed: {e}")
        return pd.DataFrame()


def fill_missing_trading_days(symbol, df, start_date, end_date):

    cal_end = min(end_date.date(), datetime.now().date())
    sched = NSE_CAL.schedule(start_date=start_date.date(), end_date=cal_end)
    expected_days = set(sched.index.date)
    have_days = set(pd.to_datetime(df["Datetime"]).dt.date) if not df.empty else set()

    cutoff = datetime.now().date() - timedelta(days=FALLBACK_LOOKBACK_DAYS)
    missing = sorted(pd.Timestamp(d).date() for d in (expected_days - have_days) if pd.Timestamp(d).date() >= cutoff)
    if not missing:
        return df, []

    print(f"🔁 {symbol} → yfinance missing {len(missing)} recent session(s): {missing}")
    merged = df

    fb1 = fetch_missing_from_fyers(symbol, missing)
    if not fb1.empty:
        merged = pd.concat([merged, fb1], ignore_index=True)
        merged = merged.drop_duplicates(subset="Datetime").sort_values("Datetime").reset_index(drop=True)

    still_missing = sorted(d for d in (expected_days - set(pd.to_datetime(merged["Datetime"]).dt.date)) if d >= cutoff) if not merged.empty else missing
    if still_missing:
        print(f"🔁 {symbol} → still missing {len(still_missing)} after Fyers, trying jugaad/NSE for: {still_missing}")
        fb2 = fetch_missing_from_jugaad(symbol, still_missing)
        if not fb2.empty:
            merged = pd.concat([merged, fb2], ignore_index=True)
            merged = merged.drop_duplicates(subset="Datetime").sort_values("Datetime").reset_index(drop=True)

    final_missing = sorted(d for d in (expected_days - set(pd.to_datetime(merged["Datetime"]).dt.date)) if d >= cutoff) if not merged.empty else missing
    if final_missing:
        print(f"⚠️ {symbol} → still missing after both fallbacks: {final_missing}")
    else:
        print(f"✅ {symbol} → all recent sessions now present after fallback merge")

    return merged, final_missing


# ─────────────────────────────────────────
# FETCH — DAILY CANDLES (yfinance, backfilled from Fyers/NSE if needed)
# ─────────────────────────────────────────
def fetch_yfinance(symbol):
    """returns (df, final_missing) — final_missing is the list of
    trading-day dates that could not be fetched from ANY source."""
    try:
        end_date = datetime.now() + timedelta(days=1)
        start_date = end_date - timedelta(days=FETCH_CALENDAR_DAYS)

        def _do_fetch():
            return yf.Ticker(symbol).history(
                start=start_date.strftime("%Y-%m-%d"),
                end=end_date.strftime("%Y-%m-%d"),
                interval="1d",
                auto_adjust=False,
            )

        df = fetch_with_retry(_do_fetch, symbol)
        if df is None or df.empty:
            df = pd.DataFrame()
        else:
            df = df.reset_index()
            if "Datetime" not in df.columns and "Date" in df.columns:
                df = df.rename(columns={"Date": "Datetime"})
            df = df[["Datetime", "Open", "High", "Low", "Close", "Volume"]].dropna()
            dt_series = pd.to_datetime(df["Datetime"])
            if dt_series.dt.tz is not None:
                dt_series = dt_series.dt.tz_localize(None)
            df["Datetime"] = dt_series

        df, final_missing = fill_missing_trading_days(symbol, df, start_date, end_date)

        if df.empty:
            print(f"⚠️ No data at all (yfinance + NSE) for {symbol}")
        return df, final_missing
    except Exception as e:
        print(f"❌ fetch failed for {symbol}: {e}")
        return pd.DataFrame(), []


def fetch_live_ltp(symbol):
    """Real-time tick via fast_info — daily 'Close' for today is often stale intraday."""
    try:
        def _do_fetch():
            fi = yf.Ticker(symbol).fast_info
            for key in ("last_price", "lastPrice", "regularMarketPrice"):
                try:
                    val = fi[key]
                    if val is not None:
                        return float(val)
                except Exception:
                    continue
            return None
        return fetch_with_retry(_do_fetch, symbol)
    except Exception as e:
        print(f"⚠️ {symbol} → live LTP fetch failed: {e}")
        return None


def process_symbol(symbol):
    df, final_missing = fetch_yfinance(symbol)
    if df.empty:
        return []
    market_open_now = is_market_open()
    live_ltp = fetch_live_ltp(symbol) if market_open_now else None
    return evaluate_conditions(df, symbol, live_ltp, market_open_now, missing_dates=final_missing)


# ─────────────────────────────────────────
# SUPERTREND (Wilder ATR) — used on DAILY candles
# ─────────────────────────────────────────
def compute_supertrend(ohlc, period=14, multiplier=2):
    df = ohlc.copy()
    high, low, close = df['High'], df['Low'], df['Close']
    prev_close = close.shift(1)

    tr = pd.concat([
        (high - low), (high - prev_close).abs(), (low - prev_close).abs()
    ], axis=1).max(axis=1)

    atr = pd.Series(index=df.index, dtype='float64')
    if len(tr) >= period:
        atr.iloc[period - 1] = tr.iloc[0:period].mean()
        for i in range(period, len(tr)):
            atr.iloc[i] = (atr.iloc[i - 1] * (period - 1) + tr.iloc[i]) / period

    hl2 = (high + low) / 2
    upperband = hl2 + multiplier * atr
    lowerband = hl2 - multiplier * atr

    final_upperband = pd.Series(index=df.index, dtype='float64')
    final_lowerband = pd.Series(index=df.index, dtype='float64')
    supertrend = pd.Series(index=df.index, dtype='float64')
    direction = pd.Series(index=df.index, dtype='float64')
    start = period - 1

    for i in range(len(df)):
        if i < start:
            continue
        if i == start:
            final_upperband.iloc[i] = upperband.iloc[i]
            final_lowerband.iloc[i] = lowerband.iloc[i]
            direction.iloc[i] = 1 if close.iloc[i] >= final_lowerband.iloc[i] else -1
            supertrend.iloc[i] = final_lowerband.iloc[i] if direction.iloc[i] == 1 else final_upperband.iloc[i]
            continue

        final_upperband.iloc[i] = min(upperband.iloc[i], final_upperband.iloc[i - 1]) if close.iloc[i - 1] <= final_upperband.iloc[i - 1] else upperband.iloc[i]
        final_lowerband.iloc[i] = max(lowerband.iloc[i], final_lowerband.iloc[i - 1]) if close.iloc[i - 1] >= final_lowerband.iloc[i - 1] else lowerband.iloc[i]

        prev_dir = direction.iloc[i - 1]
        direction.iloc[i] = (-1 if close.iloc[i] < final_lowerband.iloc[i] else 1) if prev_dir == 1 else (1 if close.iloc[i] > final_upperband.iloc[i] else -1)
        supertrend.iloc[i] = final_lowerband.iloc[i] if direction.iloc[i] == 1 else final_upperband.iloc[i]

    df['ATR'] = atr
    df['Supertrend'] = supertrend
    df['ST_Direction'] = direction
    return df


def confirm_supertrend_direction(st_df):
    """
    Asymmetric confirmation (used for the DAILY Supertrend):
      - Flip to GREEN (raw == 1): accepted IMMEDIATELY, no confirmation wait.
      - Flip to RED   (raw == -1): held as pending until a later close actually
        breaks below the break-candle's low.
    """
    df = st_df.copy()
    n = len(df)
    raw_dir = df['ST_Direction'].values
    closes = df['Close'].values
    lows = df['Low'].values
    confirmed = [None] * n

    valid_positions = [i for i in range(n) if pd.notna(raw_dir[i])]
    if not valid_positions:
        df['ST_Direction_Confirmed'] = confirmed
        return df

    start = valid_positions[0]
    confirmed[start] = raw_dir[start]

    i = start + 1
    while i < n:
        prev_conf = confirmed[i - 1]
        raw = raw_dir[i]

        if pd.isna(raw):
            confirmed[i] = prev_conf
            i += 1
            continue

        if raw == prev_conf:
            confirmed[i] = prev_conf
            i += 1
            continue

        # ── Flip detected ──
        if raw == 1:
            confirmed[i] = 1
            i += 1
            continue

        # raw == -1 → Flip to RED → apply confirmation-lag logic
        break_idx = i
        break_level = lows[break_idx]

        confirmed[break_idx] = prev_conf
        j = break_idx + 1
        resolved_dir = None

        while j < n:
            raw_j = raw_dir[j]
            if pd.isna(raw_j):
                confirmed[j] = prev_conf
                j += 1
                continue

            if raw_j == 1:
                resolved_dir = 1
                break

            if closes[j] < break_level:
                resolved_dir = -1
                break
            else:
                confirmed[j] = prev_conf
                j += 1

        if resolved_dir is not None:
            for k in range(break_idx, j + 1):
                confirmed[k] = resolved_dir
            i = j + 1
        else:
            i = n

    df['ST_Direction_Confirmed'] = confirmed
    return df


# ─────────────────────────────────────────
# DAILY SUPERTREND ON A SPECIFIC DATE (e.g. the FinalAcceptedDate candle)
# ─────────────────────────────────────────
def get_daily_st_on_date(st_df, target_date):
    """
    Returns (supertrend_value, real_color, adjusted_color) for the daily candle on target_date.
      real_color     → raw Supertrend direction (what a chart indicator shows)
      adjusted_color → the confirmation-adjusted colour
    """
    if st_df is None or st_df.empty:
        return None, "NA", "NA"
    ts = pd.Timestamp(target_date)
    if ts not in st_df.index:
        return None, "NA", "NA"
    row = st_df.loc[ts]
    val = round(float(row['Supertrend']), 2) if pd.notna(row['Supertrend']) else None
    raw_dir, conf_dir = row['ST_Direction'], row['ST_Direction_Confirmed']
    real = "NA" if pd.isna(raw_dir) else ("Green" if raw_dir == 1 else "Red")
    adj = "NA" if (conf_dir is None or pd.isna(conf_dir)) else ("Green" if conf_dir == 1 else "Red")
    return val, real, adj


def is_st_red_to_green_flip(st_df, target_date):
    """
    True only when the candle on target_date has REAL Supertrend GREEN and the
    candle right before it had REAL Supertrend RED (i.e. the flip candle itself).
    """
    if st_df is None or st_df.empty:
        return False
    ts = pd.Timestamp(target_date)
    if ts not in st_df.index:
        return False
    pos = st_df.index.get_loc(ts)
    if pos == 0:
        return False
    cur_dir = st_df['ST_Direction'].iloc[pos]
    prev_dir = st_df['ST_Direction'].iloc[pos - 1]
    return bool(pd.notna(cur_dir) and pd.notna(prev_dir) and prev_dir == -1 and cur_dir == 1)


# ─────────────────────────────────────────
# PREV-5-CANDLE EMA STATS (for Prev5Close / Prev5EMALines columns)
# ─────────────────────────────────────────
def compute_prev5_ema_stats(daily, accepted_date, window=PREV_CANDLES_WINDOW):
    """
    Looks at the last `window` daily candles ENDING ON (and including) the FinalAcceptedDate candle.

      close_count      → how many of those candles CLOSED above the 10 EMA (daily Low EMA)
      ema_lines_label  → "Touched" if EVERY candle touched BOTH the 10 EMA and 20 EMA
                         (wick included), else "Not touched"
    """
    matches = daily.index[daily['Date'] == pd.Timestamp(accepted_date)]
    if len(matches) == 0:
        return None, "NA"

    end_pos = matches[0]
    start_pos = max(0, end_pos - window + 1)
    win = daily.iloc[start_pos:end_pos + 1]

    close_count = 0
    all_touched = True

    for _, c in win.iterrows():
        ema10 = c['EMA10_Low_Full']
        ema20 = c['EMA20_Low_Full']

        if pd.notna(ema10) and c['Close'] > ema10:
            close_count += 1

        if pd.isna(ema10) or pd.isna(ema20):
            all_touched = False
            continue
        touched_10 = c['Low'] <= ema10 <= c['High']
        touched_20 = c['Low'] <= ema20 <= c['High']
        if not (touched_10 and touched_20):
            all_touched = False

    return close_count, ("Touched" if all_touched else "Not touched")


# ─────────────────────────────────────────
# ENTRY MOVE CHECK (UpDownMove column)
# ─────────────────────────────────────────
def _days_txt(n):
    return f"{n} day" if n == 1 else f"{n} days"


def compute_entry_move(daily, accepted_date, move_pct=ENTRY_MOVE_PCT):
    """
    Entry = OPEN of the candle right AFTER the FinalAcceptedDate candle.
    From that entry price we look for the first +9% and the first -9%.
    Day 1 = the entry candle itself.

    Returns (label, entry_date, entry_price, up_hit_date, down_hit_date)
    """
    matches = daily.index[daily['Date'] == pd.Timestamp(accepted_date)]
    if len(matches) == 0:
        return "NA", None, None, None, None

    entry_pos = matches[0] + 1
    if entry_pos >= len(daily):
        return "Pending - no entry candle yet", None, None, None, None

    entry_date = daily['Date'].iloc[entry_pos].date()
    entry_price = float(daily['Open'].iloc[entry_pos])
    up_level = entry_price * (1 + move_pct)
    down_level = entry_price * (1 - move_pct)
    EPS = 1e-9

    up_day, down_day = None, None
    up_hit_date, down_hit_date = None, None
    for k in range(entry_pos, len(daily)):
        day_n = k - entry_pos + 1
        if up_day is None and daily['High'].iloc[k] >= up_level - EPS:
            up_day = day_n
            up_hit_date = daily['Date'].iloc[k].date()
        if down_day is None and daily['Low'].iloc[k] <= down_level + EPS:
            down_day = day_n
            down_hit_date = daily['Date'].iloc[k].date()
        if up_day is not None and down_day is not None:
            break

    total_days = len(daily) - entry_pos
    details = (entry_date, round(entry_price, 2), up_hit_date, down_hit_date)

    if up_day is None and down_day is None:
        return (f"No {move_pct*100:.0f}% move yet ({_days_txt(total_days)})",) + details

    if up_day is not None and down_day is not None and up_day == down_day:
        return (f"BOTH hit same day ({_days_txt(up_day)}), order unclear",) + details

    if down_day is None or (up_day is not None and up_day < down_day):
        return (f"UP in {_days_txt(up_day)}",) + details

    if up_day is None:
        return (f"DOWN in {_days_txt(down_day)}, not recovered yet",) + details
    return (f"DOWN in {_days_txt(down_day)}, recovered in {_days_txt(up_day - down_day)}",) + details


# ─────────────────────────────────────────
# CONDITION CHECKER
# ─────────────────────────────────────────
def evaluate_conditions(df, name, live_ltp=None, market_open_now=None, missing_dates=None):
    results = []
    found = False

    if market_open_now is None:
        market_open_now = is_market_open()

    missing_dates = missing_dates or []
    if missing_dates:
        data_status = f"⚠️ missing {len(missing_dates)} session(s): {missing_dates}"
    else:
        data_status = "no missing data ✅"

    ist_now = get_ist_now()
    today_norm = pd.Timestamp(ist_now.date())

    df = df.copy()
    df['Date'] = pd.to_datetime(df['Datetime']).dt.normalize()

    daily = df.groupby('Date').agg(
        Open=('Open', 'first'), High=('High', 'max'),
        Low=('Low', 'min'), Close=('Close', 'last'), Volume=('Volume', 'sum')
    ).reset_index().sort_values('Date').reset_index(drop=True)

    daily['Volume'] = daily['Volume'].fillna(0)
    daily = daily[daily['Volume'] > 0].reset_index(drop=True)

    daily = daily[daily['Date'].apply(is_trading_day)].reset_index(drop=True)

    if len(daily) < 3:
        return results

    last_available_date = daily['Date'].iloc[-1]
    days_stale = (today_norm - last_available_date).days
    if days_stale > 7:
        print(f"⚠️ {name} → data stale ({last_available_date.date()}, {days_stale}d old) — skipping")
        return results

    last_row_is_today = last_available_date == today_norm
    today_still_forming = last_row_is_today and market_open_now

    # 10 EMA on daily LOW + 200 EMA on daily CLOSE — exclude today's still-forming candle while market is open
    daily_closed = daily.iloc[:-1] if (today_still_forming and len(daily) > 1) else daily
    daily_closed = daily_closed.copy()
    daily_closed['EMA10_Low'] = daily_closed['Low'].ewm(span=EMA_LENGTH, adjust=False, min_periods=EMA_LENGTH).mean()
    daily_closed['EMA200_Close'] = daily_closed['Close'].ewm(span=EMA200_LENGTH, adjust=False, min_periods=EMA200_LENGTH).mean()

    current_ema_ref = daily_closed['EMA10_Low'].iloc[-1] if len(daily_closed) > 0 else None
    current_ema200_ref = daily_closed['EMA200_Close'].iloc[-1] if len(daily_closed) > 0 else None
    ema_ref_date = daily_closed['Date'].iloc[-1] if len(daily_closed) > 0 else None

    if not market_open_now:
        current_price = daily['Close'].iloc[-1]
        price_source = "today's close (market closed)"
    elif live_ltp is not None:
        current_price = live_ltp
        price_source = "live LTP"
    else:
        current_price = daily['Close'].iloc[-1]
        price_source = "last close (live fetch failed)"

    daily_st = (
        compute_supertrend(
            daily_closed.set_index('Date')[['Open', 'High', 'Low', 'Close']],
            SUPERTREND_PERIOD, SUPERTREND_MULTIPLIER
        )
        if len(daily_closed) >= SUPERTREND_PERIOD else None
    )
    if daily_st is not None:
        daily_st = confirm_supertrend_direction(daily_st)

    current_st_val, current_st_color, current_above_st = None, "NA", False
    if daily_st is not None and not daily_st.empty:
        last_daily_st_row = daily_st.iloc[-1]
        if pd.notna(last_daily_st_row['Supertrend']) and pd.notna(last_daily_st_row['ST_Direction_Confirmed']):
            current_st_val = last_daily_st_row['Supertrend']
            current_st_color = "Green" if last_daily_st_row['ST_Direction_Confirmed'] == 1 else "Red"
            current_above_st = last_daily_st_row['ST_Direction_Confirmed'] == 1

    current_st_real_color = "NA"
    if daily_st is not None and not daily_st.empty:
        _raw_dir_last = daily_st.iloc[-1]['ST_Direction']
        if pd.notna(_raw_dir_last):
            current_st_real_color = "Green" if _raw_dir_last == 1 else "Red"

    current_passes_ema = pd.notna(current_ema_ref) and current_price > current_ema_ref
    crossed_label = "LTP crossed 10EMA ✅" if current_passes_ema else "LTP NOT crossed 10EMA ❌"
    ema_ref_str = f"{current_ema_ref:.2f}" if pd.notna(current_ema_ref) else "NA"
    current_st_str = f"{current_st_val:.2f}({current_st_color})" if current_st_val is not None else "NA"
    above_st_label = "LTP above Daily ST ✅" if current_above_st else "LTP NOT above Daily ST ❌"

    # current LTP vs 200EMA(Close)
    if pd.notna(current_ema200_ref):
        current_vs_200 = "Above 200EMA" if current_price >= current_ema200_ref else "Below 200EMA"
        current_ema200_str = f"{current_ema200_ref:.2f}"
    else:
        current_vs_200 = "NA (not enough history)"
        current_ema200_str = "NA"

    print(
        f"▶️ {name} → LTP={current_price:.2f} ({price_source}) | "
        f"10EMA(Low) as of {ema_ref_date.date() if ema_ref_date is not None else 'NA'}={ema_ref_str} | {crossed_label} | "
        f"200EMA(Close)={current_ema200_str} ({current_vs_200}) | "
        f"CurrentDailyST={current_st_str} | {above_st_label} | DataCheck: {data_status}"
    )

    # Causal (no future leakage) EMA series, for per-event checks
    daily['EMA10_Low_Full'] = daily['Low'].ewm(span=EMA_LENGTH, adjust=False, min_periods=EMA_LENGTH).mean()
    daily['EMA20_Low_Full'] = daily['Low'].ewm(span=20, adjust=False, min_periods=20).mean()
    daily['EMA50_Low_Full'] = daily['Low'].ewm(span=EMA50_LENGTH, adjust=False, min_periods=EMA50_LENGTH).mean()
    daily['EMA200_Close_Full'] = daily['Close'].ewm(span=EMA200_LENGTH, adjust=False, min_periods=EMA200_LENGTH).mean()

    daily_st_full = None
    if len(daily) >= SUPERTREND_PERIOD:
        daily_st_full = compute_supertrend(
            daily.set_index('Date')[['Open', 'High', 'Low', 'Close']],
            SUPERTREND_PERIOD, SUPERTREND_MULTIPLIER
        )
        daily_st_full = confirm_supertrend_direction(daily_st_full)
    start_idx = max(1, len(daily) - LOOKBACK_SESSIONS)

    for i in range(start_idx, len(daily)):
        today_row = daily.iloc[i]
        prev_row = daily.iloc[i - 1]
        today_date = today_row['Date']
        prev_low = prev_row['Low']
        prev_close, prev_open = prev_row['Close'], prev_row['Open']
        prev_color = "Green" if prev_close > prev_open else "Red"
        prev2_color = "NA"
        if i - 2 >= 0:
            p2 = daily.iloc[i - 2]
            prev2_color = "Green" if p2['Close'] > p2['Open'] else "Red"

        condition_candle_color = "Green" if today_row['Close'] > today_row['Open'] else "Red"

        if today_row['Open'] > prev_low:
            continue

        gap = round(prev_low - today_row['Open'], 2)

        # Own-day EMA values for this specific event
        if today_date == last_available_date and today_still_forming:
            event_price, event_ema, event_ema_date = current_price, current_ema_ref, ema_ref_date
            event_ema200 = current_ema200_ref
        else:
            event_price = today_row['Close']
            event_ema = daily.loc[i, 'EMA10_Low_Full']
            event_ema_date = today_date
            event_ema200 = daily.loc[i, 'EMA200_Close_Full']

        event_passes_ema = pd.notna(event_ema) and event_price > event_ema
        event_ema_str = f"{event_ema:.2f}" if pd.notna(event_ema) else "NA"

        # ── 200EMA(Close) zone of the gap-down candle ──
        if pd.isna(event_ema200):
            ema200_zone = "NA"
            event_vs_200_label = "NA (not enough history)"
            event_200_dist_pct = None
        else:
            ema200_zone = "Below" if event_price < event_ema200 else "Above"
            event_vs_200_label = f"{ema200_zone} 200EMA"
            event_200_dist_pct = round((event_price / event_ema200 - 1) * 100, 2)

        # Below 200EMA → NO supertrend wait. Above 200EMA (or 200EMA unavailable) → supertrend green needed.
        require_st = (ema200_zone != "Below")

        # Below 200EMA → accepted candle must also CLOSE above 50EMA(Low).
        require_50 = REQUIRE_ABOVE_50EMA_BELOW_200 and (ema200_zone == "Below")

        if condition_candle_color == "Red":
            if today_date == last_available_date and today_still_forming:
                ema_ref_price = current_price
            else:
                ema_ref_price = today_row['Close']
        else:
            ema_ref_price = today_row['Open']

        ema_distance_pct = round((ema_ref_price / event_ema - 1) * 100, 2) if pd.notna(event_ema) else None

        # Price condition: a later close >= PrevDay High minus tolerance band.
        use_tolerance = True
        if STRICT_IF_BELOW_10EMA and not event_passes_ema:
            use_tolerance = False

        if event_passes_ema:
            ema_pct = round((event_price / event_ema - 1) * 100, 2)
            confirmed_by = f"own-day 10EMA(Low) ({ema_pct:+.2f}%)"
        else:
            confirmed_by = f"own-day 10EMA={event_ema_str} not passed"

        breakout_threshold = prev_row['High'] * (1 - BREAKOUT_TOLERANCE_PCT) if use_tolerance else prev_row['High']

        # Scan later candles:
        #   BELOW 200EMA : candidate = first candle meeting the price condition AND closing above 50EMA(Low)
        #                  (no Supertrend check). If price is met while close <= 50EMA(Low), keep waiting.
        #                  If the candidate is the FIRST close above 50EMA(Low) it's only a TRIGGER candle:
        #                  accept on the next candle that closes ABOVE the trigger candle's HIGH.
        #   ABOVE 200EMA : candle must meet the price condition AND real Supertrend must be GREEN.
        #                  If price is met while ST is red (price below Supertrend), we wait for the
        #                  RED -> GREEN flip and accept the first candle where both are true.
        breakout_confirmed, breakout_date, breakout_close = False, None, None
        first_price_met_date = None
        st_blocked_dates = []
        ema50_blocked_dates = []
        trigger_date, trigger_high = None, None          # trigger candle info (below-200EMA branch)
        trigger_confirmed = False
        for j in range(i + 1, len(daily)):
            later_row = daily.iloc[j]
            price_ok = (later_row['Close'] >= breakout_threshold) if use_tolerance else (later_row['Close'] > breakout_threshold)
            if not price_ok:
                continue

            if first_price_met_date is None:
                first_price_met_date = later_row['Date']

            if not require_st:
                # ── Below 200EMA branch: extra 50EMA(Low) close check ──
                if require_50:
                    ema50_j = daily['EMA50_Low_Full'].iloc[j]
                    if pd.isna(ema50_j) or later_row['Close'] <= ema50_j:
                        ema50_blocked_dates.append(later_row['Date'].date())
                        continue

                    # Candidate passes price + 50EMA(Low). Is it the FIRST close above 50EMA(Low)
                    # since the gap-down candle (inclusive)?
                    if CONFIRM_ONLY_IF_FIRST_50EMA_CLOSE:
                        is_first_50_close = not any(
                            pd.notna(daily['EMA50_Low_Full'].iloc[m]) and daily['Close'].iloc[m] > daily['EMA50_Low_Full'].iloc[m]
                            for m in range(i, j)
                        )
                    else:
                        is_first_50_close = True

                    if CONFIRM_NEXT_CLOSE_ABOVE_TRIGGER_HIGH and is_first_50_close:
                        # This candle is only the TRIGGER. Lock onto it and wait for a later close above its HIGH.
                        trigger_date = later_row['Date']
                        trigger_high = float(later_row['High'])
                        for k in range(j + 1, len(daily)):
                            if daily['Close'].iloc[k] > trigger_high:
                                trigger_confirmed = True
                                breakout_confirmed = True
                                breakout_date = daily['Date'].iloc[k]
                                breakout_close = daily['Close'].iloc[k]
                                break
                        break  # stop scanning either way (confirmed or still pending)

                breakout_confirmed = True
                breakout_date = later_row['Date']
                breakout_close = later_row['Close']
                break

            st_dir_j = daily_st_full['ST_Direction'].iloc[j] if daily_st_full is not None else float('nan')
            if pd.notna(st_dir_j) and st_dir_j == 1:
                breakout_confirmed = True
                breakout_date = later_row['Date']
                breakout_close = later_row['Close']
                break

            st_blocked_dates.append(later_row['Date'].date())

        if not breakout_confirmed:
            if trigger_date is not None:
                print(
                    f"⛔ {name} → {today_date.date()} ({event_vs_200_label}) first close above 50EMA(Low) on {trigger_date.date()} "
                    f"(trigger High={trigger_high:.2f}) but no later close above that High yet — waiting, not accepted"
                )
            elif ema50_blocked_dates:
                print(
                    f"⛔ {name} → {today_date.date()} ({event_vs_200_label}) price condition met on {ema50_blocked_dates[0]} "
                    f"({len(ema50_blocked_dates)} candle(s)) but close was NOT above 50EMA(Low) — waiting for close above 50EMA, not accepted"
                )
            elif st_blocked_dates:
                print(
                    f"⛔ {name} → {today_date.date()} ({event_vs_200_label}) price condition met on {st_blocked_dates[0]} "
                    f"({len(st_blocked_dates)} candle(s)) but Supertrend was RED — waiting for RED→GREEN flip, not accepted"
                )
            else:
                print(
                    f"⛔ {name} → {today_date.date()} ({event_vs_200_label}) price never recovered to "
                    f"PrevDay High={prev_row['High']:.2f} (threshold {breakout_threshold:.2f}) — skipping"
                )
            continue

        if require_st and st_blocked_dates:
            print(
                f"⏳ {name} → {today_date.date()} price condition first met on {first_price_met_date.date()} "
                f"but Supertrend was RED — accepted later on {breakout_date.date()} after Supertrend turned GREEN"
            )

        if require_50 and ema50_blocked_dates:
            print(
                f"⏳ {name} → {today_date.date()} price condition first met on {first_price_met_date.date()} "
                f"but close was below 50EMA(Low) — first close above 50EMA(Low) on "
                f"{trigger_date.date() if trigger_date is not None else breakout_date.date()}"
            )

        if trigger_confirmed:
            print(
                f"🎯 {name} → {today_date.date()} trigger candle (first close above 50EMA(Low)) on {trigger_date.date()} "
                f"High={trigger_high:.2f} → accepted on {breakout_date.date()} (close {breakout_close:.2f} above trigger High)"
            )

        # How acceptance happened (goes to Excel)
        if not require_st:
            if require_50 and trigger_confirmed:
                acceptance_rule = ("Below 200EMA → PrevDay High w/ tolerance + first close above 50EMA(Low), "
                                   "then next close above that candle's High (no Supertrend wait)")
            elif require_50:
                acceptance_rule = "Below 200EMA → PrevDay High w/ tolerance + close above 50EMA(Low) (no Supertrend wait)"
            else:
                acceptance_rule = "Below 200EMA → PrevDay High w/ tolerance (no Supertrend wait)"
        elif st_blocked_dates:
            acceptance_rule = ("Above 200EMA → Supertrend RED→GREEN flip + PrevDay High w/ tolerance"
                               if ema200_zone == "Above" else
                               "200EMA NA → Supertrend RED→GREEN flip + PrevDay High w/ tolerance")
        else:
            acceptance_rule = ("Above 200EMA → PrevDay High w/ tolerance, Supertrend already GREEN"
                               if ema200_zone == "Above" else
                               "200EMA NA → PrevDay High w/ tolerance, Supertrend already GREEN")

        breakout_pct_vs_high = round((breakout_close / prev_row['High'] - 1) * 100, 2)

        if breakout_close > prev_row['High']:
            tag = f"Closed ABOVE ({breakout_pct_vs_high:+.2f}%)"
        else:
            tag = f"Closed NEAR BY ({breakout_pct_vs_high:+.2f}%)"

        stage2_icon = "✅" if event_passes_ema else "📌"
        print(
            f"{stage2_icon} {name} → Event on {today_date.date()} | {event_vs_200_label} | Confirmed by: {confirmed_by} | "
            f"Breakout: {tag} PrevDay High on {breakout_date.date()} | "
            f"EMA Distance ({'Close' if condition_candle_color == 'Red' else 'Open'} vs EMA)="
            f"{ema_distance_pct if ema_distance_pct is not None else 'NA'}% | "
            f"Candle={condition_candle_color}"
        )

        final_accepted_date = breakout_date
        print(
            f"🏁 {name} → FINAL ACCEPTED on {final_accepted_date.date()} and "
            f"condition date: {today_date.date()} | Rule: {acceptance_rule} | Data: {data_status}"
        )

        close_never_below_ema = True
        for k in range(i + 1, len(daily)):
            ema_chk = daily['EMA20_Low_Full'].iloc[k]
            close_chk = daily['Close'].iloc[k]
            if pd.notna(ema_chk) and close_chk < ema_chk:
                close_never_below_ema = False
                break
        close_never_below_ema_label = "Yes" if close_never_below_ema else "No"

        prev5_close_count, prev5_ema_lines = compute_prev5_ema_stats(daily, final_accepted_date)
        print(
            f"📊 {name} → Prev{PREV_CANDLES_WINDOW} candles up to {final_accepted_date.date()} | "
            f"Closed above 10EMA: {prev5_close_count}/{PREV_CANDLES_WINDOW} | EMA lines: {prev5_ema_lines}"
        )

        (up_down_move, entry_date_val, entry_price_val,
         up_hit_date_val, down_hit_date_val) = compute_entry_move(daily, final_accepted_date)

        acc_st_val, acc_st_real_color, acc_st_adj_color = get_daily_st_on_date(daily_st_full, final_accepted_date)
        st_flip_on_accepted = is_st_red_to_green_flip(daily_st_full, final_accepted_date)

        # 200EMA(Close) + 50EMA(Low) on the FinalAcceptedDate candle
        accepted_pos_list = daily.index[daily['Date'] == pd.Timestamp(final_accepted_date)]
        acc_ema200_val, acc_vs_200_label, acc_200_dist_pct = None, "NA", None
        acc_ema50_val, acc_vs_50_label, acc_50_dist_pct = None, "NA", None
        if len(accepted_pos_list) > 0:
            acc_pos = accepted_pos_list[0]
            _acc_ema200 = daily['EMA200_Close_Full'].iloc[acc_pos]
            _acc_ema50 = daily['EMA50_Low_Full'].iloc[acc_pos]
            _acc_close = daily['Close'].iloc[acc_pos]
            if pd.notna(_acc_ema200):
                acc_ema200_val = round(float(_acc_ema200), 2)
                acc_vs_200_label = "Above 200EMA" if _acc_close >= _acc_ema200 else "Below 200EMA"
                acc_200_dist_pct = round((_acc_close / _acc_ema200 - 1) * 100, 2)
            if pd.notna(_acc_ema50):
                acc_ema50_val = round(float(_acc_ema50), 2)
                acc_vs_50_label = "Above 50EMA(Low)" if _acc_close > _acc_ema50 else "Below 50EMA(Low)"
                acc_50_dist_pct = round((_acc_close / _acc_ema50 - 1) * 100, 2)

        is_up_or_recovered = up_down_move.startswith("UP in") or ", recovered in" in up_down_move
        if is_up_or_recovered and entry_price_val is not None:
            trade_entry_price = entry_price_val
            trade_exit_price = round(entry_price_val * (1 + ENTRY_MOVE_PCT), 2)
        else:
            trade_entry_price = None
            trade_exit_price = None

        if len(accepted_pos_list) > 0:
            formation_days = int(accepted_pos_list[0] - i)
            if formation_days <= 0:
                condition_formation_label = "Same day"
            elif formation_days == 1:
                condition_formation_label = "1 day ago"
            else:
                condition_formation_label = f"{formation_days} days ago"
        else:
            condition_formation_label = "NA"

        found = True
        results.append({
            "StockName": name,
            "ConditionMetDate": today_date.date(),
            "PriceGapDifference": gap,
            "Previous2DaysCandleColor": prev2_color,
            "PreviousDayCandleColor": prev_color,
            "ConditionCandleColor": condition_candle_color,
            "CurrentLTP": round(current_price, 2),
            "Current10EMA_Low": round(current_ema_ref, 2) if pd.notna(current_ema_ref) else None,
            "LTPCrossed10EMA": current_passes_ema,
            # ── 200 EMA (Close) details ──
            "Current200EMA_Close": round(current_ema200_ref, 2) if pd.notna(current_ema200_ref) else None,
            "CurrentLTPvs200EMA": current_vs_200,
            "Event200EMA_Close": round(event_ema200, 2) if pd.notna(event_ema200) else None,
            "EventCandleVs200EMA": event_vs_200_label,          # Above 200EMA / Below 200EMA at gap-down candle
            "Event200EMADistancePct": event_200_dist_pct,
            "AcceptanceRule": acceptance_rule,                   # which rule accepted this row
            "AcceptedDate200EMA_Close": acc_ema200_val,
            "AcceptedCloseVs200EMA": acc_vs_200_label,
            "AcceptedClose200EMADistPct": acc_200_dist_pct,
            # ── 50 EMA (Low) on accepted candle ──
            "Accepted50EMA_Low": acc_ema50_val,
            "AcceptedCloseVs50EMA": acc_vs_50_label,
            "Accepted50EMADistPct": acc_50_dist_pct,
            # ── Trigger candle (first close above 50EMA(Low)) → confirmation by close above its High ──
            "Trigger50EMADate": trigger_date.date() if trigger_date is not None else None,
            "TriggerCandleHigh": round(trigger_high, 2) if trigger_high is not None else None,
            "ConfirmCloseAboveTriggerHigh": ("Yes" if trigger_confirmed else "NA"),
            # ── Supertrend ──
            "CurrentDailySupertrend": round(current_st_val, 2) if current_st_val is not None else None,
            "CurrentDailySupertrendColor": current_st_color,
            "CurrentDailySupertrendRealColor": current_st_real_color,
            "AcceptedDateSupertrend": acc_st_val,
            "AcceptedDateSTRealColor": acc_st_real_color,
            "AcceptedDateSTColor": acc_st_adj_color,
            "AcceptedDateSTFlipRedToGreen": "Yes" if st_flip_on_accepted else "No",
            "CurrentAboveSupertrend": current_above_st,
            "EventCandlePrice": round(event_price, 2),
            "EventDay10EMA_Low": round(event_ema, 2) if pd.notna(event_ema) else None,
            "EMADistancePct": ema_distance_pct,
            "EMADistanceBasis": "Close" if condition_candle_color == "Red" else "Open",
            "ConfirmedBy": confirmed_by,
            "PrevDayHigh": round(prev_row['High'], 2),
            "FirstPriceMetDate": first_price_met_date.date() if first_price_met_date is not None else None,
            "BreakoutDate": breakout_date.date(),
            "BreakoutClose": round(breakout_close, 2),
            "BreakoutPctVsPrevHigh": breakout_pct_vs_high,
            "BreakoutType": "Closed Above" if breakout_close > prev_row['High'] else f"Closed Near By ({BREAKOUT_TOLERANCE_PCT*100:.2f}%)",
            "FinalAcceptedDate": final_accepted_date.date(),
            "CloseNeverBelow10EMA": close_never_below_ema_label,
            "DataMissingSessions": ", ".join(str(d) for d in missing_dates) if missing_dates else "None",
            "Prev5Close": prev5_close_count,
            "Prev5EMALines": prev5_ema_lines,
            "UpDownMove": up_down_move,
            "UpDownEntryDate": entry_date_val,
            "EntryPrice": trade_entry_price,
            "ExitPrice": trade_exit_price,
            "Up9HitDate": up_hit_date_val,
            "Down9HitDate": down_hit_date_val,
            "ConditionFormationDays": condition_formation_label,
        })

    if not found:
        print(f"❌ {name} → No condition met")

    return results


def filter_recent_accepted(results):
    if not results:
        return results
    cutoff_date = (get_ist_now().date() - timedelta(days=RECENT_ACCEPTED_LOOKBACK_DAYS))

    kept = []
    dropped = 0
    rescued = 0
    for r in results:
        if r["FinalAcceptedDate"] >= cutoff_date:
            kept.append(r)
        elif r.get("CurrentAboveSupertrend"):
            r["KeptReason"] = "Stale accepted date, but LTP still above Daily Supertrend"
            kept.append(r)
            rescued += 1
        else:
            dropped += 1

    if dropped:
        print(f"🧹 Filtered out {dropped} row(s) with FinalAcceptedDate older than {cutoff_date} "
              f"and LTP no longer above Daily Supertrend")
    if rescued:
        print(f"🛟 Rescued {rescued} row(s) older than {cutoff_date} — LTP still above Daily Supertrend")
    return kept


# ─────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────
def run_all():
    results = []
    total = len(YSTOCKS)
    done = 0

    print(f"\n===== PROCESSING {total} STOCKS ({MAX_WORKERS} in parallel) =====")

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_to_symbol = {executor.submit(process_symbol, s): s for s in YSTOCKS}
        for future in as_completed(future_to_symbol):
            symbol = future_to_symbol[future]
            done += 1
            try:
                results.extend(future.result())
            except Exception as e:
                print(f"❌ {symbol} → error: {e}")
                continue
            print(f"[{done}/{total}] {symbol} done")

    results = filter_recent_accepted(results)

    if results:
        out = pd.DataFrame(results)
        out["StockName"] = out["StockName"].apply(convert_to_fyers)
        out = out.sort_values(by="StockName").reset_index(drop=True)
        out.to_excel(OUTPUT_FILE, index=False)
        print(f"\n✅ Saved → {OUTPUT_FILE}")

        unique = sorted(out["StockName"].unique())
        print("\n📋 STOCKS =", unique)
        with open(TXT_FILE, "w") as f:
            f.write("STOCKS = [" + ",".join(f"'{s}'" for s in unique) + ",]")
        print(f"📄 Saved TXT → {TXT_FILE}")
    else:
        print("\n❌ No stocks met condition (within recent lookback window, or rescued via Daily Supertrend)")


logging.captureWarnings(False)
warnings.showwarning = _filtered_showwarning

run_all()  # gap down 10ema code + 200EMA rule + 50EMA(Low) close rule + trigger-candle High confirmation (below 200EMA)