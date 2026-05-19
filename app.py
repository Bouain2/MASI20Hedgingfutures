"""
=============================================================================
  MASI20 HEDGE PLATFORM  v2.0  —  Fixed & Production-Ready
  BVC Casablanca  |  Omar Bouaouina
=============================================================================
  Fixes applied:
    1) Weights now compute correctly from unified single-form Excel files
    2) Scraper rebuilt from scratch targeting exact BVC HTML structure
    3) "Select All" button added; scrape button always visible
    4) MASI20 futures scraper added (futures.casablanca-bourse.com)
    5) Single unified data format (all tickers same columns as ATW.xlsx)
=============================================================================
"""

import os, json, time, warnings, re, copy
import requests
from datetime import datetime, date, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st
from scipy.optimize import minimize
from sklearn.linear_model import Ridge

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────────────────────────────────────
#  BVC SESSION LOGIC  (Morocco = Africa/Casablanca  UTC+1)
# ─────────────────────────────────────────────────────────────────────────────
BVC_TZ = ZoneInfo("Africa/Casablanca")

# Moroccan public holidays (add yearly religious dates as needed)
MOROCCO_HOLIDAYS: set = {
    date(2025, 1, 1), date(2025, 5, 1), date(2025, 7, 30),
    date(2025, 8, 14), date(2025, 8, 20), date(2025, 11, 6), date(2025, 11, 18),
    date(2025, 3, 30), date(2025, 3, 31),  # Aid Al Fitr 2025
    date(2025, 6, 6),  date(2025, 6, 7),   # Aid Al Adha 2025
    date(2026, 1, 1),  date(2026, 5, 1),   date(2026, 7, 30),
    date(2026, 8, 14), date(2026, 8, 20),  date(2026, 11, 6), date(2026, 11, 18),
    date(2026, 3, 20), date(2026, 3, 21),  # Aid Al Fitr 2026 (approx)
    date(2026, 5, 26), date(2026, 5, 27),  # Aid Al Adha 2026 (approx)
    date(2026, 5, 1),  date(2026, 5, 3),   # Scrape guard: fête du travail + férié
}

LIVE_DATA_DIR = None  # set after _APP_DIR below
# LIVE_DATA_DIR.mkdir called after _APP_DIR is set


def bvc_session_status() -> dict:
    """Return current BVC session status based on Moroccan time (WAT = UTC+1)."""
    now = datetime.now(tz=BVC_TZ)
    d   = now.date()
    is_holiday    = d in MOROCCO_HOLIDAYS
    is_weekend    = d.weekday() >= 5
    is_trading_day= not is_holiday and not is_weekend
    open_time     = now.replace(hour=9,  minute=30, second=0, microsecond=0)
    close_time    = now.replace(hour=15, minute=30, second=0, microsecond=0)
    if is_trading_day and open_time <= now <= close_time:
        mode, msg = "LIVE",   f"🟢 Marché OUVERT — {now.strftime('%H:%M')} WAT"
    elif is_holiday:
        mode, msg = "CLOSED", "🔴 Jour férié marocain — clôture précédente uniquement"
    elif is_weekend:
        mode, msg = "CLOSED", f"🔴 Weekend — clôture précédente uniquement"
    else:
        label = "avant ouverture" if now < open_time else "après clôture (15h30)"
        mode, msg = "CLOSED", f"🔴 Marché fermé — {now.strftime('%H:%M')} WAT ({label})"
    return {"mode": mode, "is_live": mode == "LIVE",
            "is_trading_day": is_trading_day, "is_holiday": is_holiday,
            "is_weekend": is_weekend, "now_mar": now, "message": msg, "date": d}


def is_valid_trading_day(d: date) -> bool:
    return d.weekday() < 5 and d not in MOROCCO_HOLIDAYS


def last_trading_day(from_date=None) -> date:
    d = from_date or date.today()
    while not is_valid_trading_day(d):
        d -= timedelta(days=1)
    return d

# ─────────────────────────────────────────────────────────────────────────────
#  PATHS
# ─────────────────────────────────────────────────────────────────────────────
# Paths relative to this file — works on Streamlit Cloud and local
_APP_DIR    = Path(__file__).resolve().parent
DATA_DIR    = _APP_DIR / "data"
RESULTS_DIR = _APP_DIR / "results"
LOG_DIR     = _APP_DIR / "logs"
for _d in [DATA_DIR, RESULTS_DIR, LOG_DIR]:
    _d.mkdir(exist_ok=True)
LIVE_DATA_DIR = _APP_DIR / "live_data"
LIVE_DATA_DIR.mkdir(exist_ok=True)

# ─────────────────────────────────────────────────────────────────────────────
#  TICKERS  (all use identical column format)
# ─────────────────────────────────────────────────────────────────────────────
# ── Cloud/local Selenium helper ───────────────────────────────────────────────
import os as _os

def _get_chrome_service():
    """
    Return a Selenium Service for Chrome/Chromium that works on:
      - Streamlit Cloud (system chromium at /usr/bin/chromium-browser)
      - Local Windows/Mac (ChromeDriverManager auto-download)
    """
    from selenium.webdriver.chrome.service import Service as _Svc

    # Streamlit Cloud / Linux: use system chromedriver
    for _path in ["/usr/bin/chromedriver",
                  "/usr/lib/chromium-browser/chromedriver",
                  "/usr/lib/chromium/chromedriver"]:
        if _os.path.exists(_path):
            return _Svc(_path)

    # Local: use webdriver-manager
    try:
        from webdriver_manager.chrome import ChromeDriverManager as _CDM
        return _Svc(_CDM().install())
    except Exception:
        return _Svc()   # let Selenium find it on PATH


def _get_chrome_opts(headless: bool = True):
    """Return Chrome Options that work on both Cloud and local."""
    from selenium.webdriver.chrome.options import Options as _Opts
    opts = _Opts()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    # Streamlit Cloud uses system chromium binary
    for _bin in ["/usr/bin/chromium-browser",
                 "/usr/bin/chromium",
                 "/usr/bin/google-chrome"]:
        if _os.path.exists(_bin):
            opts.binary_location = _bin
            break
    opts.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    return opts


TICKERS = ["ATW","IAM","BCP","LHM","MSA","ADH","AKT","ADI","CFG",
           "JET","CDM","CSR","TGC","BOA","CMA","CMG","LBV","RDS","SID","TQM"]

TICKER_NAMES = {
    "ATW":"Attijariwafa Bank","IAM":"Itissalat Al-Maghrib",
    "BCP":"Banque Centrale Populaire","LHM":"LafargeHolcim Maroc",
    "MSA":"Marsa Maroc","ADH":"Douja Prom Addoha","AKT":"Akdital",
    "ADI":"Alliances","CFG":"CFG Bank","JET":"Jet Contractors",
    "CDM":"Crédit du Maroc","CSR":"Cosumar","TGC":"TGCC SA",
    "BOA":"Bank of Africa","CMA":"Ciments du Maroc","CMG":"CMGP Group",
    "LBV":"Label Vie","RDS":"Résidences Dar Saada",
    "SID":"Sonasid","TQM":"TAQA Morocco",
}

SECTORS = {
    "Banking":  ["ATW","BOA","BCP","CFG","CDM"],
    "Materials":["LHM","TGC","CMA","JET","SID"],
    "RealEstate":["ADH","ADI","RDS"],
    "Telecom":  ["IAM"],
    "Electricity":["TQM"],
    "Transport":["MSA"],
    "Agro":     ["CSR","CMG"],
    "Health":   ["AKT"],
    "Distrib":  ["LBV"],
}

# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL COLUMNS  (unified single format — same as ATW.xlsx)
# ─────────────────────────────────────────────────────────────────────────────
COL_DATE   = "Séance"
COL_INST   = "Instrument"
COL_TICK   = "Ticker"
COL_OPEN   = "Ouverture"
COL_CLOSE  = "Dernier Cours"
COL_HIGH   = "+haut du jour"        # NOT "Plus haut du jour"
COL_LOW    = "+bas du jour"         # NOT "Plus bas du jour"
COL_QTY    = "Nombre de titres échangés"
COL_VOL    = "Volume des échanges"
COL_NTRANS = "Nombre de contrats"   # NOT "Nombre de transactions"
COL_CAP    = "Capitalisation"
COL_ADJ    = "Cours ajusté"

ALL_COLS = [
    COL_DATE, COL_INST, COL_TICK, COL_OPEN, COL_CLOSE,
    COL_HIGH, COL_LOW, COL_QTY, COL_VOL, COL_NTRANS, COL_CAP, COL_ADJ
]

FEES = dict(intermediation=0.002, sbvc=0.001, tva=0.0003,
            one_way=0.0033, round_trip=0.0066)

class _NpEncoder(json.JSONEncoder):
    """JSON encoder that handles numpy types produced by the optimisers."""
    def default(self, obj):
        if isinstance(obj, np.integer):  return int(obj)
        if isinstance(obj, np.floating): return float(obj)
        if isinstance(obj, np.bool_):    return bool(obj)
        if isinstance(obj, np.ndarray):  return obj.tolist()
        return super().default(obj)


def _np_safe(obj):
    """Recursively convert numpy scalars/arrays in a dict/list to Python natives."""
    if isinstance(obj, dict):
        return {k: _np_safe(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_np_safe(v) for v in obj]
    if isinstance(obj, np.integer):  return int(obj)
    if isinstance(obj, np.floating): return float(obj)
    if isinstance(obj, np.bool_):    return bool(obj)
    if isinstance(obj, np.ndarray):  return obj.tolist()
    return obj


LIQ_MEASURE     = "Amihud"
LIQ_TARGET_FRAC = 0.50
LIQ_PREFILTER   = 0.05
N_ASSETS        = 10
N_MCMC          = 600
MCMC_BURNIN     = 150
VOL_MAX_DEFAULT = 0.20   # 20% annualised — default volatility ceiling
JUMP_WORST_FRAC = 0.20   # exclude worst 20% most-jumpy stocks by BNS score

# ─────────────────────────────────────────────────────────────────────────────
#  ══ 1.  DATA LOADING  ══════════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

def _read_ticker_file(ticker: str, data_dir: Path) -> pd.DataFrame | None:
    """
    Read a ticker Excel file in the unified format.
    Returns DataFrame indexed by date, sorted oldest→newest, or None.
    """
    path = data_dir / f"{ticker}.xlsx"
    if not path.exists():
        return None
    try:
        df = pd.read_excel(path, dtype={COL_DATE: str})
        df.columns = [c.strip() for c in df.columns]

        # Flexible date column detection
        date_col = next((c for c in df.columns
                         if "séance" in c.lower() or "seance" in c.lower()
                         or "date" in c.lower()), df.columns[0])
        df[date_col] = pd.to_datetime(df[date_col], dayfirst=True, errors="coerce")
        df = df.dropna(subset=[date_col])
        df = df.set_index(date_col).sort_index()   # oldest first
        return df
    except Exception as e:
        return None


@st.cache_data(ttl=300, show_spinner=False)
def load_all_data(data_dir_str: str = str(DATA_DIR)):
    """
    Load all ticker files and build unified price / volume DataFrames.
    Returns (prices, volumes, meta_dict).
    prices  : DataFrame  date × ticker  (Dernier Cours)
    volumes : DataFrame  date × ticker  (Volume des échanges)
    meta    : dict  ticker → {rows, last_date, last_close}
    """
    data_dir = Path(data_dir_str)
    price_series  = {}
    volume_series = {}
    qty_series    = {}
    meta          = {}

    for ticker in TICKERS:
        df = _read_ticker_file(ticker, data_dir)
        if df is None:
            continue

        # Flexible column matching
        close_col = next((c for c in df.columns
                          if "dernier" in c.lower() or "cours ajust" in c.lower()
                          or "close" in c.lower() or "cloture" in c.lower()
                          or "clôture" in c.lower() or "valeur" in c.lower()), None)
        vol_col   = next((c for c in df.columns
                          if "volume des" in c.lower() or "volume" in c.lower()), None)
        qty_col   = next((c for c in df.columns
                          if "titres" in c.lower() or "quantit" in c.lower()), None)

        if close_col is None:
            continue

        price_series[ticker]  = pd.to_numeric(df[close_col], errors="coerce")
        if vol_col:
            volume_series[ticker] = pd.to_numeric(df[vol_col], errors="coerce").fillna(0)
        if qty_col:
            qty_series[ticker] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)

        last_val = price_series[ticker].dropna()
        meta[ticker] = {
            "rows":       len(df),
            "last_date":  df.index[-1].date().isoformat() if len(df) > 0 else None,
            "last_close": float(last_val.iloc[-1]) if len(last_val) > 0 else None,
        }

    if not price_series:
        return None, None, {}

    prices  = pd.DataFrame(price_series).sort_index()
    volumes = pd.DataFrame(volume_series).sort_index() if volume_series else None

    # MASI20 index file
    masi_path = data_dir / "MASI20.xlsx"
    if masi_path.exists():
        try:
            mdf = pd.read_excel(masi_path)
            mdf.columns = [str(c).strip() for c in mdf.columns]

            # Deduplicate: keep first occurrence of each column name (case-insensitive)
            seen_lower: set[str] = set()
            keep: list[str] = []
            for c in mdf.columns:
                if c.lower() not in seen_lower:
                    seen_lower.add(c.lower())
                    keep.append(c)
            mdf = mdf[keep]

            # Date column — "séance" (lowercase in original)
            dc = next((c for c in mdf.columns
                       if "séance" in c.lower() or "seance" in c.lower()), mdf.columns[0])

            # Value column — "valeur indice" (lowercase in original)
            vc = next((c for c in mdf.columns
                       if "valeur" in c.lower()), None)
            if vc is None:
                vc = mdf.columns[3] if len(mdf.columns) > 3 else mdf.columns[-1]

            mdf[dc] = pd.to_datetime(mdf[dc], dayfirst=True, errors="coerce")
            mdf = mdf.dropna(subset=[dc]).set_index(dc).sort_index()
            prices["MASI20"] = pd.to_numeric(mdf[vc], errors="coerce")
        except Exception:
            pass

    prices  = prices.ffill()
    if volumes is not None:
        volumes = volumes.reindex(prices.index).ffill().fillna(0)

    return prices, volumes, meta


# ─────────────────────────────────────────────────────────────────────────────
#  ══ 2.  SCRAPER  —  requests + BeautifulSoup (no Selenium needed)  ═════════
#         BVC pages are server-side rendered; requests works fine.
# ─────────────────────────────────────────────────────────────────────────────

BVC_BASE_FR = "https://www.casablanca-bourse.com/fr/live-market/instruments/{ticker}?pwa=1"
BVC_BASE_EN = "https://www.casablanca-bourse.com/en/live-market/instruments/{ticker}?pwa=1"
BVC_BASE    = BVC_BASE_EN  # kept for compatibility


def _clean_num(raw: str) -> float | None:
    """Convert BVC French number strings '7 379 668,50' or '695,00' → float."""
    if not raw:
        return None
    s = raw.strip().replace("\xa0","").replace("\u202f","").replace("\u00a0","").replace(" ","")
    s = re.sub(r"[^\d,\.\-\+]", "", s)
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def _parse_bvc_html(html: str, lang: str = "fr") -> dict:
    """
    Parse BVC instrument page HTML.

    Confirmed structure (live ATW page, 2026-05):
      All market data lives in standard <table><tr><th>label</th><td><span dir="ltr">value</span></td></tr>.
      Three tables: [0] static info (ISIN, sector…), [1] session data, [2] YTD variations.

    French session labels (TABLE[1]):
        Cours (MAD)              -> price
        Variation                -> change_pct
        Ouverture                -> open
        Plus haut                -> high
        Plus bas                 -> low
        Cours de clôture veille  -> prev_close
        Capitalisation           -> capitalisation
        Volume                   -> volume_mad
        Quantité échangée        -> qty_traded
        Nombre de transactions   -> n_trans

    English session labels (TABLE[1]) — BVC swaps High/Low labels in EN:
        Price / Opening / Low(=high) / High(=low) / Previous closing price /
        Capitalization / Volume / Quantity traded / Number of transactions

    CRITICAL: exact label matching — "Cours" alone hits "Cours de clôture veille".
    """
    result = {
        "price": None, "change_pct": None, "open": None,
        "high": None, "low": None, "prev_close": None,
        "volume_mad": None, "qty_traded": None,
        "n_trans": None, "capitalisation": None,
    }

    data: dict[str, str] = {}

    # ── Primary: BeautifulSoup table scan (confirmed working against live HTML) ─
    try:
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(html, "html.parser")
        for tr in soup.find_all("tr"):
            th = tr.find("th")
            td = tr.find("td")
            if not (th and td):
                continue
            label = re.sub(r"\s+", " ", th.get_text(strip=True))
            if not label or len(label) > 80:
                continue
            # Prefer the dir="ltr" span (numeric value); fall back to full td text
            span = td.find("span", attrs={"dir": "ltr"})
            raw_val = span.get_text(" ", strip=True) if span \
                      else td.get_text(" ", strip=True)
            val = re.sub(r"\s+", " ", raw_val).strip()
            if val and val != label:
                data[label] = val
    except Exception:
        pass

    # ── Fallback: regex scan (in case BS4 is unavailable) ─────────────────────
    if len(data) < 3:
        for label, value in re.findall(
            r"<th[^>]*>\s*([^<]{2,80}?)\s*</th>\s*<td[^>]*>"
            r".*?<span[^>]*\bdir=[\"']ltr[\"'][^>]*>([^<]+)</span>",
            html, re.DOTALL
        ):
            label = re.sub(r"\s+", " ", label.strip())
            value = re.sub(r"\s+", " ", value.strip())
            if label and value:
                data.setdefault(label, value)

    if not data:
        return result

    def _lookup(labels: list) -> str | None:
        for lbl in labels:
            if lbl in data:
                return data[lbl]
        return None

    if lang == "fr":
        FIELD_MAP = [
            # key           exact label candidates (first match wins)
            ("price",          ["Cours (MAD)"]),
            ("change_pct",     ["Variation"]),
            ("open",           ["Ouverture"]),
            ("high",           ["Plus haut"]),
            ("low",            ["Plus bas"]),
            ("prev_close",     ["Cours de clôture veille",
                                "Cours de cloture veille",
                                "Cours de clôture préc.",
                                "Cours de clôture"]),
            ("capitalisation", ["Capitalisation", "Capitalisation (MAD)"]),
            ("volume_mad",     ["Volume des échanges (MAD)",
                                "Volume des échanges",
                                "Volume"]),
            # "Nombre de titres" (total shares outstanding) lives in TABLE[0]
            # and must NOT be used here — only "Quantité échangée" from TABLE[1]
            ("qty_traded",     ["Quantité échangée",
                                "Quantite echangee",
                                "Nombre de titres échangés"]),
            ("n_trans",        ["Nombre de transactions",
                                "Nombre de contrats"]),
        ]
    else:
        FIELD_MAP = [
            ("price",          ["Price"]),
            ("change_pct",     ["Change"]),
            ("open",           ["Opening"]),
            # BVC EN page swaps High/Low labels relative to actual meaning
            ("high",           ["Low"]),
            ("low",            ["High"]),
            ("prev_close",     ["Previous closing price", "Previous closing"]),
            ("capitalisation", ["Capitalization"]),
            ("volume_mad",     ["Volume"]),
            ("qty_traded",     ["Quantity traded"]),
            ("n_trans",        ["Number of transactions"]),
        ]

    for key, labels in FIELD_MAP:
        if result[key] is not None:
            continue
        raw = _lookup(labels)
        if raw is None:
            continue
        if key == "change_pct":
            m = re.search(r"[-+]?\d[\d\s,\.]*", raw)
            result[key] = _clean_num(m.group()) if m else None
        else:
            result[key] = _clean_num(raw)

    return result

def scrape_bvc_ticker(ticker: str) -> dict:
    """
    Scrape one MASI20 ticker from BVC.

    Strategy (mirrors colleague's BDCSessionAdapter):
      1. requests on French URL /fr/ — server-side rendered, no bot detection
         Uses the exact same approach as BDCSessionAdapter (verified working)
      2. requests on English URL /en/ — same parsing, different labels
      3. Selenium on French URL — guaranteed but slow (~8s/ticker)

    French URL is tried first because:
      - No 403 / bot detection (colleague confirmed this works)
      - Labels are unambiguous (Plus haut = high, Plus bas = low — no swapping)
      - Server-side rendered — full data in the HTML response
    """
    result = {
        "ticker":         ticker,
        "scrape_ts":      datetime.now().isoformat(),
        "price":          None,
        "change_pct":     None,
        "open":           None,
        "high":           None,
        "low":            None,
        "prev_close":     None,
        "volume_mad":     None,
        "qty_traded":     None,
        "n_trans":        None,
        "capitalisation": None,
        "error":          None,
        "method":         None,
    }

    UA = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
    url_fr = BVC_BASE_FR.format(ticker=ticker)
    url_en = BVC_BASE_EN.format(ticker=ticker)

    # ── 1. requests on French URL (colleague's proven approach) ───────────────
    try:
        import requests, urllib3
        urllib3.disable_warnings()
        http = requests.Session()
        http.headers["User-Agent"] = UA
        resp = http.get(url_fr, timeout=30, verify=False)
        resp.raise_for_status()
        if len(resp.text) > 2000:
            parsed = _parse_bvc_html(resp.text, lang="fr")
            result.update(parsed)
            result["method"] = "requests/fr"
            if result["price"] is not None and result["price"] > 0:
                return result
    except Exception as e:
        result["error"] = f"requests/fr: {str(e)[:80]}"

    # ── 2. requests on English URL ────────────────────────────────────────────
    try:
        import requests, urllib3
        urllib3.disable_warnings()
        http2 = requests.Session()
        http2.headers["User-Agent"] = UA
        resp2 = http2.get(url_en, timeout=30, verify=False)
        if resp2.status_code == 200 and len(resp2.text) > 2000:
            parsed2 = _parse_bvc_html(resp2.text, lang="en")
            result.update(parsed2)
            result["method"] = "requests/en"
            if result["price"] is not None and result["price"] > 0:
                return result
    except Exception as e2:
        result["error"] = (result.get("error","") + f" | requests/en: {str(e2)[:60]}")

    # ── 3. Selenium on French URL (reliable fallback) ─────────────────────────
    try:
        from selenium import webdriver
        # Options replaced by _get_chrome_opts()
        # Service replaced by _get_chrome_service()
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        # ChromeDriverManager replaced by _get_chrome_service()

        opts   = _get_chrome_opts(headless=True)
        driver = webdriver.Chrome(service=_get_chrome_service(), options=opts)
        driver.execute_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        driver.get(url_fr)

        try:
            # Wait for any Session data field to appear (French labels)
            WebDriverWait(driver, 25).until(
                EC.presence_of_element_located((By.XPATH,
                    "//*[normalize-space(text())='Cours (MAD)' or "
                    "normalize-space(text())='Ouverture' or "
                    "normalize-space(text())='Capitalisation' or "
                    "normalize-space(text())='Plus haut']"
                ))
            )
            time.sleep(0.5)
        except Exception:
            time.sleep(5)

        html = driver.page_source
        driver.quit()

        parsed3 = _parse_bvc_html(html, lang="fr")
        result.update(parsed3)
        result["method"] = "selenium/fr"
        result["error"]  = None if result["price"] else \
                           "Selenium/fr: price not found — check BVC structure"

    except ImportError:
        result["error"] = "selenium non installé — pip install selenium webdriver-manager"
        result["method"] = "selenium_missing"
    except Exception as e:
        result["error"] = f"Selenium: {str(e)[:120]}"
        result["method"] = "selenium_error"

    return result

# ── MASI20 column constants — exact original file schema (lowercase headers) ──
# Original file: séance | code indice | libellé indice | valeur indice |
#                plus haut | plus bas | Variation veille | Variation 31/12
COL_M20_SEANCE     = "séance"
COL_M20_CODE       = "code indice"
COL_M20_LIBELLE    = "libellé indice"
COL_M20_VALEUR     = "valeur indice"
COL_M20_HAUT       = "plus haut"
COL_M20_BAS        = "plus bas"
COL_M20_VAR_VEILLE = "Variation veille"
COL_M20_VAR_YTD    = "Variation 31/12"

# Exact 8-column schema — no Veille col, no Variation (pts) col
MASI20_ALL_COLS = [
    COL_M20_SEANCE, COL_M20_CODE, COL_M20_LIBELLE, COL_M20_VALEUR,
    COL_M20_HAUT,   COL_M20_BAS,  COL_M20_VAR_VEILLE, COL_M20_VAR_YTD,
]

# MASI20 index page URL
MASI20_INDEX_URL = (
    "https://www.casablanca-bourse.com/fr/live-market/indices/MSI20?pwa=1"
)

def scrape_masi20_index() -> dict:
    """
    Scrape MASI20 index data from BVC using requests (server-side rendered).

    Returns dict:
        valeur, haut, bas, var_veille, var_ytd,
        scrape_ts, method, error
    """
    result = {
        "scrape_ts":  datetime.now().isoformat(),
        "valeur":     None,   # Valeur indice (closing/current level)
        "haut":       None,   # Plus haut du jour
        "bas":        None,   # Plus bas du jour
        "var_veille": None,   # Variation / veille (%)
        "var_ytd":    None,   # Variation depuis 31/12 (%)
        "method":     None,
        "error":      None,
    }

    UA = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )

    # ── Try requests first (BVC /fr/ pages are server-side rendered) ─────────
    try:
        import requests
        resp = requests.get(
            MASI20_INDEX_URL, timeout=20,
            headers={"User-Agent": UA},
            verify=False,
        )
        resp.raise_for_status()
        html = resp.text
        result["method"] = "requests"

        # Parse using the same <th>/<td>/<span dir="ltr"> pattern
        INDEX_FIELDS = [
            # label prefix              key
            ("Valeur",                  "valeur"),
            ("Plus haut",               "haut"),
            ("Plus bas",                "bas"),
            ("Variation veille",        "var_veille"),
            ("Variation / veille",      "var_veille"),
            ("Variation 31/12",         "var_ytd"),
            ("Variation depuis 31/12",  "var_ytd"),
            ("Variation YTD",           "var_ytd"),
        ]
        for label_prefix, key in INDEX_FIELDS:
            if result[key] is not None:
                continue
            pat = (
                r"<th[^>]*>\s*" + re.escape(label_prefix)
                + r"[^<]*</th>\s*<td[^>]*>.*?"
                  r"<span\s+dir=[\"']ltr[\"']>([^<]+)</span>"
            )
            m = re.search(pat, html, re.DOTALL | re.IGNORECASE)
            if m:
                result[key] = _clean_num(m.group(1).strip())

        # Fallback: BeautifulSoup scan
        if result["valeur"] is None:
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html, "html.parser")
            rows_data: dict[str, str] = {}
            for row in soup.find_all("tr"):
                cells = row.find_all(["td", "th"])
                if len(cells) >= 2:
                    k = cells[0].get_text(" ", strip=True)
                    v = cells[-1].get_text(" ", strip=True)
                    if k and v and 1 < len(k) < 80:
                        rows_data[k] = v
            for dt in soup.find_all("dt"):
                dd = dt.find_next_sibling("dd")
                if dd:
                    rows_data[dt.get_text(" ", strip=True)] = dd.get_text(" ", strip=True)

            for lbl, key in [
                ("Valeur", "valeur"), ("Plus haut", "haut"), ("Plus bas", "bas"),
                ("Variation veille", "var_veille"), ("Variation 31/12", "var_ytd"),
            ]:
                if result[key] is None:
                    raw = next((v for k, v in rows_data.items()
                                if lbl.lower() in k.lower()), None)
                    if raw:
                        result[key] = _clean_num(raw)

        # If requests returned zero/None valeur, try Selenium
        if result["valeur"] is None or result["valeur"] == 0:
            raise ValueError("valeur not found via requests — trying Selenium")

        return result

    except Exception as e:
        result["error"] = str(e)[:120]

    # ── Fallback: Selenium (for JS-rendered variant) ──────────────────────────
    try:
        from selenium import webdriver
        # Options replaced by _get_chrome_opts()
        # Service replaced by _get_chrome_service()
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        # ChromeDriverManager replaced by _get_chrome_service()

        opts = _get_chrome_opts(headless=True)
        driver = webdriver.Chrome(
            service=_get_chrome_service(), options=opts)
        driver.get(MASI20_INDEX_URL)
        try:
            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located(
                    (By.XPATH, "//*[contains(text(),'Valeur') or contains(text(),'MASI')]")))
            time.sleep(2)
        except Exception:
            time.sleep(6)
        html = driver.page_source
        driver.quit()
        result["method"] = "selenium"
        result["error"]  = None

        # Re-parse with same logic
        for label_prefix, key in [
            ("Valeur","valeur"),("Plus haut","haut"),("Plus bas","bas"),
            ("Variation veille","var_veille"),("Variation 31/12","var_ytd"),
        ]:
            if result[key] is not None:
                continue
            pat = (
                r"<th[^>]*>\s*" + re.escape(label_prefix)
                + r"[^<]*</th>\s*<td[^>]*>.*?"
                  r"<span\s+dir=[\"']ltr[\"']>([^<]+)</span>"
            )
            m = re.search(pat, html, re.DOTALL | re.IGNORECASE)
            if m:
                result[key] = _clean_num(m.group(1).strip())

    except Exception as e2:
        result["error"] = f"requests+selenium both failed: {e2}"[:200]

    return result



def append_masi20_to_excel(scrape: dict, target_date: date,
                            data_dir: Path,
                            veille: float | None = None,
                            var_pts: float | None = None) -> str:
    """
    Append (or upsert) one MASI20 index row into data/MASI20.xlsx.

    Exact 8-column schema — matches the original dataset exactly:
        séance | code indice | libellé indice | valeur indice |
        plus haut | plus bas | Variation veille | Variation 31/12

    No Veille column, no Variation (pts) column.
    Variation veille comes after plus bas (not before).
    Column names use the exact capitalisation of the original file.
    """
    if not is_valid_trading_day(target_date):
        return (f"⛔ MASI20: {target_date.strftime('%d/%m/%Y')} "
                f"= {'férié' if target_date in MOROCCO_HOLIDAYS else 'weekend'}")

    valeur = scrape.get("valeur")
    if valeur is None or valeur <= 0:
        return f"❌ MASI20: valeur non disponible ({scrape.get('error','')})"

    # Exact column order and names from original MASI20.xlsx
    COLS = MASI20_ALL_COLS  # ["séance","code indice","libellé indice","valeur indice",
                            #  "plus haut","plus bas","Variation veille","Variation 31/12"]

    new_row = {
        "séance":           target_date.strftime("%d/%m/%Y"),
        "code indice":      "MSI20",
        "libellé indice":   "MASI 20",
        "valeur indice":    valeur,
        "plus haut":        scrape.get("haut"),
        "plus bas":         scrape.get("bas"),
        "Variation veille": scrape.get("var_veille"),
        "Variation 31/12":  scrape.get("var_ytd"),
    }

    path = data_dir / "MASI20.xlsx"

    def _normalise(df: pd.DataFrame) -> pd.DataFrame:
        """
        Enforce exact 8-column schema:
        - Strip whitespace from column names
        - Remove any extra/duplicate columns not in COLS
        - Add missing columns as NaN
        - Return df with exactly COLS in order, numeric dtypes for data cols
        """
        df.columns = [str(c).strip() for c in df.columns]
        # Case-insensitive deduplication: keep first match per canonical column
        canon = {c.lower(): c for c in COLS}
        keep, seen = [], set()
        for c in df.columns:
            target = canon.get(c.lower())
            if target and target not in seen:
                keep.append(c)
                seen.add(target)
        df = df[keep].rename(columns={c: canon[c.lower()] for c in keep})
        for col in COLS:
            if col not in df.columns:
                df[col] = None
        df = df[COLS]
        # Numeric conversion for data columns
        for col in COLS[3:]:
            df[col] = pd.to_numeric(df[col], errors="coerce")
        return df

    if path.exists():
        try:
            df = pd.read_excel(path, dtype=str)
        except Exception as e:
            return f"❌ MASI20: lecture impossible — {e}"

        df = _normalise(df)
        df["_dt"] = pd.to_datetime(df[COLS[0]], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date

        if mask.any():
            for col, val in new_row.items():
                if val is not None and col in df.columns:
                    df.loc[mask, col] = val
            df = df.drop(columns=["_dt"])
            try:
                df[COLS].to_excel(path, index=False)
            except PermissionError:
                return "🔒 MASI20.xlsx verrouillé — fermez-le dans Excel"
            return f"✅ MASI20: mis à jour {target_date.strftime('%d/%m/%Y')} → {valeur:,.4f}"
        else:
            df = df.drop(columns=["_dt"])
            combined = pd.concat(
                [pd.DataFrame([new_row], columns=COLS), df[COLS]],
                ignore_index=True
            )
            try:
                combined.to_excel(path, index=False)
            except PermissionError:
                return "🔒 MASI20.xlsx verrouillé — fermez-le dans Excel"
            return f"✅ MASI20: ajouté {target_date.strftime('%d/%m/%Y')} → {valeur:,.4f}"
    else:
        try:
            pd.DataFrame([new_row], columns=COLS).to_excel(path, index=False)
        except PermissionError:
            return "🔒 MASI20.xlsx verrouillé — fermez-le dans Excel"
        return f"✅ MASI20: créé {target_date.strftime('%d/%m/%Y')} → {valeur:,.4f}"


def save_live_snapshot(ticker: str, scrape: dict) -> str:
    """
    Save an intraday (live) scrape snapshot to live_data/<ticker>_live.json.
    Live data is NEVER written to Excel to keep historical data clean.
    """
    path = LIVE_DATA_DIR / f"{ticker}_live.json"
    existing = []
    if path.exists():
        try: existing = json.loads(path.read_text())
        except: pass
    existing.append(scrape)
    existing = existing[-1000:]   # keep last 1000 ticks per ticker
    path.write_text(json.dumps(existing, indent=2))
    px = scrape.get("price")
    return f"📡 {ticker}: live snapshot saved — {px:.2f} MAD" if px else f"⚠️ {ticker}: saved with no price"


def append_scrape_to_excel(ticker: str, scrape: dict,
                            target_date: date, data_dir: Path) -> str:
    """
    Append (or upsert) one scraped row into <ticker>.xlsx.
    Writes ALL available fields from the scrape — open, high, low, volume,
    qty, n_trans, capitalisation, price.  Never silently drops columns.
    """
    if not is_valid_trading_day(target_date):
        return (f"⛔ {ticker}: {target_date.strftime('%d/%m/%Y')} est un jour "
                f"{'férié' if target_date in MOROCCO_HOLIDAYS else 'de weekend'} "
                f"— aucune écriture Excel")

    if scrape.get("price") is None:
        return f"❌ {ticker}: pas de prix — {scrape.get('error','?')[:80]}"

    path        = data_dir / f"{ticker}.xlsx"
    inst_name   = TICKER_NAMES.get(ticker, ticker)
    is_backfill = scrape.get("_is_backfill", False)

    # Build the new row — write EVERY field the scraper returned, no suppression
    new_row = {
        COL_DATE:   target_date.strftime("%d/%m/%Y"),
        COL_INST:   inst_name,
        COL_TICK:   ticker,
        COL_OPEN:   scrape.get("open"),
        COL_CLOSE:  scrape.get("price"),      # Dernier Cours = today's closing price
        COL_HIGH:   scrape.get("high"),       # +haut du jour ← BVC "Plus haut"
        COL_LOW:    scrape.get("low"),        # +bas du jour  ← BVC "Plus bas"
        COL_QTY:    scrape.get("qty_traded") or scrape.get("qty"),
        COL_VOL:    scrape.get("volume_mad") or scrape.get("vol"),
        COL_NTRANS: scrape.get("n_trans")    or scrape.get("ntrans"),
        COL_CAP:    scrape.get("capitalisation") or scrape.get("cap"),
        COL_ADJ:    scrape.get("price"),      # Cours ajusté = same as close
    }

    # Determine completeness for the status tag only
    has_session = any(
        scrape.get(k) is not None
        for k in ("open", "high", "low", "volume_mad", "qty_traded")
    )
    tag = "(backfill)" if is_backfill else ("(complet)" if has_session else "(prix seul)")

    def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
        """
        Enforce exact ALL_COLS schema:
        - Rename legacy/wrong column names to canonical names
        - Drop unrecognised columns (e.g. Variation added by old scraper)
        - Remove duplicate header rows
        - Add missing columns as NaN
        - Convert numerics
        """
        df.columns = [str(c).strip() for c in df.columns]

        # Rename any wrong column names back to original schema
        legacy_rename = {
            "Plus haut du jour":      "+haut du jour",
            "Plus bas du jour":       "+bas du jour",
            "Nombre de transactions": "Nombre de contrats",
            "+Haut du jour":          "+haut du jour",
            "+Bas du jour":           "+bas du jour",
        }
        df = df.rename(columns=legacy_rename)

        # Drop columns not in schema
        df = df.loc[:, [c for c in df.columns if c in ALL_COLS]]

        # Drop duplicate header rows
        date_col = COL_DATE if COL_DATE in df.columns else df.columns[0]
        df = df[df[date_col].astype(str).str.strip() != date_col]
        df = df[df[date_col].astype(str).str.strip() != "Séance"]

        # Add missing columns
        for col in ALL_COLS:
            if col not in df.columns:
                df[col] = None

        df = df[ALL_COLS]
        for col in ALL_COLS[3:]:
            df[col] = pd.to_numeric(df[col], errors="coerce")
        return df

    if path.exists():
        try:
            df = pd.read_excel(path, dtype={COL_DATE: str})
        except Exception as e:
            return f"❌ {ticker}: lecture impossible — {e}"

        df = _clean_df(df)
        df["_dt"] = pd.to_datetime(df[COL_DATE], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date

        if mask.any():
            # Upsert: write every non-None scraped value into the existing row
            field_map = {
                COL_OPEN:   scrape.get("open"),
                COL_CLOSE:  scrape.get("price"),
                COL_HIGH:   scrape.get("high"),
                COL_LOW:    scrape.get("low"),
                COL_QTY:    scrape.get("qty_traded"),
                COL_VOL:    scrape.get("volume_mad"),
                COL_NTRANS: scrape.get("n_trans"),
                COL_CAP:    scrape.get("capitalisation"),
                COL_ADJ:    scrape.get("price"),
            }
            for col, val in field_map.items():
                if val is not None and col in df.columns:
                    df.loc[mask, col] = val
            df = df.drop(columns=["_dt"])
            try:
                df[ALL_COLS].to_excel(path, index=False)
            except PermissionError:
                return f"🔒 {ticker}: verrouillé — fermez {path.name}"
            return f"✅ {ticker}: updated {target_date.strftime('%d/%m/%Y')} → {scrape['price']:.2f} MAD {tag}"
        else:
            df = df.drop(columns=["_dt"])
            combined = pd.concat(
                [pd.DataFrame([new_row], columns=ALL_COLS), df],
                ignore_index=True
            )
            try:
                combined[ALL_COLS].to_excel(path, index=False)
            except PermissionError:
                return f"🔒 {ticker}: verrouillé — fermez {path.name}"
            return f"✅ {ticker}: added {target_date.strftime('%d/%m/%Y')} → {scrape['price']:.2f} MAD {tag}"
    else:
        try:
            pd.DataFrame([new_row], columns=ALL_COLS).to_excel(path, index=False)
        except PermissionError:
            return f"🔒 {ticker}: verrouillé — fermez {path.name}"
        return f"✅ {ticker}: created {target_date.strftime('%d/%m/%Y')} → {scrape['price']:.2f} MAD {tag}"


def scrape_futures_selenium() -> dict:
    """
    Scrape MASI20 futures page using Selenium (required — page is JS-rendered).
    URL: https://futures.casablanca-bourse.com/
    """
    result = {
        "scrape_ts":     datetime.now().isoformat(),
        "futures_price": None,
        "change":        None,
        "change_pct":    None,
        "volume":        None,
        "open_interest": None,
        "open":          None,
        "high":          None,
        "low":           None,
        "settlement":    None,
        "raw_rows":      {},
        "error":         None,
        "method":        None,
    }

    try:
        from selenium import webdriver
        # Options replaced by _get_chrome_opts()
        # Service replaced by _get_chrome_service()
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.webdriver.common.by import By
        # ChromeDriverManager replaced by _get_chrome_service()

        opts = _get_chrome_opts(headless=True)
        # Remove experimental options not supported on all Chrome versions
        try:
            opts.add_experimental_option("excludeSwitches", ["enable-automation"])
        except Exception:
            pass

        service = _get_chrome_service()
        driver  = webdriver.Chrome(service=service, options=opts)
        driver.execute_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

        driver.get("https://futures.casablanca-bourse.com/")

        # SPA needs time to render Angular/React content
        # Wait for MASI20 FUTURE rows to appear, then scroll to trigger lazy loads
        try:
            from selenium.webdriver.support.ui import WebDriverWait as _WDW
            from selenium.webdriver.support import expected_conditions as _EC
            from selenium.webdriver.common.by import By as _By
            _WDW(driver, 30).until(
                _EC.presence_of_element_located(
                    (_By.XPATH,
                     "//*[contains(text(),'MASI20') or contains(text(),'FUTURE') "
                     "or contains(text(),'JUI') or contains(text(),'SEP')]")
                )
            )
            driver.execute_script("window.scrollTo(0, document.body.scrollHeight/2);")
            time.sleep(1.5)
            driver.execute_script("window.scrollTo(0, 0);")
            time.sleep(2.5)
        except Exception:
            time.sleep(10)

        html = driver.page_source
        driver.quit()

        # ── Parse HTML into rows + full structured tables ──────────────
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(html, "html.parser")

        # 1. Flat key→value rows
        rows_data: dict[str, str] = {}
        for row in soup.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if len(cells) >= 2:
                k = cells[0].get_text(" ", strip=True)
                v = cells[-1].get_text(" ", strip=True)
                if k and v and len(k) < 80:
                    rows_data[k] = v
        for dt in soup.find_all("dt"):
            dd = dt.find_next_sibling("dd")
            if dd:
                rows_data[dt.get_text(" ", strip=True)] = dd.get_text(" ", strip=True)
        for el in soup.find_all(["div","li"],
                                 class_=re.compile(r"row|item|data|field|quote", re.I)):
            ch = el.find_all(recursive=False)
            if len(ch) >= 2:
                k = ch[0].get_text(" ", strip=True)
                v = ch[-1].get_text(" ", strip=True)
                if k and v and 2 < len(k) < 80:
                    rows_data[k] = v

        result["raw_rows"] = rows_data

        # 2. Full tables as arrays (captures all 14 columns per contract row)
        tables_out = []
        for tbl in soup.find_all("table"):
            headers = []
            tbl_rows = []
            for ri, tr in enumerate(tbl.find_all("tr")):
                cells = [td.get_text(" ", strip=True) for td in tr.find_all(["td","th"])]
                if ri == 0 or (not headers and any(c for c in cells)):
                    headers = cells
                elif any(c for c in cells):
                    tbl_rows.append(cells)
            if tbl_rows:
                tables_out.append({"headers": headers, "rows": tbl_rows})
        result["tables"] = tables_out

        # 3. Cards / ticker-tape (MASI20 spot + contract summary at top)
        cards_out = []
        for sel in ["[class*='card']","[class*='widget']","[class*='instrument']",
                    "[class*='quote']","[class*='ticker']"]:
            for el in soup.select(sel):
                txt = el.get_text(" ", strip=True)
                if ("MASI" in txt or re.search(r"\d{4,5}", txt)) and len(txt) < 400:
                    cards_out.append(txt)
        result["cards"] = cards_out

        # 4. Quick scalar extraction for the top-level fields
        futures_map = {
            "futures_price": ["Dernière","Dernier","Last","Settlement","Règlement"],
            "change":        ["Variation","Var"],
            "volume":        ["Volume"],
            "open_interest": ["Positions ouvertes","Pos. ouv","Open interest"],
        }
        for field, labels in futures_map.items():
            for lbl in labels:
                raw = next((v for k, v in rows_data.items()
                            if lbl.lower() in k.lower()), None)
                if raw:
                    result[field] = _clean_num(raw)
                    break

        # Fallback: MASI20 futures price from any 1300–1500 range number
        if result["futures_price"] is None:
            text = soup.get_text()
            for m in re.finditer(r'1\s?[34]\d{2}[,\.]\d{2}', text):
                v = _clean_num(m.group())
                if v and 1300 < v < 1600:
                    result["futures_price"] = v
                    break

        result["method"] = "selenium"

    except ImportError:
        result["error"] = "Selenium non installé"
        result["method"] = "missing"
    except Exception as e:
        result["error"] = str(e)[:150]
        result["method"] = "error"

    return result


def generate_bvc_console_script() -> str:
    """
    JavaScript to run in Chrome DevTools console on the BVC instrument page.
    Extracts ALL session data fields (Price, Volume, Qty, etc.) and copies JSON.
    """
    return r"""
// ═══════════════════════════════════════════════════════════════════
//  BVC INSTRUMENT DATA EXTRACTOR  v2.0
//  Run this in the Chrome Console (F12) while on the BVC page:
//  https://www.casablanca-bourse.com/en/live-market/instruments/ATW?pwa=1
//  Works for any ticker — change ATW to your ticker in the URL.
// ═══════════════════════════════════════════════════════════════════
(function extractBVC() {
    const data = { rows: {}, ticker: null, ts: new Date().toISOString() };

    // Extract ticker from URL
    const m = window.location.href.match(/instruments\/([A-Z0-9]+)/);
    if (m) data.ticker = m[1];

    // Method 1: table rows
    document.querySelectorAll('tr').forEach(tr => {
        const cells = tr.querySelectorAll('td, th');
        if (cells.length >= 2) {
            const k = cells[0].innerText.trim();
            const v = cells[cells.length - 1].innerText.trim();
            if (k && v && k.length < 80) data.rows[k] = v;
        }
    });

    // Method 2: dt/dd pairs
    document.querySelectorAll('dt').forEach(dt => {
        const dd = dt.nextElementSibling;
        if (dd && dd.tagName === 'DD') {
            const k = dt.innerText.trim();
            const v = dd.innerText.trim();
            if (k) data.rows[k] = v;
        }
    });

    // Method 3: generic label/value divs
    document.querySelectorAll('[class*="row"],[class*="item"],[class*="field"],[class*="data"]')
      .forEach(el => {
        const ch = [...el.children];
        if (ch.length >= 2) {
            const k = ch[0].innerText.trim();
            const v = ch[ch.length-1].innerText.trim();
            if (k && v && k.length < 80) data.rows[k] = v;
        }
    });

    console.log('═══ BVC DATA EXTRACTED ═══');
    console.table(data.rows);
    console.log('\nFull JSON:');
    console.log(JSON.stringify(data, null, 2));

    // Copy to clipboard
    try {
        copy(JSON.stringify(data, null, 2));
        console.log('✅ Copied to clipboard!');
    } catch(e) {
        console.log('Copy failed — select and copy manually from above');
    }

    return data;
})();
"""


def generate_futures_console_script() -> str:
    """JS to run on futures.casablanca-bourse.com — extracts all contracts + MASI20 spot."""
    return r"""
// ═══════════════════════════════════════════════════════════════════════════
//  MASI20 FUTURES DATA EXTRACTOR  v4.0
//  Run in Chrome F12 Console on: https://futures.casablanca-bourse.com/
//  Extracts: 4 contract rows + MASI20 spot row with all columns
// ═══════════════════════════════════════════════════════════════════════════
(function extractFutures() {
    const data = { rows: {}, tables: [], cards: [], ts: new Date().toISOString() };

    // ── 1. All key→value from every <tr> ─────────────────────────────────
    document.querySelectorAll("tr").forEach(tr => {
        const cells = tr.querySelectorAll("td, th");
        if (cells.length >= 2) {
            const k = cells[0].innerText.trim();
            const v = cells[cells.length - 1].innerText.trim();
            if (k && v && k.length < 100) data.rows[k] = v;
        }
    });

    // ── 2. Full tables with headers + all rows as arrays ─────────────────
    document.querySelectorAll("table").forEach((tbl, ti) => {
        const headers = [];
        const rows    = [];
        tbl.querySelectorAll("tr").forEach((tr, ri) => {
            const cells = [...tr.querySelectorAll("td, th")]
                          .map(c => c.innerText.replace(/\s+/g," ").trim());
            if (cells.some(c => c.length > 0)) {
                if (ri === 0 || cells[0].match(/INSTR|MASI|VALEUR/i))
                    headers.push(...cells);
                else rows.push(cells);
            }
        });
        if (rows.length > 0) data.tables.push({ idx: ti, headers, rows });
    });

    // ── 3. The futures contracts are also in a styled grid/flex layout ────
    // Try to capture them even if not in <table> tags
    const contractNames = ["MASI20 FUTURE JUI26","MASI20 FUTURE SEP26",
                           "MASI20 FUTURE DEC26","MASI20 FUTURE MAR27"];
    contractNames.forEach(name => {
        const short = name.replace("MASI20 FUTURE ","");
        // Find element containing this contract name
        const el = [...document.querySelectorAll("*")].find(e =>
            e.children.length === 0 &&
            e.innerText.includes(short) &&
            e.innerText.length < 30
        );
        if (el) {
            // Walk up to find the containing row, then get all sibling cells
            let row = el.closest("tr") || el.closest("[class*=row]") || el.parentElement;
            if (row) {
                const cells = [...row.querySelectorAll("td, th, [class*=cell], [class*=col]")]
                              .map(c => c.innerText.replace(/\s+/g," ").trim());
                if (cells.length >= 3) data.rows[name] = cells.join(" | ");
            }
        }
    });

    // ── 4. MASI20 spot cards at top ───────────────────────────────────────
    document.querySelectorAll("[class*='card'],[class*='widget'],[class*='instrument-card']").forEach(el => {
        const txt = el.innerText.trim();
        if (txt.length > 5 && txt.length < 400 && (txt.includes("MASI") || /\d{4,5}/.test(txt)))
            data.cards.push(txt.replace(/\s+/g, " "));
    });

    // ── 5. dt/dd definition lists ─────────────────────────────────────────
    document.querySelectorAll("dt").forEach(dt => {
        const dd = dt.nextElementSibling;
        if (dd && dd.tagName === "DD")
            data.rows[dt.innerText.trim()] = dd.innerText.trim();
    });

    // ── Log & copy ────────────────────────────────────────────────────────
    console.log("=== MASI20 FUTURES ===");
    console.table(data.rows);
    data.tables.forEach((t, i) => {
        console.log(`Table ${i} — headers:`, t.headers);
        console.table(t.rows.slice(0,10));
    });
    console.log("Cards:", data.cards);

    const json = JSON.stringify(data, null, 2);
    try { copy(json); console.log("✅ Copied to clipboard!"); }
    catch(e) { console.log("Manual copy:\n", json); }
    return data;
})();
"""



# ─────────────────────────────────────────────────────────────────────────────
#  ══ 3.  LIQUIDITY MEASURES  ══════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

def compute_liquidity(prices: pd.DataFrame, volumes: pd.DataFrame,
                      returns: pd.DataFrame) -> pd.DataFrame | None:
    tickers = [c for c in returns.columns
               if c in (volumes.columns if volumes is not None else [])
               and c in prices.columns]
    if not tickers:
        return None

    raw = {}
    for t in tickers:
        v = volumes[t].dropna() if volumes is not None else pd.Series(dtype=float)
        r = returns[t].dropna()
        common = v.index.intersection(r.index)
        if len(common) < 20:
            continue
        v_c = v.loc[common].values.astype(float)
        r_c = r.loc[common].values.astype(float)
        mv  = np.where(v_c <= 0, np.nan, v_c)
        # AveVol
        ave_vol = float(np.nanmean(mv))
        # Amihud reciprocal
        valid = (mv > 0) & (np.abs(r_c) > 0) & ~np.isnan(mv)
        if valid.sum() > 5:
            illiq  = float(np.mean(np.abs(r_c[valid]) / mv[valid]))
            amihud = 1.0 / illiq if illiq > 0 else 0.0
        else:
            amihud = 0.0
        # CVVol
        mean_v = float(np.nanmean(mv)); std_v = float(np.nanstd(mv, ddof=1))
        cvvol  = mean_v / std_v if (mean_v > 0 and std_v > 0) else 0.0
        raw[t] = dict(AveVol=ave_vol, Amihud=amihud, CVVol=cvvol)

    if not raw:
        return None
    df = pd.DataFrame(raw).T
    for col in df.columns:
        lo, hi = df[col].min(), df[col].max()
        df[col] = (df[col] - lo) / (hi - lo) if hi > lo else 0.0
    return df


# ─────────────────────────────────────────────────────────────────────────────
#  ══ 4.  OPTIMISATION  ═══════════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

# ── 4a. BNS jump scores (Barndorff-Nielsen & Shephard relative ranking) ──────

def compute_jump_scores(returns: pd.DataFrame,
                        worst_frac: float = JUMP_WORST_FRAC) -> dict:
    """
    BNS jump score per stock.  Stocks are RANKED; the worst `worst_frac`
    fraction is excluded.  At least 3 stocks are always kept.

    Score = mean(max(RV_t / BPV_t − 1, 0))
      RV_t  = r_t²
      BPV_t = (π/2) |r_t| |r_{t-1}|

    Relative approach is correct for MASI20 thin-trading data: ALL stocks
    show elevated absolute BNS — we select relatively smoother ones.
    """
    scores: dict[str, float] = {}
    for t in returns.columns:
        r = returns[t].dropna().values
        if len(r) < 10:
            scores[t] = 0.0
            continue
        abs_r   = np.abs(r)
        rv_day  = r[1:] ** 2
        bpv_day = (np.pi / 2) * abs_r[1:] * abs_r[:-1]
        bpv_safe = np.where(bpv_day > 1e-20, bpv_day, np.nan)
        ratio   = rv_day / bpv_safe
        excess  = np.nanmean(np.maximum(ratio - 1.0, 0.0))
        scores[t] = float(excess) if np.isfinite(excess) else 0.0

    n_total  = len(scores)
    ranked   = sorted(scores.items(), key=lambda x: -x[1])
    n_excl   = min(int(np.floor(n_total * worst_frac)), n_total - 3)
    n_excl   = max(n_excl, 0)
    excl_set = {t for t, _ in ranked[:n_excl]}

    results: dict[str, dict] = {}
    for rank_i, (t, score) in enumerate(ranked, 1):
        results[t] = {
            "bns_score": round(score, 6),
            "rank":      rank_i,
            "excluded":  t in excl_set,
            "n_obs":     int(returns[t].dropna().shape[0]),
        }
    return results


# ── 4b. Volatility constraint helpers ────────────────────────────────────────

def _check_vol_feasibility(X: np.ndarray,
                            vol_max: float | None) -> tuple[float | None, float]:
    """
    Compute min-variance portfolio vol on the eligible universe.
    If vol_max is infeasible, return (None, min_vol) — constraint auto-relaxed.
    """
    N     = X.shape[1]
    Sigma = np.cov(X.T)
    ann   = np.sqrt(252)

    res = minimize(
        lambda w: float(w @ Sigma @ w),
        np.ones(N) / N,
        jac=lambda w: 2 * Sigma @ w,
        method="SLSQP",
        bounds=[(0, 1)] * N,
        constraints=[{"type": "eq", "fun": lambda w: w.sum() - 1}],
        options={"ftol": 1e-10, "maxiter": 1000},
    )
    min_vol = float(np.sqrt(max(res.x @ Sigma @ res.x, 0.0))) * ann \
              if res.success else float(np.sqrt(max(np.ones(N)/N @ Sigma @ np.ones(N)/N, 0.0))) * ann

    if vol_max is None:
        return None, min_vol
    if min_vol > vol_max:
        return None, min_vol   # infeasible — relax
    return vol_max, min_vol


def _vol_constraint_dict(Sigma: np.ndarray,
                          eff_vol_max: float | None) -> dict | None:
    if eff_vol_max is None:
        return None
    ann = np.sqrt(252)
    return {"type": "ineq",
            "fun": lambda w: float(eff_vol_max
                                   - np.sqrt(max(w @ Sigma @ w, 0.0)) * ann)}


def _portfolio_vol(w: np.ndarray, X: np.ndarray) -> float:
    Sigma = np.cov(X.T)
    return float(np.sqrt(max(w @ Sigma @ w, 0.0))) * np.sqrt(252)


# ── 4c. Eligible universe (liquidity + jump filter) ──────────────────────────

def _eligible(r_stocks: pd.DataFrame,
              liq_df:     pd.DataFrame | None,
              measure:    str,
              prefilter:  float,
              jump_flags: dict | None = None) -> tuple[list[str], np.ndarray | None]:
    all_tickers = r_stocks.columns.tolist()

    # Liquidity pre-filter
    if liq_df is not None and measure in liq_df.columns:
        liq_ok = [t for t in all_tickers
                  if t in liq_df.index and liq_df.loc[t, measure] >= prefilter]
        if len(liq_ok) < 3:
            liq_ok = (liq_df[measure].nlargest(max(len(liq_df) // 2, 3))
                      .index.tolist())
            liq_ok = [t for t in liq_ok if t in all_tickers]
    else:
        liq_ok = all_tickers

    # Jump filter
    if jump_flags:
        no_jump = [t for t in all_tickers
                   if not jump_flags.get(t, {}).get("excluded", False)]
        eligible = [t for t in all_tickers if t in liq_ok and t in no_jump]
        if len(eligible) < 3:
            eligible = [t for t in all_tickers if t in liq_ok]
        if len(eligible) < 3:
            eligible = all_tickers
    else:
        eligible = liq_ok if liq_ok else all_tickers

    l_arr = None
    if liq_df is not None and measure in liq_df.columns:
        l_arr = np.array([liq_df.loc[t, measure] if t in liq_df.index else 0.0
                          for t in eligible])
    return eligible, l_arr


def _wal_target(w_ref: np.ndarray,
                l: np.ndarray, frac: float) -> tuple[float, float]:
    l_mv  = float(w_ref @ l)
    l_max = float(l.max()) * 0.95
    return l_mv + frac * max(l_max - l_mv, 0.0), l_mv


# ── 4d. Adaptive Lasso with vol + jump constraints ────────────────────────────

def adaptive_lasso(R_stocks: pd.DataFrame,
                   r_index:   pd.Series,
                   liq_df:    pd.DataFrame | None = None,
                   measure:   str   = LIQ_MEASURE,
                   liq_frac:  float = LIQ_TARGET_FRAC,
                   n_target:  int   = N_ASSETS,
                   vol_max:   float | None = VOL_MAX_DEFAULT,
                   jump_flags: dict | None = None
                   ) -> tuple[pd.Series, float, float, float | None, dict]:
    """
    Adaptive Lasso with:
    • WAL-Amihud liquidity constraint
    • Annualised volatility ceiling (auto-relaxed if infeasible)
    • BNS jump pre-filter (worst jump_worst_frac excluded)

    Returns (weights, te_ann, wal_achieved, l_target, metrics_dict)
    """
    tickers, l_arr = _eligible(R_stocks, liq_df, measure, LIQ_PREFILTER, jump_flags)
    if not tickers:
        return pd.Series(dtype=float), 0.0, float("nan"), None, {}

    R_el = R_stocks[tickers].copy()
    T, N = R_el.shape
    X, y = R_el.values, r_index.values
    Sigma = np.cov(X.T)

    ridge    = Ridge(alpha=1e-3, fit_intercept=False)
    ridge.fit(X, y)
    beta_ols = np.abs(ridge.coef_) + 1e-8
    w_ref    = np.maximum(ridge.coef_, 0)
    w_ref    = w_ref / w_ref.sum() if w_ref.sum() > 0 else np.ones(N) / N

    # Volatility feasibility
    eff_vol_max, min_vol_ach = _check_vol_feasibility(X, vol_max)

    # Constraints
    base_cons = [{"type": "eq", "fun": lambda w: float(w.sum()) - 1.0}]
    l_tgt = None
    wal_cons = []
    if l_arr is not None and liq_frac > 0:
        l_tgt, _ = _wal_target(w_ref, l_arr, liq_frac)
        wal_cons  = [{"type": "ineq",
                      "fun": lambda w, _l=l_arr, _t=l_tgt: float(w @ _l) - _t}]
    vol_cd   = _vol_constraint_dict(Sigma, eff_vol_max)
    vol_cons = [vol_cd] if vol_cd else []
    all_cons = base_cons + wal_cons + vol_cons

    best_w, best_n, best_te = None, 0, np.inf
    rng = np.random.default_rng(0)

    for alpha_val in np.logspace(-4, 1, 60):
        apen = alpha_val / beta_ols
        def obj(w, _a=apen): return float(np.sum((y - X@w)**2)/T + np.sum(_a*np.abs(w)))
        def jac(w, _a=apen): return -2*X.T@(y - X@w)/T + _a*np.sign(w)
        for w0 in [np.ones(N)/N, w_ref, rng.dirichlet(np.ones(N))]:
            res = minimize(obj, w0, jac=jac, method="SLSQP",
                           bounds=[(0,1)]*N, constraints=all_cons,
                           options={"ftol":1e-9, "maxiter":800})
            if not res.success: continue
            w = res.x.copy(); w[w < 1e-4] = 0.0
            if w.sum() > 0: w /= w.sum()
            n_nz = int(np.sum(w > 1e-4))
            te   = float(np.std(y - X@w) * np.sqrt(252))
            if not np.isfinite(te): continue
            if n_nz == n_target and te < best_te:
                best_te, best_w, best_n = te, w.copy(), n_nz
            elif best_w is None or abs(n_nz - n_target) < abs(best_n - n_target):
                best_w, best_n, best_te = w.copy(), n_nz, te

    # Min-variance fallback
    if best_w is None or not np.isfinite(best_te):
        top_n  = min(n_target, N)
        top_idx = np.argsort(np.abs(ridge.coef_))[-top_n:]
        w0_mv   = np.zeros(N); w0_mv[top_idx] = 1.0/top_n
        res_mv  = minimize(lambda w: float(w @ Sigma @ w), w0_mv,
                           jac=lambda w: 2*Sigma@w, method="SLSQP",
                           bounds=[(0,1)]*N, constraints=all_cons,
                           options={"ftol":1e-10, "maxiter":2000})
        if res_mv.success and res_mv.x.sum() > 0:
            best_w = np.maximum(res_mv.x, 0)
            best_w[best_w < 1e-4] = 0.0
            if best_w.sum() > 0: best_w /= best_w.sum()
        else:
            best_w = np.zeros(N); best_w[top_idx] = 1.0/top_n
        best_te = float(np.std(y - X@best_w) * np.sqrt(252))

    result_w = pd.Series(best_w, index=tickers)
    result_w = result_w[result_w > 1e-4].sort_values(ascending=False)

    wal_ach = float("nan")
    if liq_df is not None and l_arr is not None:
        l_dict  = dict(zip(tickers, l_arr))
        wal_ach = float(sum(result_w.get(t, 0) * l_dict.get(t, 0)
                            for t in result_w.index))
    vol_ach = _portfolio_vol(best_w, X)

    metrics = {
        "vol_ann":               round(vol_ach * 100, 4),
        "vol_max_requested":     None if vol_max is None else round(vol_max * 100, 2),
        "vol_max_effective":     None if eff_vol_max is None else round(eff_vol_max * 100, 2),
        "min_achievable_vol":    round(min_vol_ach * 100, 4),
        "vol_constraint_active": eff_vol_max is not None,
        "vol_satisfied":         vol_ach <= (vol_max or np.inf),
        "n_jumped_excluded":     sum(1 for v in (jump_flags or {}).values() if v.get("excluded")),
    }
    return result_w, best_te, wal_ach, l_tgt, metrics


# ── 4e. Bayesian MCMC with vol + jump constraints ─────────────────────────────

def bayesian_sparse(R_stocks: pd.DataFrame,
                    r_index:   pd.Series,
                    liq_df:    pd.DataFrame | None = None,
                    measure:   str   = LIQ_MEASURE,
                    liq_frac:  float = LIQ_TARGET_FRAC,
                    n_samples: int   = N_MCMC,
                    burnin:    int   = MCMC_BURNIN,
                    vol_max:   float | None = VOL_MAX_DEFAULT,
                    jump_flags: dict | None = None
                    ) -> tuple[pd.DataFrame, tuple, float, float | None, dict]:
    """
    Bayesian sparse MCMC with:
    • WAL-Amihud liquidity post-projection
    • Volatility ceiling post-projection
    • BNS jump pre-filter

    Returns (result_df, (te_mean, te_lo95, te_hi95), wal_achieved, l_target, metrics_dict)
    """
    tickers, l_arr = _eligible(R_stocks, liq_df, measure, LIQ_PREFILTER, jump_flags)
    if not tickers:
        return (pd.DataFrame(columns=["Weight"]),
                (0.0, 0.0, 0.0), float("nan"), None, {})

    R_el  = R_stocks[tickers].copy()
    X, y  = R_el.values, r_index.values
    T, N  = X.shape
    Sigma = np.cov(X.T)

    eff_vol_max, min_vol_ach = _check_vol_feasibility(X, vol_max)

    l_tgt = None
    if l_arr is not None and liq_frac > 0:
        w_ols = np.linalg.lstsq(X, y, rcond=None)[0]
        w_pos = np.maximum(w_ols, 0)
        w_pos = w_pos/w_pos.sum() if w_pos.sum() > 0 else np.ones(N)/N
        l_tgt, _ = _wal_target(w_pos, l_arr, liq_frac)

    # MCMC calibration (unchanged from original)
    w_ols  = np.linalg.lstsq(X, y, rcond=None)[0]
    res_   = y - X@w_ols
    mad    = np.median(np.abs(res_ - np.median(res_)))
    sigma2 = max((1.4826*mad)**2, 1e-12)
    tau_c  = 2e-3; Lambda = 1.0/(2.0*tau_c**2)
    eps    = 1e-8
    s_raw  = np.linalg.norm(X, axis=0)/np.sqrt(T)
    alpha  = np.maximum(s_raw, eps)/(np.maximum(s_raw, eps).mean() + eps)

    A_lip  = X.T@X/sigma2 + 2.0*Lambda*np.ones((N, N))
    v_l    = np.random.randn(N); v_l /= np.linalg.norm(v_l)
    for _ in range(40): v_l = A_lip@v_l; v_l /= np.linalg.norm(v_l)
    Lf   = max(float(v_l@A_lip@v_l), 1e-8)
    step = 0.9/(2.0*Lf); lam = 1.0/Lf

    w_ref2 = w_ols - (w_ols.sum()-1)/N
    theta0 = max(N/(np.sum(alpha*np.abs(w_ref2))+eps), 1e-6)
    theta  = theta0; eta = np.log(theta)
    theta_lo, theta_hi = theta0/10, theta0*10
    w = w_ref2.copy(); eta_hist = []
    for k in range(400):
        gf   = -(1/sigma2)*(X.T@(y-X@w)) + 2*Lambda*(w.sum()-1)
        wp   = w - step*gf + np.sqrt(2*step)*np.random.randn(N)
        w    = np.sign(wp)*np.maximum(np.abs(wp)-lam*theta*alpha, 0)
        rho  = 1.0/(k+51)
        eta  = np.clip(eta + rho*(N - theta*np.sum(alpha*np.abs(w))),
                       np.log(theta_lo), np.log(theta_hi))
        theta = np.exp(eta)
        if k >= 150: eta_hist.append(eta)
    if eta_hist:
        wts = np.arange(1, len(eta_hist)+1, dtype=float)
        theta = np.exp(np.average(eta_hist, weights=wts))

    w_samples = np.zeros((n_samples, N))
    for s in range(n_samples + burnin):
        gf = -(1/sigma2)*(X.T@(y-X@w)) + 2*Lambda*(w.sum()-1)
        wp = w - step*gf + np.sqrt(2*step)*np.random.randn(N)
        w  = np.sign(wp)*np.maximum(np.abs(wp)-lam*theta*alpha, 0)
        if s >= burnin: w_samples[s-burnin] = w

    w_map = np.zeros(N); z = np.zeros(N); t_f = 1.0
    for _ in range(1000):
        gz  = -(1/sigma2)*(X.T@(y-X@z)) + 2*Lambda*(z.sum()-1)
        wp  = z - (1/Lf)*gz
        wn  = np.sign(wp)*np.maximum(np.abs(wp)-(1/Lf)*theta*alpha, 0)
        tn  = (1+np.sqrt(1+4*t_f**2))/2
        z   = wn + ((t_f-1)/tn)*(wn-w_map); w_map = wn.copy(); t_f = tn

    post_sds  = np.std(w_samples, axis=0)
    tau_post  = 2.5*np.median(post_sds)
    act_probs = (np.abs(w_samples) >= tau_post).mean(axis=0)
    w_mean    = np.mean(w_samples, axis=0)
    mask      = (np.abs(w_map) >= tau_post) & (act_probs >= 0.50) & (w_map > 0)
    support   = np.where(mask)[0]

    if len(support) >= 2:
        X_S = X[:, support]; N_S = len(support); aS = alpha[support]
        AS  = X_S.T@X_S/sigma2 + 2*Lambda*np.ones((N_S, N_S))
        vS  = np.random.randn(N_S); vS /= np.linalg.norm(vS)
        for _ in range(30): vS = AS@vS; vS /= np.linalg.norm(vS)
        LfS = max(float(vS@AS@vS), 1e-8)
        ws = np.ones(N_S)/N_S; zs = ws.copy(); ts = 1.0
        for _ in range(1500):
            gs  = -(1/sigma2)*(X_S.T@(y-X_S@zs)) + 2*Lambda*(zs.sum()-1)
            wps = zs - (1/LfS)*gs
            wns = np.maximum(wps-(1/LfS)*theta*aS, 0)
            tns = (1+np.sqrt(1+4*ts**2))/2
            zs  = wns + ((ts-1)/tns)*(wns-ws); ws = wns.copy(); ts = tns
        ws = np.maximum(ws-(ws.sum()-1)/N_S, 0)
        if ws.sum() > 0: ws /= ws.sum()
        w_final = np.zeros(N); w_final[support] = ws
    elif len(support) == 1:
        top5 = np.argsort(w_mean)[-5:]
        w_final = np.zeros(N); w_final[top5] = 0.2
    else:
        pos  = np.where(w_mean > 0, w_mean, 0)
        top  = np.argsort(pos)[-(min(N_ASSETS, N)):]
        w_final = np.zeros(N); w_final[top] = pos[top]
        if w_final.sum() > 0: w_final /= w_final.sum()

    # Post-projection: WAL + volatility jointly
    cons_proj = [{"type": "eq", "fun": lambda w: float(w.sum()) - 1.0}]
    if l_arr is not None and l_tgt is not None and liq_frac > 0:
        cons_proj.append({"type": "ineq",
                          "fun": lambda w, _l=l_arr, _t=l_tgt: float(w@_l) - _t})
    vol_cd = _vol_constraint_dict(Sigma, eff_vol_max)
    if vol_cd:
        cons_proj.append(vol_cd)

    w_warm = w_final.copy()
    res_p  = minimize(lambda w: 0.5*float(np.sum((w-w_warm)**2)),
                      w_warm, jac=lambda w: w-w_warm, method="SLSQP",
                      bounds=[(0,1)]*N, constraints=cons_proj,
                      options={"ftol":1e-10, "maxiter":2000})
    if res_p.success and res_p.x.sum() > 0:
        w_final = np.maximum(res_p.x, 0)
        w_final[w_final < 1e-4] = 0.0
        if w_final.sum() > 0: w_final /= w_final.sum()

    wal_ach = float(w_final @ l_arr) if l_arr is not None else float("nan")
    vol_ach = _portfolio_vol(w_final, X)
    te_samp = np.std(y[:, None] - X@w_samples.T, axis=0)*np.sqrt(252)

    result  = pd.DataFrame({"Weight": w_final, "ActP": act_probs, "PostMean": w_mean},
                            index=tickers)
    result  = result[result["Weight"] > 1e-6].sort_values("Weight", ascending=False)

    metrics = {
        "vol_ann":               round(vol_ach * 100, 4),
        "vol_max_requested":     None if vol_max is None else round(vol_max * 100, 2),
        "vol_max_effective":     None if eff_vol_max is None else round(eff_vol_max * 100, 2),
        "min_achievable_vol":    round(min_vol_ach * 100, 4),
        "vol_constraint_active": eff_vol_max is not None,
        "vol_satisfied":         vol_ach <= (vol_max or np.inf),
        "n_jumped_excluded":     sum(1 for v in (jump_flags or {}).values() if v.get("excluded")),
    }
    return (result,
            (float(te_samp.mean()), float(np.percentile(te_samp, 2.5)),
             float(np.percentile(te_samp, 97.5))),
            wal_ach, l_tgt, metrics)
    tickers, l_arr = _eligible(R_stocks, liq_df, measure, LIQ_PREFILTER)
    if not tickers:
        return pd.Series(dtype=float), 0.0, float("nan"), None

    R_el = R_stocks[tickers].copy()
    T, N = R_el.shape
    X, y = R_el.values, r_index.values

    ridge    = Ridge(alpha=1e-3, fit_intercept=False)
    ridge.fit(X, y)
    beta_ols = np.abs(ridge.coef_) + 1e-8

    w_ref = np.maximum(ridge.coef_, 0)
    w_ref = w_ref / w_ref.sum() if w_ref.sum() > 0 else np.ones(N)/N

    wal_cons = []
    l_tgt    = None
    if l_arr is not None and liq_frac > 0:
        l_tgt, _ = _wal_target(w_ref, l_arr, liq_frac)
        wal_cons  = [{"type":"ineq",
                      "fun": lambda w, _l=l_arr, _t=l_tgt: float(w @ _l) - _t}]

    base_cons = [{"type":"eq","fun": lambda w: float(w.sum()) - 1.0}]
    all_cons  = base_cons + wal_cons

    best_w, best_n, best_te = None, 0, np.inf

    for alpha in np.logspace(-4, 1, 40):
        apen     = alpha / beta_ols
        def obj(w, _a=apen): return float(np.sum((y - X@w)**2)/T + np.sum(_a * np.abs(w)))
        def jac(w, _a=apen): return -2*X.T@(y - X@w)/T + _a*np.sign(w)

        res = minimize(obj, np.ones(N)/N, jac=jac, method="SLSQP",
                       bounds=[(0,1)]*N, constraints=all_cons,
                       options={"ftol":1e-9, "maxiter":500})
        if not res.success:
            continue

        w = res.x.copy(); w[w < 1e-4] = 0.0
        if w.sum() > 0: w /= w.sum()
        n_nz = int(np.sum(w > 1e-4))
        te   = float(np.std(y - X@w) * np.sqrt(252))

        if n_nz == n_target and te < best_te:
            best_te, best_w, best_n = te, w.copy(), n_nz
        if best_w is None or abs(n_nz - n_target) < abs(best_n - n_target):
            best_w, best_n, best_te = w.copy(), n_nz, te

    if best_w is None:
        best_w = np.ones(N)/N

    result = pd.Series(best_w, index=tickers)
    result = result[result > 1e-4].sort_values(ascending=False)

    wal_ach = float("nan")
    if liq_df is not None and l_arr is not None:
        wal_ach = float(sum(result.get(t, 0) * liq_df.loc[t, measure]
                            for t in result.index if t in liq_df.index))
    return result, best_te, wal_ach, l_tgt


def run_rebalance(prices: pd.DataFrame, volumes: pd.DataFrame,
                  liq_frac: float = LIQ_TARGET_FRAC,
                  n_assets: int = N_ASSETS,
                  status_cb=None,
                  vol_max: float | None = VOL_MAX_DEFAULT,
                  jump_worst_frac: float = JUMP_WORST_FRAC) -> dict:
    """Run Lasso + Bayesian optimisation with WAL, vol ceiling, and jump filter."""

    stock_cols = [c for c in prices.columns if c != "MASI20"]
    if "MASI20" not in prices.columns:
        return {"error": "MASI20.xlsx manquant — ajoutez-le dans le dossier data/"}
    if len(stock_cols) < 3:
        return {"error": f"Seulement {len(stock_cols)} ticker(s) chargé(s). Minimum 3 requis."}

    rets     = np.log(prices / prices.shift(1)).dropna()
    r_stocks = rets[stock_cols].dropna(how="all")
    r_index  = rets["MASI20"].reindex(r_stocks.index).fillna(0)

    common   = r_stocks.index.intersection(r_index.dropna().index)
    r_stocks = r_stocks.loc[common].dropna(axis=1, thresh=int(0.6*len(common)))
    r_index  = r_index.loc[common]

    if len(r_stocks) < 60:
        return {"error": f"Seulement {len(r_stocks)} jours de données alignées. Minimum 60."}

    r_stocks   = r_stocks.iloc[-252:]
    r_index    = r_index.iloc[-252:]
    stock_cols = r_stocks.columns.tolist()

    vol_tr = volumes.reindex(r_stocks.index).fillna(0) if volumes is not None else None
    prc_tr = prices[stock_cols].reindex(r_stocks.index).ffill()

    if status_cb: status_cb("📐 Calcul des scores de liquidité WAL…")
    liq_df = compute_liquidity(prc_tr, vol_tr, r_stocks)

    if status_cb: status_cb(f"📉 Détection des sauts BNS (exclusion pire {jump_worst_frac:.0%})…")
    jump_flags = compute_jump_scores(r_stocks, jump_worst_frac)
    n_excl = sum(1 for v in jump_flags.values() if v.get("excluded"))

    if status_cb: status_cb(f"🔵 Adaptive Lasso + WAL + vol ≤ {vol_max*100:.0f}% + {n_excl} sauts exclus…")
    lasso_w, lasso_te, lasso_wal, lasso_ltgt, lasso_m = adaptive_lasso(
        r_stocks, r_index, liq_df, LIQ_MEASURE, liq_frac, n_assets,
        vol_max=vol_max, jump_flags=jump_flags)

    if status_cb: status_cb(f"🟣 Bayesian MCMC + WAL + vol + sauts…")
    bayes_df, bayes_te, bayes_wal, bayes_ltgt, bayes_m = bayesian_sparse(
        r_stocks, r_index, liq_df, LIQ_MEASURE, liq_frac,
        n_samples=N_MCMC, burnin=MCMC_BURNIN,
        vol_max=vol_max, jump_flags=jump_flags)

    ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
    res = {
        "run_date":        date.today().isoformat(),
        "run_ts":          ts,
        "n_days":          len(r_stocks),
        "stock_cols":      stock_cols,
        "liq_frac":        liq_frac,
        "vol_max":         vol_max,
        "jump_worst_frac": jump_worst_frac,
        "jump_analysis":   jump_flags,
        "lasso": {
            "weights":               lasso_w.to_dict(),
            "te_ann":                round(lasso_te*100, 4),
            "wal":                   round(lasso_wal, 6) if not np.isnan(lasso_wal) else None,
            "l_target":              round(lasso_ltgt, 6) if lasso_ltgt else None,
            "vol_ann":               lasso_m.get("vol_ann"),
            "vol_max_requested":     lasso_m.get("vol_max_requested"),
            "vol_constraint_active": lasso_m.get("vol_constraint_active"),
            "vol_satisfied":         lasso_m.get("vol_satisfied"),
            "min_achievable_vol":    lasso_m.get("min_achievable_vol"),
            "n_jumped_excluded":     lasso_m.get("n_jumped_excluded"),
        },
        "bayes": {
            "weights":               bayes_df["Weight"].to_dict(),
            "te_ann":                round(bayes_te[0]*100, 4),
            "te_lo95":               round(bayes_te[1]*100, 4),
            "te_hi95":               round(bayes_te[2]*100, 4),
            "wal":                   round(bayes_wal, 6) if not np.isnan(bayes_wal) else None,
            "l_target":              round(bayes_ltgt, 6) if bayes_ltgt else None,
            "vol_ann":               bayes_m.get("vol_ann"),
            "vol_max_requested":     bayes_m.get("vol_max_requested"),
            "vol_constraint_active": bayes_m.get("vol_constraint_active"),
            "vol_satisfied":         bayes_m.get("vol_satisfied"),
            "min_achievable_vol":    bayes_m.get("min_achievable_vol"),
            "n_jumped_excluded":     bayes_m.get("n_jumped_excluded"),
        },
        "liquidity": liq_df.to_dict() if liq_df is not None else {},
    }
    res_safe = _np_safe(res)
    (RESULTS_DIR / f"rebalance_{ts}.json").write_text(json.dumps(res_safe, indent=2))
    (RESULTS_DIR / "latest.json").write_text(json.dumps(res_safe, indent=2))
    return res_safe


def load_latest() -> dict | None:
    p = RESULTS_DIR / "latest.json"
    return json.loads(p.read_text()) if p.exists() else None


# ─────────────────────────────────────────────────────────────────────────────
#  ══ 6.  HEDGE CALCULATOR  ══════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

def compute_hedge(portfolio_value, weights, current_prices,
                  futures_price, futures_lot=100, hedge_ratio=1.0):
    hedge_target = portfolio_value * hedge_ratio
    rows, total_alloc = [], 0.0
    for ticker, w in weights.items():
        px = current_prices.get(ticker)
        if not px or px <= 0: continue
        alloc = hedge_target * w
        qty   = int(alloc / px)
        actual = qty * px
        fee    = actual * FEES["one_way"]
        total_alloc += actual
        rows.append({
            "Ticker": ticker,
            "Société": TICKER_NAMES.get(ticker, ticker),
            "Poids (%)": round(w*100, 3),
            "Cours (MAD)": round(px, 2),
            "Quantité": qty,
            "Montant (MAD)": round(actual, 0),
            "Frais BVC": round(fee, 0),
        })
    df = pd.DataFrame(rows)
    gap = (portfolio_value * hedge_ratio) - total_alloc
    gap_pct = gap / portfolio_value * 100 if portfolio_value else 0
    n_fut = round(portfolio_value / (futures_price * futures_lot), 2) if futures_price > 0 else 0
    return {
        "table":              df,
        "portfolio_value":    portfolio_value,
        "hedge_value":        round(total_alloc, 0),
        "gap_mad":            round(gap, 0),
        "gap_pct":            round(gap_pct, 4),
        "total_fees":         round(sum(r["Frais BVC"] for r in rows), 0),
        "n_futures":          n_fut,
    }


# ─────────────────────────────────────────────────────────────────────────────
#  ══ 7.  STREAMLIT PAGES  ════════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

GOLD = "#C8A951"

def _badge(val, fmt="{:.2f}%"):
    c = "#00d084" if val >= 0 else "#ff4b4b"
    return f'<span style="color:{c};font-weight:700">{fmt.format(val)}</span>'


# ── PAGE: DASHBOARD ──────────────────────────────────────────────────────────
def page_dashboard(prices, volumes, meta):
    st.title("📊 MASI20 Hedge Platform — Tableau de Bord")
    latest = load_latest()

    # ── Live MASI20 — always use the freshest available value ─────────────────
    sess        = bvc_session_status()
    masi_live   = _get_live_masi20(sess, prices)   # futures JSON > session_state > Excel

    # Auto-refresh every 5 min during live session (keeps MASI20 current)
    if sess["is_live"]:
        st.markdown(
            '<meta http-equiv="refresh" content="300">',
            unsafe_allow_html=True,
        )
        st.success(f"🟢 {sess['message']}  |  Actualisation auto toutes les 5 min")
    else:
        st.warning(f"🔴 {sess['message']}")

    # ── KPIs — row 1 ─────────────────────────────────────────────────────────
    k1, k2, k3, k4 = st.columns(4)

    # MASI20: prefer live value; use Excel only as fallback
    if masi_live:
        masi_excel = None
        if prices is not None and "MASI20" in prices.columns:
            s = prices["MASI20"].dropna()
            if len(s) >= 2:
                masi_excel = float(s.iloc[-1])
        prev_close = masi_excel if masi_excel else masi_live
        chg = (masi_live / prev_close - 1) * 100 if prev_close else 0.0
        k1.metric("MASI20 (live)" if sess["is_live"] else "MASI20 (dernier)",
                  f"{masi_live:,.2f}", f"{chg:+.2f}%", delta_color="normal")
    elif prices is not None and "MASI20" in prices.columns:
        masi = prices["MASI20"].dropna()
        if len(masi) >= 2:
            chg = (masi.iloc[-1]/masi.iloc[-2]-1)*100
            k1.metric("MASI20 (dernier)", f"{masi.iloc[-1]:,.2f}",
                      f"{chg:+.2f}%", delta_color="normal")
    else:
        k1.metric("MASI20", "N/A")

    loaded = len(meta) if meta else 0
    k2.metric("Tickers chargés", f"{loaded} / {len(TICKERS)}")

    if latest:
        k3.metric("Lasso TE (ann.)", f"{latest['lasso']['te_ann']:.3f}%",
                  f"{latest.get('n_days', latest['lasso'].get('n_days','?'))} jours")
        te_lo = latest['bayes'].get('te_lo95', 0)
        te_hi = latest['bayes'].get('te_hi95', 0)
        k4.metric("Bayes TE (ann.)", f"{latest['bayes']['te_ann']:.3f}%",
                  f"IC 95%: [{te_lo:.3f}–{te_hi:.3f}%]")
    else:
        k3.metric("Lasso TE", "—", "Lancez le rééquilibrage")
        k4.metric("Bayes TE", "—")

    # ── Beta metrics (Lasso β and Bayes β vs MASI20) ─────────────────────────
    if latest and prices is not None and "MASI20" in prices.columns:
        rets      = np.log(prices / prices.shift(1)).dropna()
        r_masi    = rets["MASI20"].dropna()
        var_masi  = float(r_masi.var())

        def _portfolio_beta(weights: dict) -> float | None:
            if not weights or var_masi <= 0:
                return None
            w_series = pd.Series(weights)
            tickers  = [t for t in w_series.index if t in rets.columns]
            if not tickers:
                return None
            r_pf = rets[tickers].dot(w_series[tickers] / w_series[tickers].sum())
            common = r_pf.index.intersection(r_masi.index)
            if len(common) < 20:
                return None
            cov = float(r_pf.loc[common].cov(r_masi.loc[common]))
            return round(cov / var_masi, 4)

        beta_lasso = _portfolio_beta(latest["lasso"]["weights"])
        beta_bayes = _portfolio_beta(latest["bayes"]["weights"])

        b1, b2, b3, b4 = st.columns(4)
        if beta_lasso is not None:
            b1.metric("β Lasso / MASI20", f"{beta_lasso:.4f}",
                      help="Sensibilité du portefeuille Lasso aux mouvements du MASI20. "
                           "β=1 → réplique parfaitement, β<1 → moins volatile.")
        if beta_bayes is not None:
            b2.metric("β Bayes / MASI20", f"{beta_bayes:.4f}",
                      help="Sensibilité du portefeuille Bayes aux mouvements du MASI20.")
        if beta_lasso is not None and beta_bayes is not None:
            b3.metric("Vol Lasso (ann.)",
                      f"{latest['lasso'].get('vol_ann','—')}%"
                      if latest['lasso'].get('vol_ann') else "—")
            b4.metric("Vol Bayes (ann.)",
                      f"{latest['bayes'].get('vol_ann','—')}%"
                      if latest['bayes'].get('vol_ann') else "—")

    st.divider()

    # ── Price chart ───────────────────────────────────────────────────────────
    if prices is not None and "MASI20" in prices.columns:
        st.subheader("Évolution MASI20 & constituants")
        fig = go.Figure()
        masi = prices["MASI20"].dropna()

        # Add live MASI20 point if it differs from last Excel value
        masi_plot = masi.copy()
        if masi_live and abs(masi_live - float(masi.iloc[-1])) > 0.01:
            masi_plot.loc[pd.Timestamp.now()] = masi_live

        fig.add_trace(go.Scatter(x=masi_plot.index, y=masi_plot/masi_plot.iloc[0]*100,
                                 name="MASI20", line=dict(color=GOLD, width=2.5)))
        stock_cols = [c for c in prices.columns if c != "MASI20"]
        lasso_tks  = list(latest["lasso"]["weights"].keys()) if latest else stock_cols[:5]
        colors_list= ["#2196F3","#FF5722","#4CAF50","#9C27B0","#00BCD4"]
        for i, tk in enumerate(lasso_tks[:5]):
            if tk in prices.columns:
                s = prices[tk].dropna()
                if len(s) > 0:
                    fig.add_trace(go.Scatter(x=s.index, y=s/s.iloc[0]*100,
                                             name=tk, line=dict(width=1, color=colors_list[i%5]),
                                             opacity=0.75))
        fig.update_layout(template="plotly_dark", height=360,
                          yaxis_title="Base 100", legend=dict(orientation="h", y=-0.25),
                          margin=dict(t=10, b=60))
        st.plotly_chart(fig, use_container_width=True)

    # ── Weights ───────────────────────────────────────────────────────────────
    if latest:
        st.subheader("⚖️ Poids du portefeuille de couverture")
        c1, c2 = st.columns(2)
        for col, method, key in [(c1,"Adaptive Lasso","lasso"),
                                  (c2,"Bayesian MCMC","bayes")]:
            with col:
                r = latest[key]
                beta_val = beta_lasso if key == "lasso" else beta_bayes \
                           if latest and prices is not None and "MASI20" in prices.columns else None
                st.markdown(
                    f"**{method}**  TE=`{r['te_ann']:.3f}%`"
                    + (f"  β=`{beta_val:.4f}`" if beta_val is not None else "")
                )
                wdict = r["weights"]
                df_w  = pd.DataFrame([
                    {"Ticker": t, "Société": TICKER_NAMES.get(t,t), "Poids (%)": round(v*100,2)}
                    for t,v in sorted(wdict.items(), key=lambda x:-x[1])
                ])
                st.dataframe(df_w, hide_index=True, use_container_width=True)
                if wdict:
                    fig_p = go.Figure(go.Pie(labels=list(wdict.keys()),
                                             values=[v*100 for v in wdict.values()], hole=0.42))
                    fig_p.update_layout(template="plotly_dark", height=240,
                                        showlegend=True, margin=dict(t=5,b=5,l=5,r=5))
                    st.plotly_chart(fig_p, use_container_width=True)

    # ── Data status ───────────────────────────────────────────────────────────
    st.divider()
    st.subheader("📁 Statut des fichiers de données")
    rows_status = []
    for t in TICKERS:
        m = meta.get(t, {}) if meta else {}
        rows_status.append({
            "Ticker": t,
            "Société": TICKER_NAMES.get(t, t),
            "Fichier": "✅" if (DATA_DIR / f"{t}.xlsx").exists() else "❌",
            "Observations": m.get("rows", 0),
            "Dernière date": m.get("last_date", "—"),
            "Dernier cours": f"{m['last_close']:,.2f} MAD" if m.get("last_close") else "—",
        })
    st.dataframe(pd.DataFrame(rows_status), hide_index=True, use_container_width=True)


# ── PAGE: SCRAPER ─────────────────────────────────────────────────────────────
def page_scraper(meta):
    st.title("🤖 Scraper BVC — Données en Temps Réel")

    # ── Session status banner ────────────────────────────────────────────
    sess = bvc_session_status()
    if sess["is_live"]:
        st.success(sess["message"] +
                   "  |  **Mode LIVE** : données intraday → `live_data/` uniquement")
        st.info("⚠️ Les données LIVE **ne sont pas** écrites dans les fichiers Excel "
                "(pour garder l'historique propre). Seule la clôture officielle (après 15h30) "
                "est ajoutée à l'Excel.")
    else:
        st.warning(sess["message"] +
                   "  |  **Mode CLÔTURE** : données → fichiers Excel")
        if sess["is_holiday"]:
            st.error("🚫 Aujourd'hui est un jour férié marocain — "
                     "aucune écriture Excel ne sera effectuée pour la date du jour.")

    st.markdown(f"**Heure actuelle (Maroc WAT):** `{sess['now_mar'].strftime('%A %d/%m/%Y %H:%M:%S')}`")
    st.divider()

    tab1, tab2, tab3 = st.tabs(["📈 Actions MASI20", "📊 Futures MASI20", "📉 Indice MASI20"])

    # ════════════════════════════════════════════════════════════════
    # TAB 1 — STOCK SCRAPER
    # ════════════════════════════════════════════════════════════════
    with tab1:
        st.subheader("Scraper les cours des 20 actions du MASI20")

        # ── Ticker selection — always visible, with "All" shortcut ──
        col_top1, col_top2 = st.columns([4, 1])
        with col_top1:
            ticker_sel = st.multiselect(
                "Tickers à scraper",
                options=TICKERS,
                default=TICKERS,
                format_func=lambda t: f"{t} — {TICKER_NAMES.get(t, t)}",
                key="ticker_multisel",
            )

        with col_top2:
            # Before market opens (< 09:30), the data on BVC is still yesterday's close
            # so default to the previous trading day automatically
            _sess_now = bvc_session_status()
            _before_open = (
                _sess_now["is_trading_day"]
                and _sess_now["now_mar"].hour * 60 + _sess_now["now_mar"].minute < 9 * 60 + 30
            )
            _default_date = (
                last_trading_day(date.today() - timedelta(days=1))
                if _before_open else date.today()
            )
            target_date = st.date_input(
                "Date cible",
                value=_default_date,
                help=(
                    "⚠️ Avant 09:30 : date automatiquement fixée à J-1 "
                    "(les données BVC sont encore celles de la clôture précédente).\n"
                    "Modifiable si nécessaire."
                ),
            )
            if _before_open:
                st.caption(f"⏰ Avant ouverture → date J-1 : **{_default_date.strftime('%d/%m/%Y')}**")

        # Backfill option
        also_prev = st.checkbox(
            "📅 Enregistrer aussi la clôture précédente (comble les jours manquants)",
            value=True,
            help="La page BVC affiche toujours 'Previous closing price'.\n"
                 "Cette option l'enregistre automatiquement au jour J-1."
        )

        # ALWAYS-VISIBLE scrape button (fixed bug #3)
        n_sel = len(ticker_sel)
        st.markdown(f"**{n_sel} ticker(s) sélectionné(s)**")
        scrape_btn = st.button(
            f"▶️ Lancer le scrape ({n_sel} ticker{'s' if n_sel > 1 else ''})",
            type="primary",
            use_container_width=True,
            disabled=(n_sel == 0),
            key="scrape_stocks_btn",
        )

        if n_sel == 0:
            st.info("👆 Sélectionnez au moins un ticker pour activer le bouton.")

        # ── Scraping execution ──────────────────────────────────────
        if scrape_btn and ticker_sel:
            sess_now  = bvc_session_status()
            is_live   = sess_now["is_live"]
            progress  = st.progress(0.0, text="Initialisation (requests → Selenium fallback)…")
            log_box   = st.empty()
            log_lines = []

            if is_live:
                log_lines.append(f"📡 MODE LIVE — {sess_now['now_mar'].strftime('%H:%M')} WAT — données intraday vers live_data/")
            else:
                log_lines.append(f"📋 MODE CLÔTURE — données vers fichiers Excel ({target_date.strftime('%d/%m/%Y')})")

            results_cache: dict[str, dict] = {}

            for i, ticker in enumerate(ticker_sel):
                frac = (i + 0.3) / n_sel
                progress.progress(frac,
                    text=f"🔍 Scraping {ticker} ({i+1}/{n_sel}) — "
                         f"URL: casablanca-bourse.com/.../instruments/{ticker}")

                scrape = scrape_bvc_ticker(ticker)
                scrape["session_mode"] = sess_now["mode"]
                results_cache[ticker] = scrape

                if is_live:
                    # ── LIVE: snapshot to live_data/, NOT Excel ─────
                    s1 = save_live_snapshot(ticker, scrape)
                    log_lines.append(s1)
                else:
                    # ── CLOSED: write closing price to Excel ─────────
                    if not is_valid_trading_day(target_date):
                        log_lines.append(
                            f"⛔ {ticker}: {target_date.strftime('%d/%m/%Y')} = "
                            f"jour non ouvré — skipped")
                    elif scrape.get("price"):
                        s1 = append_scrape_to_excel(ticker, scrape, target_date, DATA_DIR)
                        log_lines.append(s1)
                    else:
                        log_lines.append(
                            f"⚠️  {ticker}: pas de prix — {scrape.get('error','?')[:80]}")

                # ── Backfill: "Previous closing price" → last valid J-1 ──
                # BVC "Previous closing price" = official close of the prior session.
                # We store ONLY the close. All intraday fields (open/high/low/vol/qty)
                # are unknown for that prior day — they stay blank in Excel.
                if not is_live and also_prev and scrape.get("prev_close"):
                    prev_date = target_date - timedelta(days=1)
                    while not is_valid_trading_day(prev_date):
                        prev_date -= timedelta(days=1)
                    scrape_prev = {
                        "ticker":        ticker,
                        "scrape_ts":     scrape["scrape_ts"],
                        "price":         scrape["prev_close"],  # only the close is known
                        "open":          None,    # unknown for prior day
                        "high":          None,    # unknown
                        "low":           None,    # unknown
                        "volume_mad":    None,    # unknown
                        "qty_traded":    None,    # unknown
                        "n_trans":       None,    # unknown
                        "capitalisation":scrape.get("capitalisation"),
                        "change_pct":    None,
                        "prev_close":    None,
                        "error":         None,
                        "_is_backfill":  True,    # flag → don't overwrite good data
                    }
                    s2 = append_scrape_to_excel(ticker, scrape_prev, prev_date, DATA_DIR)
                    log_lines.append(f"   ↳ Clôture préc. {prev_date.strftime('%d/%m')}: {s2}")

                log_box.code("\n".join(log_lines[-25:]), language=None)
                time.sleep(1.2)

            progress.progress(1.0, text="✅ Scrape terminé!")

            # ── Auto-save MASI20 from futures JSON when all 20 tickers selected ──
            if len(ticker_sel) == len(TICKERS) and not is_live:
                for fname in ["futures_selenium.json", "futures_manual.json"]:
                    lf = LOG_DIR / fname
                    if lf.exists():
                        try:
                            entries = json.loads(lf.read_text())
                            if entries:
                                _, mdf = _build_futures_tables(entries[-1])
                                if len(mdf) > 0:
                                    r0 = mdf.iloc[0]
                                    def _pv(s):
                                        try: return float(str(s).replace(" ","").replace(",","."))
                                        except: return None
                                    m20_sc = {
                                        "valeur":     _pv(r0.get("Valeur")),
                                        "haut":       None,
                                        "bas":        None,
                                        "var_veille": _pv(r0.get("Variation (%)")),
                                        "var_ytd":    None,
                                        "method":     "futures_scrape",
                                        "error":      None,
                                    }
                                    if m20_sc["valeur"] and is_valid_trading_day(target_date):
                                        m20_status = _append_masi20_extended(
                                            m20_sc, target_date, DATA_DIR,
                                            veille=_pv(r0.get("Veille")),
                                            var_pts=_pv(r0.get("Variation (pts)"))
                                        )
                                        log_lines.append(f"📉 MASI20: {m20_status}")
                                        log_box.code("\n".join(log_lines[-25:]), language=None)
                                    break
                        except Exception:
                            pass

            # ── Results summary table ───────────────────────────────
            st.subheader("📋 Résultats")
            rows_r = []
            ok_count = 0
            for t, s in results_cache.items():
                ok = s.get("price") is not None
                if ok: ok_count += 1
                cap = s.get("capitalisation")
                rows_r.append({
                    "Ticker":          t,
                    "Société":         TICKER_NAMES.get(t, t),
                    "Méthode":         s.get("method", "—"),
                    "Cours actuel":    f"{s['price']:,.2f}" if ok else "❌",
                    "Variation %":     f"{s['change_pct']:+.2f}%" if s.get("change_pct") else "—",
                    "Ouverture":       f"{s['open']:,.2f}" if s.get("open") else "—",
                    "Haut":            f"{s['high']:,.2f}" if s.get("high") else "—",
                    "Bas":             f"{s['low']:,.2f}" if s.get("low") else "—",
                    "Clôt. préc.":     f"{s['prev_close']:,.2f}" if s.get("prev_close") else "—",
                    "Volume MAD":      f"{s['volume_mad']:,.0f}" if s.get("volume_mad") else "—",
                    "Quantité":        f"{s['qty_traded']:,.0f}" if s.get("qty_traded") else "—",
                    "Capitalisation":  f"{cap/1e9:,.2f} Md" if cap and cap > 1e6 else (
                                       f"{cap:,.0f}" if cap else "—"),
                    "Statut":          "✅" if ok else f"❌ {(s.get('error') or '')[:40]}",
                })

            st.dataframe(pd.DataFrame(rows_r), hide_index=True, use_container_width=True)
            if ok_count == n_sel:
                st.success(f"✅ {ok_count}/{n_sel} tickers scrapés avec succès!")
            elif ok_count > 0:
                st.warning(f"⚠️ {ok_count}/{n_sel} tickers OK. "
                           f"Vérifiez Chrome/Selenium pour les autres.")
            else:
                st.error("❌ Aucun ticker scrappé. Vérifiez:\n"
                         "`pip install requests beautifulsoup4 selenium webdriver-manager`")

            # Refresh data cache
            st.cache_data.clear()

        # ── Console script fallback ────────────────────────────────
        with st.expander("🖥️ Méthode manuelle — Script Console Chrome (fallback)"):
            st.markdown("""
            Si Selenium ne fonctionne pas, utilisez ce script dans Chrome :
            1. Ouvrez `https://www.casablanca-bourse.com/en/live-market/instruments/ATW?pwa=1`
            2. **F12** → **Console** → collez le script → **Entrée**
            3. Les données sont copiées dans votre presse-papier
            4. Collez le JSON dans le champ ci-dessous
            """)
            st.code(generate_bvc_console_script(), language="javascript")

            pasted_stock = st.text_area("📋 Collez le JSON extrait ici", height=100,
                                         key="paste_stock_json")
            date_manual  = st.date_input("Date à enregistrer", value=date.today(),
                                          key="manual_date")
            if st.button("💾 Enregistrer données manuelles", key="save_manual"):
                if pasted_stock:
                    try:
                        d = json.loads(pasted_stock.strip())
                        ticker = d.get("ticker")
                        rows   = d.get("rows", {})
                        if not ticker:
                            st.error("Ticker non trouvé dans le JSON")
                        else:
                            # Build scrape dict from rows
                            def _rget(keys):
                                for k in keys:
                                    v = next((vv for kk, vv in rows.items()
                                              if k.lower() in kk.lower()), None)
                                    if v: return _clean_num(v)
                                return None
                            s = {
                                "ticker":   ticker,
                                "scrape_ts":datetime.now().isoformat(),
                                "price":    _rget(["Price","Prix"]),
                                "open":     _rget(["Opening","Ouverture"]),
                                "high":     _rget(["High","Haut"]),
                                "low":      _rget(["Low","Bas"]),
                                "prev_close":_rget(["Previous closing","Dernier cours"]),
                                "volume_mad":_rget(["Volume"]),
                                "qty_traded":_rget(["Quantity","Titres"]),
                                "n_trans":  _rget(["transactions"]),
                                "capitalisation":_rget(["Capitalisation"]),
                                "error":    None,
                            }
                            status = append_scrape_to_excel(ticker, s, date_manual, DATA_DIR)
                            st.success(status)
                            st.cache_data.clear()
                    except json.JSONDecodeError:
                        st.error("JSON invalide")

        # ── Statut fichiers ────────────────────────────────────────
        st.divider()
        st.subheader("📁 Statut des fichiers Excel")
        rows_status = []
        for t in TICKERS:
            m = (meta or {}).get(t, {})
            rows_status.append({
                "Ticker":        t,
                "Société":       TICKER_NAMES.get(t, t),
                "Fichier":       "✅" if (DATA_DIR / f"{t}.xlsx").exists() else "❌ Manquant",
                "Lignes":        m.get("rows", 0),
                "Dernière date": m.get("last_date", "—"),
                "Dernier cours": f"{m['last_close']:,.2f} MAD" if m.get("last_close") else "—",
            })
        st.dataframe(pd.DataFrame(rows_status), hide_index=True, use_container_width=True)

    # ════════════════════════════════════════════════════════════════
    # TAB 2 — FUTURES SCRAPER
    # ════════════════════════════════════════════════════════════════
    with tab2:
        st.subheader("MASI20 Futures — `futures.casablanca-bourse.com`")

        # ── Full-width Selenium button ───────────────────────────────
        if st.button("🔄 Scraper MASI20 Futures (Selenium)",
                     type="primary", use_container_width=True, key="fut_scrape_btn"):
            with st.spinner("Chargement de futures.casablanca-bourse.com…"):
                fut = scrape_futures_selenium()
            _log_futures(fut)
            st.session_state["last_futures"] = fut

            # ── Extract MASI20 spot and push to session_state ───────────
            # This makes it available to the pricer, hedge calc, and portfolio tracker
            try:
                _, _m20df = _build_futures_tables(fut)
                if len(_m20df) > 0:
                    _val_raw = _m20df["Valeur"].iloc[0]
                    if _val_raw and _val_raw != "—":
                        _val = float(str(_val_raw).replace(" ","").replace(",","."))
                        if 500 < _val < 5000:
                            st.session_state["masi20_live"] = _val
                            # Clear data cache so all pages see the new MASI20 value
                            st.cache_data.clear()
            except Exception:
                pass

            if fut.get("error") and not fut.get("raw_rows"):
                st.error(f"❌ {fut['error']}")

        # ── Display tables (from session state or last log) ──────────
        fut_data = st.session_state.get("last_futures")
        if fut_data is None:
            # Try loading from log
            for fname in ["futures_selenium.json", "futures_manual.json"]:
                lf = LOG_DIR / fname
                if lf.exists():
                    try:
                        entries = json.loads(lf.read_text())
                        if entries:
                            fut_data = entries[-1]
                            break
                    except Exception:
                        pass

        if fut_data:
            ts = fut_data.get("scrape_ts") or fut_data.get("saved_at","")
            st.caption(f"🕐 Données du : {ts}")

            fut_df, m20_df = _build_futures_tables(fut_data)

            # ── Table 1: 4 contracts × 14 columns ───────────────────
            st.markdown("#### 📊 Contrats MASI20 Futures")
            # Color Var.% column styling
            def _style_var(val):
                if val == "—" or not isinstance(val, str): return ""
                v = val.replace("%","").replace(",",".").replace("+","").strip()
                try:
                    f = float(v)
                    return "color:#4CAF50;font-weight:700" if f > 0                            else "color:#ff4b4b;font-weight:700" if f < 0 else ""
                except Exception:
                    return ""
            if "Var. %" in fut_df.columns:
                st.dataframe(
                    fut_df.style.map(_style_var, subset=["Var. %"]),
                    hide_index=True, use_container_width=True
                )
            else:
                st.dataframe(fut_df, hide_index=True, use_container_width=True)

            st.divider()

            # ── Table 2: MASI20 spot ─────────────────────────────────
            st.markdown("#### 🏦 MASI 20 — Indice Spot")
            if "Variation (%)" in m20_df.columns:
                def _style_var_pct(val):
                    if not isinstance(val, str) or val == "—": return ""
                    v = val.replace("%","").replace(",",".").strip()
                    try:
                        f = float(v)
                        return "color:#4CAF50;font-weight:700" if f > 0                                else "color:#ff4b4b;font-weight:700" if f < 0 else ""
                    except Exception:
                        return ""
                st.dataframe(
                    m20_df.style.map(_style_var_pct, subset=["Variation (%)"]),
                    hide_index=True, use_container_width=True
                )
            else:
                st.dataframe(m20_df, hide_index=True, use_container_width=True)

        else:
            st.info("Cliquez **Scraper** pour charger les données futures MASI20.")

        # ── Console script (collapsed) — kept for fallback ───────────
        with st.expander("🖥️ Script console de secours (si Selenium bloqué)", expanded=False):
            st.markdown("""
            1. Ouvrez `https://futures.casablanca-bourse.com/` dans Chrome
            2. **F12** → Console → Coller le script → Entrée
            3. Données copiées dans le presse-papier
            """)
            st.code(generate_futures_console_script(), language="javascript")
            pasted_fut = st.text_area("📋 Collez le JSON ici", height=80, key="paste_futures_json")
            if st.button("💾 Importer", key="save_futures_btn"):
                if pasted_fut:
                    try:
                        d = json.loads(pasted_fut.strip())
                        d["saved_at"] = datetime.now().isoformat()
                        _log_futures(d, manual=True)
                        st.session_state["last_futures"] = d
                        st.success("✅ Importé! Rechargez la section ci-dessus.")
                        st.rerun()
                    except json.JSONDecodeError:
                        st.error("❌ JSON invalide")

    # ════════════════════════════════════════════════════════════════
    # TAB 3 — MASI20 INDICE (depuis les données Futures)
    # ════════════════════════════════════════════════════════════════
    with tab3:
        st.subheader("📉 Indice MASI20 — Enregistrement journalier")
        st.markdown(
            "Les données MASI20 (**Valeur, Veille, Variation pts, Variation %, Date**) "
            "sont extraites directement du scrape **Futures BVC** — pas de scrape séparé nécessaire. "
            "Cliquez le bouton ci-dessous pour les écrire dans `MASI20.xlsx`."
        )

        masi20_path = DATA_DIR / "MASI20.xlsx"

        # Status of existing file
        if masi20_path.exists():
            try:
                mdf_status = pd.read_excel(masi20_path, dtype=str)
                mdf_status.columns = [c.strip() for c in mdf_status.columns]
                dc = next((c for c in mdf_status.columns
                           if "séance" in c.lower() or "seance" in c.lower()
                           or "date" in c.lower()), mdf_status.columns[0])
                st.success(
                    f"✅ `MASI20.xlsx` — **{len(mdf_status)} lignes** · "
                    f"Dernière: `{mdf_status[dc].iloc[0]}`"
                )
                with st.expander("👁️ Aperçu (5 premières lignes)"):
                    st.dataframe(mdf_status.head(5), hide_index=True,
                                 use_container_width=True)
            except Exception as e:
                st.warning(f"⚠️ Erreur lecture MASI20.xlsx: {e}")
        else:
            st.info("ℹ️ `MASI20.xlsx` n'existe pas encore — il sera créé.")

        # Load latest futures scrape and show MASI20 data
        latest_futures = None
        latest_ts      = "—"
        for fname in ["futures_selenium.json", "futures_manual.json"]:
            lf = LOG_DIR / fname
            if lf.exists():
                try:
                    entries = json.loads(lf.read_text())
                    if entries:
                        latest_futures = entries[-1]
                        latest_ts = latest_futures.get(
                            "scrape_ts", latest_futures.get("saved_at", "—"))
                        break
                except Exception:
                    pass

        if latest_futures:
            _, masi20_df_raw = _build_futures_tables(latest_futures)
            st.markdown(f"**Données depuis le dernier scrape Futures** · `{latest_ts}`")
            st.dataframe(masi20_df_raw, hide_index=True, use_container_width=True)

            # Parse fields from the futures MASI20 row
            def _parse_masi_val(s: str) -> float | None:
                try:
                    return float(str(s).replace(" ","").replace(",",".").replace("—",""))
                except Exception:
                    return None

            row0 = masi20_df_raw.iloc[0] if len(masi20_df_raw) > 0 else {}
            scraped_valeur   = _parse_masi_val(row0.get("Valeur",   "—"))
            scraped_veille   = _parse_masi_val(row0.get("Veille",   "—"))
            scraped_var_pts  = _parse_masi_val(row0.get("Variation (pts)", "—"))
            scraped_var_pct  = _parse_masi_val(row0.get("Variation (%)",   "—"))
            scraped_haut     = _parse_masi_val(row0.get("+ Haut jour", "—"))
            scraped_bas      = _parse_masi_val(row0.get("+ Bas jour",  "—"))
            scraped_date_str = str(row0.get("Date", "")).strip()

            # Parse date from scrape
            target_m20 = date.today()
            if scraped_date_str and scraped_date_str != "—":
                for fmt in ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"]:
                    try:
                        target_m20 = datetime.strptime(scraped_date_str, fmt).date()
                        break
                    except Exception:
                        pass

            col_m_a, col_m_b = st.columns([3, 1])
            with col_m_b:
                target_m20 = st.date_input(
                    "Date cible", value=target_m20, key="m20_tab3_date")

            col_m_btn = st.columns(1)[0]
            if st.button("💾 Enregistrer dans MASI20.xlsx",
                         type="primary", use_container_width=True, key="m20_save_futures"):
                if scraped_valeur:
                    m20_scrape = {
                        "valeur":     scraped_valeur,
                        "haut":       scraped_haut,
                        "bas":        scraped_bas,
                        "var_veille": scraped_var_pct,
                        "var_ytd":    None,
                        "method":     "futures_scrape",
                        "error":      None,
                    }
                    # Extend new_row with Veille and Variation fields
                    status = _append_masi20_extended(
                        m20_scrape, target_m20, DATA_DIR,
                        veille=scraped_veille, var_pts=scraped_var_pts
                    )
                    if status.startswith("✅"):
                        st.success(status)
                        st.cache_data.clear()
                    else:
                        st.error(status)
                else:
                    st.error("❌ Valeur MASI20 non disponible dans le dernier scrape Futures. "
                             "Lancez d'abord un scrape Futures (onglet 📊).")
        else:
            st.warning(
                "⚠️ Aucun scrape Futures disponible. "
                "Allez dans l'onglet **📊 Futures MASI20** et lancez un scrape d'abord."
            )

        # Manual fallback
        st.divider()
        with st.expander("✏️ Saisie manuelle (si scrape Futures indisponible)"):
            cm1, cm2, cm3, cm4, cm5 = st.columns(5)
            manual_val  = cm1.number_input("Valeur",   0.0, format="%.4f", key="m20m_val")
            manual_veil = cm2.number_input("Veille",   0.0, format="%.4f", key="m20m_veil")
            manual_vpts = cm3.number_input("Var. pts", value=0.0, format="%.4f", key="m20m_vpts")
            manual_vpct = cm4.number_input("Var. %",   value=0.0, format="%.4f", key="m20m_vpct")
            manual_date = cm5.date_input("Date", value=date.today(), key="m20m_date")
            if st.button("💾 Enregistrer (manuel)", key="m20_save_manual"):
                if manual_val > 0:
                    status = _append_masi20_extended(
                        {"valeur": manual_val, "haut": None, "bas": None,
                         "var_veille": manual_vpct, "var_ytd": None,
                         "method": "manual", "error": None},
                        manual_date, DATA_DIR,
                        veille=manual_veil, var_pts=manual_vpts
                    )
                    st.success(status) if status.startswith("✅") else st.error(status)
                else:
                    st.error("Valeur > 0 requise")


def _append_masi20_extended(scrape: dict, target_date: date,
                             data_dir: Path,
                             veille: float | None = None,
                             var_pts: float | None = None) -> str:
    """Thin wrapper — passes veille/var_pts into the unified append_masi20_to_excel."""
    scrape = dict(scrape)   # don't mutate caller's dict
    if veille is not None:
        scrape["_veille"]  = veille
    if var_pts is not None:
        scrape["_var_pts"] = var_pts
    # Inject into the keys append_masi20_to_excel reads
    if veille is not None:
        scrape.setdefault("veille",  veille)
    if var_pts is not None:
        scrape.setdefault("var_pts", var_pts)
    return append_masi20_to_excel(scrape, target_date, data_dir,
                                   veille=veille, var_pts=var_pts)


def _log_futures(data: dict, manual: bool = False):
    """Append futures data to JSON log file."""
    fname  = "futures_manual.json" if manual else "futures_selenium.json"
    log_f  = LOG_DIR / fname
    existing = []
    if log_f.exists():
        try: existing = json.loads(log_f.read_text())
        except: pass
    existing.append(data)
    log_f.write_text(json.dumps(existing[-500:], indent=2))


def _get_live_prices(tickers: list[str], sess: dict) -> dict[str, float]:
    """
    Return the best available price for each ticker:
      - If market is LIVE (09:30–15:30 weekday): read from live_data/<ticker>_live.json
      - Otherwise: read last row of data/<ticker>.xlsx (previous close)
    Falls back to XLSM_PRICES if nothing else available.
    """
    XLSM_PRICES: dict[str, float] = {
        "AKT": 1124.0, "ADI":  412.0, "ATW":  689.9, "BOA":  203.0,
        "BCP":  243.0, "CDM": 1013.0, "CFG":  206.2, "CMA": 1720.0,
        "CMG":  362.1, "CSR":  194.0, "ADH":   32.2, "IAM":   93.0,
        "JET": 2100.0, "LBV": 4097.0, "LHM": 1755.0, "MSA":  790.0,
        "RDS":  140.1, "SID": 1860.0, "TGC":  743.9, "TQM": 1850.0,
    }
    result: dict[str, float] = dict(XLSM_PRICES)

    if sess["is_live"]:
        # Try live_data/<ticker>_live.json — most recent snapshot
        for t in tickers:
            lf = LIVE_DATA_DIR / f"{t}_live.json"
            if lf.exists():
                try:
                    snaps = json.loads(lf.read_text())
                    if snaps:
                        px = snaps[-1].get("price")
                        if px and float(px) > 0:
                            result[t] = float(px)
                except Exception:
                    pass
    else:
        # Try data/<ticker>.xlsx last row
        for t in tickers:
            df = _read_ticker_file(t, DATA_DIR)
            if df is not None:
                close_col = next((c for c in df.columns
                                  if "dernier" in c.lower() or "cours ajust" in c.lower()
                                  or "close" in c.lower()), None)
                if close_col:
                    s = pd.to_numeric(df[close_col], errors="coerce").dropna()
                    if len(s) > 0:
                        result[t] = float(s.iloc[-1])

    return result


def _is_year(v) -> bool:
    """Return True if value looks like a calendar year (1990-2100)."""
    try:
        return 1990 <= float(v) <= 2100 and float(v) == int(float(v))
    except Exception:
        return False


def _get_live_masi20(sess: dict, prices_df) -> float | None:
    """
    Return best MASI20 spot value:
      1. session_state["masi20_live"]
      2. Latest futures JSON
      3. MASI20.xlsx last valid row
    Rejects year values (e.g. 2026) at every level.
    """
    def _valid(v) -> bool:
        try:
            f = float(v)
            return 1000 < f < 2000 and not _is_year(f)
        except Exception:
            return False

    # 1. Session state
    if _valid(st.session_state.get("masi20_live")):
        return float(st.session_state["masi20_live"])

    # 2. Futures JSON
    for fname in ["futures_selenium.json", "futures_manual.json"]:
        lf = LOG_DIR / fname
        if not lf.exists():
            continue
        try:
            entries = json.loads(lf.read_text())
            if not entries:
                continue
            _, masi_df = _build_futures_tables(entries[-1])
            if len(masi_df) > 0:
                raw = masi_df["Valeur"].iloc[0]
                if raw and raw != "—":
                    v = float(str(raw).replace(" ", "").replace(",", "."))
                    if _valid(v):
                        return v
        except Exception:
            pass

    # 3. Excel — skip any year values written by bad scrapes
    if prices_df is not None and "MASI20" in prices_df.columns:
        s = prices_df["MASI20"].dropna()
        s = s[s.apply(_valid)]
        if len(s) > 0:
            return float(s.iloc[-1])

    return None


def _get_market_futures_prices() -> dict[str, float]:
    """
    Read last scraped futures market prices from logs/futures_*.json.
    Returns dict mapping contract label (JUI26, SEP26, DEC26, MAR27) → last price.
    """
    # Map scraper instrument name fragments → pricer labels
    LABEL_MAP = {
        "JUI26": "JUI26", "JUN26": "JUI26",
        "SEP26": "SEP26",
        "DEC26": "DEC26",
        "MAR27": "MAR27",
    }
    result: dict[str, float] = {}

    for fname in ["futures_selenium.json", "futures_manual.json"]:
        lf = LOG_DIR / fname
        if not lf.exists():
            continue
        try:
            entries = json.loads(lf.read_text())
            if not entries:
                continue
            last = entries[-1]
            futures_df, _ = _build_futures_tables(last)
            for _, row in futures_df.iterrows():
                instr = str(row.get("Instr.", "")).upper()
                # Prefer "Dernier" (last traded), fall back to "Cours Réf."
                for price_col in ["Dernier", "Cours Réf."]:
                    raw = str(row.get(price_col, "—")).replace(" ", "").replace(",", ".")
                    if raw and raw != "—":
                        try:
                            px = float(raw)
                            if px > 0:
                                for kw, label in LABEL_MAP.items():
                                    if kw in instr and label not in result:
                                        result[label] = px
                                break
                        except Exception:
                            pass
        except Exception:
            pass
        if len(result) == 4:
            break

    # Also try "Real prices" sheet data if loaded in session
    real_prices = st.session_state.get("real_prices_df")
    if real_prices is not None and not real_prices.empty:
        for _, row in real_prices.iterrows():
            instr = str(row.get("Instr.", "")).upper()
            raw = str(row.get("Dernier", "")).replace(" ", "").replace(",", ".")
            try:
                px = float(raw)
                for kw, label in LABEL_MAP.items():
                    if kw in instr and label not in result:
                        result[label] = px
            except Exception:
                pass

    return result


# Contract display names and their keyword variants for matching
FUTURES_CONTRACTS = [
    ("MASI20 FUTURE JUI26",  ["JUI26","JUN26","JUI 26","JUN 26"]),
    ("MASI20 FUTURE SEP26",  ["SEP26","SEP 26"]),
    ("MASI20 FUTURE DEC26",  ["DEC26","DEC 26"]),
    ("MASI20 FUTURE MAR27",  ["MAR27","MAR 27"]),
]

# Columns for the futures contracts table (matching official website order)
FUTURES_COLS  = ["Instr.","Cours Réf.","Ouverture","Dernier","Volume",
                 "Var. %","+Haut","+Bas","Bid","Qté Bid","Ask","Qté Ask",
                 "Nb Trans.","Pos. Ouv."]

# Columns for the MASI20 spot table
MASI20_COLS   = ["Valeur","Veille","Variation (pts)","Variation (%)","+ Haut jour","+ Bas jour","Date"]

# Per-column keyword matchers for futures contract rows
FUTURES_FIELD_KEYS = {
    "Cours Réf.":  ["cours réf","cours ref","reference","réf","ref"],
    "Ouverture":   ["ouverture","open","ouv"],
    "Dernier":     ["dernier","last","last price"],
    "Volume":      ["volume"],
    "Var. %":      ["var%","var. %","variation %","var %"],
    "+Haut":       ["+haut","+ haut","haut du jour","plus haut","high"],
    "+Bas":        ["+bas","+ bas","bas du jour","plus bas","low"],
    "Bid":         ["bid"],
    "Qté Bid":     ["qté bid","qty bid","qte bid"],
    "Ask":         ["ask"],
    "Qté Ask":     ["qté ask","qty ask","qte ask"],
    "Nb Trans.":   ["nb trans","nb. trans","nombre de trans","transactions"],
    "Pos. Ouv.":   ["pos. ouv","pos ouv","positions ouv","pos. ouve"],
}

MASI20_FIELD_KEYS = {
    "Valeur":          ["valeur","value","masi 20","masi20"],
    "Veille":          ["veille","previous","prev"],
    "Variation (pts)": ["variation (points)","variation points","var (pts)","pts"],
    "Variation (%)":   ["variation (%)","var%","var. %"],
    "+ Haut jour":     ["haut jour","+ haut","plus haut","high"],
    "+ Bas jour":      ["bas jour","+ bas","plus bas","low"],
    "Date":            ["date"],
}


def _fuzzy_get(rows: dict, keys: list[str], exclude: list[str] = None) -> str:
    """Find a value in rows dict by partial key match (case-insensitive)."""
    for key in keys:
        for k, v in rows.items():
            if key.lower() in k.lower():
                if exclude and any(ex.lower() in k.lower() for ex in exclude):
                    continue
                return str(v).strip()
    return "—"


def _build_futures_tables(data: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Parse a futures JSON blob into two DataFrames:
      1. futures_df  : 4 rows × 14 cols  (one row per contract)
      2. masi20_df   : 1 row × 7 cols    (MASI20 spot)

    Handles data from both:
      - Structured tables list (data["tables"])
      - Flat rows dict (data["rows"])
    """
    rows   = data.get("rows", data.get("raw_rows", {}))
    tables = data.get("tables", [])
    cards  = data.get("cards", [])

    # ── Try structured tables first ──────────────────────────────────
    # The futures table has headers like "INSTR.", "COURS RÉF.", "OUVERTURE"…
    futures_rows_raw = []
    masi20_row_raw   = []

    for tbl in tables:
        headers = [h.lower() for h in tbl.get("headers", [])]
        tbl_rows = tbl.get("rows", [])
        # Detect futures table by header keywords
        is_futures_tbl = any("instr" in h or "cours" in h or "ouverture" in h
                             or "dernier" in h for h in headers)
        # Detect MASI20 spot table
        is_masi_tbl    = any("valeur" in h or "veille" in h for h in headers)

        if is_futures_tbl:
            for row in tbl_rows:
                txt = " ".join(str(c) for c in row).upper()
                if "MASI20" in txt or "FUTURE" in txt:
                    futures_rows_raw.append(row)
        if is_masi_tbl:
            for row in tbl_rows:
                if row:
                    masi20_row_raw.append(row)

    # ── Build futures contracts DataFrame ─────────────────────────────
    # Official column order from futures.casablanca-bourse.com (screenshot):
    # INSTR. | COURS RÉF. | OUVERTURE | DERNIER | VOLUME | VAR.% |
    # +HAUT  | +BAS       | BID       | QTÉ BID | ASK    | QTÉ ASK | NB TRANS. | POS.OUV.
    OFFICIAL_COL_ORDER = ["Cours Réf.","Ouverture","Dernier","Volume","Var. %",
                           "+Haut","+Bas","Bid","Qté Bid","Ask","Qté Ask","Nb Trans.","Pos. Ouv."]

    contracts_data = []

    for name, keywords in FUTURES_CONTRACTS:
        row_dict = {"Instr.": name}
        for col in OFFICIAL_COL_ORDER:
            row_dict[col] = "—"

        # ── Strategy 1: positional from structured tables[] ──────────
        raw_row    = None
        best_hdrs  = []
        for tbl in tables:
            hdrs = tbl.get("headers", [])
            if not hdrs:
                continue
            for r in tbl.get("rows", []):
                r_str = " ".join(str(c) for c in r).upper()
                if any(kw.upper() in r_str for kw in keywords):
                    raw_row   = r
                    best_hdrs = [h.strip().lower() for h in hdrs]
                    break
            if raw_row is not None:
                break

        if raw_row is not None and best_hdrs:
            # Map each output column to an index in raw_row via header matching
            for col, col_keys in FUTURES_FIELD_KEYS.items():
                for ck in col_keys:
                    idx = next((i for i, h in enumerate(best_hdrs) if ck.lower() in h), None)
                    if idx is not None and idx < len(raw_row):
                        val = str(raw_row[idx]).strip()
                        row_dict[col] = val if val else "—"
                        break
        elif raw_row is not None and not best_hdrs:
            # No headers — use known positional order from official site:
            # [0]=INSTR [1]=COURS RÉF [2]=OUVERTURE [3]=DERNIER [4]=VOLUME
            # [5]=VAR%  [6]=+HAUT     [7]=+BAS      [8]=BID     [9]=QTÉ BID
            # [10]=ASK  [11]=QTÉ ASK  [12]=NB TRANS [13]=POS OUV
            pos_map = {1:"Cours Réf.",2:"Ouverture",3:"Dernier",4:"Volume",
                       5:"Var. %",6:"+Haut",7:"+Bas",8:"Bid",9:"Qté Bid",
                       10:"Ask",11:"Qté Ask",12:"Nb Trans.",13:"Pos. Ouv."}
            for pos, col in pos_map.items():
                if pos < len(raw_row):
                    val = str(raw_row[pos]).strip()
                    row_dict[col] = val if val else "—"

        else:
            # ── Strategy 2: flat rows dict ───────────────────────────
            # Rows keyed like "MASI20 FUTURE JUI26" → value, or
            # compound key "MASI20 FUTURE JUI26 Dernier" → value
            for col, col_keys in FUTURES_FIELD_KEYS.items():
                for k, v in rows.items():
                    k_up = k.upper()
                    contract_match = any(kw.upper() in k_up for kw in keywords)
                    col_match      = any(ck.lower() in k.lower() for ck in col_keys)
                    if contract_match and col_match:
                        row_dict[col] = str(v).strip()
                        break
                # Still "—"? Try just the col key anywhere in rows without contract filter
                # (works when the page has one section per contract)

        contracts_data.append(row_dict)

    futures_df = pd.DataFrame(contracts_data, columns=FUTURES_COLS)

    # ── Build MASI20 spot DataFrame ────────────────────────────────────
    masi_dict = {}
    if masi20_row_raw:
        # Positional from structured table
        for tbl in tables:
            hdrs = tbl.get("headers", [])
            h_lower = [h.lower() for h in hdrs]
            if not any("valeur" in h or "veille" in h for h in h_lower):
                continue
            row = masi20_row_raw[0] if masi20_row_raw else []
            for col, col_keys in MASI20_FIELD_KEYS.items():
                for ck in col_keys:
                    idx = next((i for i,h in enumerate(h_lower) if ck in h), None)
                    if idx is not None and idx < len(row):
                        masi_dict[col] = str(row[idx]).strip() or "—"
                        break

    # Fallback from flat rows for MASI20 spot
    for col, col_keys in MASI20_FIELD_KEYS.items():
        if col not in masi_dict:
            masi_dict[col] = _fuzzy_get(rows, col_keys,
                                         exclude=["future","fut"]) or "—"

    # Try cards / ticker-tape text for MASI20 spot value & all fields
    if masi_dict.get("Valeur","—") == "—":
        for card in cards:
            # Card text format: "MASI 20\n1 356,02\nVar% -0,84\nVar31/12 -8,73%"
            lines = [l.strip() for l in card.replace("\n"," ").split() if l.strip()]
            card_joined = " ".join(lines)
            # Find the main index value (4-5 digits with decimal)
            nums = re.findall(r"\b(\d{1}\s?\d{3}[,\.]\d{2})\b", card_joined)
            if not nums:
                nums = re.findall(r"\b(\d{4,5}[,\.]\d{2})\b", card_joined)
            if nums:
                masi_dict["Valeur"] = nums[0].replace(" ","")
            # Extract variation
            var_m = re.search(r"(?:Var%|Var\s*%)\s*([+-]?\d[\d,\.]*)", card_joined, re.I)
            if var_m and masi_dict.get("Variation (%)","—") == "—":
                masi_dict["Variation (%)"] = var_m.group(1)
            if masi_dict.get("Valeur","—") != "—":
                break

    # If Veille still missing, try to compute from Valeur + variation points
    if masi_dict.get("Veille","—") == "—" and masi_dict.get("Valeur","—") != "—":
        try:
            val = float(masi_dict["Valeur"].replace(",",".").replace(" ",""))
            pts = masi_dict.get("Variation (pts)","—")
            if pts != "—":
                p = float(pts.replace(",",".").replace(" ",""))
                masi_dict["Veille"] = f"{val - p:,.2f}".replace(".",",")
        except Exception:
            pass

    masi20_df = pd.DataFrame([masi_dict], columns=MASI20_COLS)
    return futures_df, masi20_df


def _show_futures_history():
    """Render MASI20 futures data as two structured tables matching the official site."""
    st.divider()
    st.subheader("📊 MASI20 Futures — Données officielles")

    all_entries = []
    for fname in ["futures_selenium.json", "futures_manual.json"]:
        log_f = LOG_DIR / fname
        if log_f.exists():
            try:
                data = json.loads(log_f.read_text())
                all_entries.extend(data[-10:])
            except: pass

    if not all_entries:
        st.info("Aucun historique futures. Lancez un scrape ou collez des données JSON ci-dessus.")
        return

    all_entries.sort(
        key=lambda x: x.get("scrape_ts","") or x.get("saved_at",""), reverse=True)
    latest = all_entries[0]
    ts     = latest.get("scrape_ts") or latest.get("saved_at","?")
    st.caption(f"🕐 Dernière mise à jour : **{ts}**")

    futures_df, masi20_df = _build_futures_tables(latest)

    # ── Table 1: MASI20 FUTURES CONTRACTS ────────────────────────────
    st.markdown("#### 📈 Contrats MASI20 Futures")
    st.dataframe(
        futures_df.style.map(
            lambda v: "color: #ff4b4b" if isinstance(v, str) and v.startswith("-")
                 else ("color: #4CAF50" if isinstance(v, str) and v.startswith("+") else ""),
            subset=["Var. %"] if "Var. %" in futures_df.columns else []
        ),
        hide_index=True, use_container_width=True
    )

    st.divider()

    # ── Table 2: MASI20 SPOT ─────────────────────────────────────────
    st.markdown("#### 🏦 MASI 20 — Indice Spot")
    st.dataframe(masi20_df, hide_index=True, use_container_width=True)

    # ── Timeline ─────────────────────────────────────────────────────
    if len(all_entries) > 1:
        with st.expander(f"🕐 Historique ({len(all_entries)} entrées)"):
            hist_rows = []
            for e in all_entries[:30]:
                fdf, mdf = _build_futures_tables(e)
                ts_e = e.get("scrape_ts","") or e.get("saved_at","")
                hist_rows.append({
                    "Timestamp":        ts_e,
                    "MASI20":           mdf["Valeur"].iloc[0] if len(mdf) else "—",
                    "JUI26 Dernier":    fdf.loc[fdf["Instr."].str.contains("JUI",na=False),"Dernier"].values[0]
                                        if len(fdf) else "—",
                    "JUI26 Vol.":       fdf.loc[fdf["Instr."].str.contains("JUI",na=False),"Volume"].values[0]
                                        if len(fdf) else "—",
                    "Pos. Ouv. Total":  fdf["Pos. Ouv."].replace("—","0").astype(str).pipe(
                                        lambda s: sum(int(x.replace(" ","").replace(",",""))
                                                      for x in s if x.replace(" ","").replace(",","").isdigit())),
                })
            st.dataframe(pd.DataFrame(hist_rows), hide_index=True, use_container_width=True)


# ── PAGE: REBALANCING ─────────────────────────────────────────────────────────
def page_rebalance(prices, volumes):
    st.title("⚙️ Rééquilibrage Journalier — Lasso & Bayes WAL")

    if prices is None:
        st.error("❌ Aucune donnée chargée. Vérifiez le dossier `data/`.")
        return

    stock_loaded = [c for c in prices.columns if c != "MASI20"]
    has_masi20   = "MASI20" in prices.columns

    # Status
    c1, c2, c3 = st.columns(3)
    c1.metric("Tickers chargés", f"{len(stock_loaded)}")
    c2.metric("MASI20", "✅ Présent" if has_masi20 else "❌ Manquant")
    if prices is not None:
        rets = np.log(prices/prices.shift(1)).dropna()
        r_s  = rets[stock_loaded].dropna(how="all")
        common = r_s.index.intersection(rets["MASI20"].dropna().index) if has_masi20 else r_s.index
        c3.metric("Jours alignés", f"{len(common)}")

    if not has_masi20:
        st.warning("⚠️ `MASI20.xlsx` introuvable dans `data/`. Ajoutez-le pour activer l'optimisation.")
        return

    with st.expander("⚙️ Paramètres d'optimisation", expanded=True):
        row1 = st.columns(4)
        liq_frac = row1[0].slider("Fraction WAL", 0.0, 1.0, LIQ_TARGET_FRAC, 0.05,
                              help="0 = sans contrainte liquidité, 1 = max liquidité")
        n_assets = row1[1].number_input("N actifs cibles", 3, 20, N_ASSETS)
        liq_meas = row1[2].selectbox("Mesure liquidité", ["Amihud","AveVol","CVVol"])
        window   = row1[3].number_input("Fenêtre (jours)", 60, 756, 252)

        row2 = st.columns(2)
        vol_max_pct = row2[0].slider(
            "Volatilité max (% ann.)", 5, 50, int(VOL_MAX_DEFAULT*100), 1,
            help="Plafond de volatilité annualisée du portefeuille. "
                 "Si infaisable, la contrainte est automatiquement relâchée."
        )
        jump_frac = row2[1].slider(
            "Exclusion sauts BNS (%)", 0, 50, int(JUMP_WORST_FRAC*100), 5,
            help="Exclure les X% de stocks les plus 'sautants' selon le score BNS "
                 "(Barndorff-Nielsen & Shephard). 0 = pas d'exclusion."
        )
        vol_max_val  = vol_max_pct / 100.0
        jump_frac_val = jump_frac / 100.0

    run_btn = st.button("🔄 Lancer le rééquilibrage maintenant",
                        type="primary", use_container_width=True)

    if run_btn:
        status_box = st.empty()
        def _cb(msg): status_box.info(msg)
        with st.spinner("Optimisation en cours…"):
            result = run_rebalance(prices, volumes, liq_frac, int(n_assets), _cb,
                                   vol_max=vol_max_val,
                                   jump_worst_frac=jump_frac_val)
        status_box.empty()

        if "error" in result:
            st.error(f"❌ {result['error']}")
            return

        st.success(f"✅ Rééquilibrage terminé — {result['run_ts']} | {result['n_days']} jours")

        # Jump analysis summary
        jf = result.get("jump_analysis", {})
        if jf:
            excl = [t for t,v in jf.items() if v.get("excluded")]
            kept = [t for t,v in jf.items() if not v.get("excluded")]
            with st.expander(f"📉 Analyse des sauts BNS — {len(excl)} exclus / {len(kept)} retenus"):
                jdf = pd.DataFrame([
                    {"Ticker": t, "Score BNS": round(v["bns_score"],5),
                     "Rang": v["rank"], "Exclus": "❌" if v["excluded"] else "✅",
                     "N obs": v["n_obs"]}
                    for t,v in sorted(jf.items(), key=lambda x: x[1]["rank"])
                ])
                st.dataframe(jdf.style.map(
                    lambda x: "color:#ff4b4b" if x == "❌" else "color:#4CAF50",
                    subset=["Exclus"]
                ), hide_index=True, use_container_width=True)

        c1, c2 = st.columns(2)
        for col, key, label in [(c1,"lasso","Adaptive Lasso + WAL + Vol + Sauts"),
                                 (c2,"bayes","Bayesian MCMC + WAL + Vol + Sauts")]:
            with col:
                r = result[key]
                st.markdown(f"**{label}**")

                # Row 1: TE and Vol
                m1, m2 = st.columns(2)
                m1.metric("TE annualisé", f"{r['te_ann']:.3f}%")
                vol_val = r.get("vol_ann")
                m2.metric("Volatilité réalisée",
                          f"{vol_val:.3f}%" if vol_val is not None else "—")

                # Row 2: Vol constraint status and WAL
                m3, m4 = st.columns(2)
                vol_sat  = r.get("vol_satisfied")
                vol_act  = r.get("vol_constraint_active")
                if vol_sat is True:
                    vol_label = "✅ Respectée"
                elif vol_act is False:
                    vol_label = "⚠️ Relâchée"
                else:
                    vol_label = "❌ Dépassée"
                m3.metric("Contrainte Vol", vol_label)
                wal_v = r.get("wal")
                m4.metric("WAL atteint",
                          f"{wal_v:.4f}" if wal_v is not None else "—")

                # Summary caption
                min_vol = r.get("min_achievable_vol")
                vol_req = r.get("vol_max_requested")
                n_jump  = r.get("n_jumped_excluded", 0)
                st.caption(
                    f"Vol min faisable: **{min_vol:.3f}%**  |  "
                    f"Vol plafond: **{vol_req:.1f}%**  |  "
                    f"Sauts exclus: **{n_jump}**"
                    if min_vol is not None and vol_req is not None
                    else f"Sauts exclus: {n_jump}"
                )

                df_w = pd.DataFrame([
                    {"Ticker": t, "Poids (%)": round(v*100, 2)}
                    for t, v in sorted(r["weights"].items(), key=lambda x: -x[1])
                ])
                st.dataframe(df_w, hide_index=True, use_container_width=True)

        # Bar chart comparison
        all_tks = sorted(set(list(result["lasso"]["weights"]) + list(result["bayes"]["weights"])))
        fig = go.Figure()
        fig.add_bar(name="Lasso", x=all_tks,
                    y=[result["lasso"]["weights"].get(t,0)*100 for t in all_tks],
                    marker_color="#2196F3")
        fig.add_bar(name="Bayes", x=all_tks,
                    y=[result["bayes"]["weights"].get(t,0)*100 for t in all_tks],
                    marker_color="#FF5722")
        fig.update_layout(barmode="group", template="plotly_dark",
                          height=320, yaxis_title="Poids (%)", margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)

    # History
    st.divider()
    st.subheader("📜 Historique des rééquilibrages")
    files = sorted(RESULTS_DIR.glob("rebalance_*.json"), reverse=True)[:10]
    if files:
        rows_h = []
        for f in files:
            try:
                d = json.loads(f.read_text())
                rows_h.append({
                    "Date": d.get("run_date",""),
                    "Timestamp": d.get("run_ts",""),
                    "Lasso TE%": d["lasso"]["te_ann"],
                    "Bayes TE%": d["bayes"]["te_ann"],
                    "N stocks": len(d.get("stock_cols",[])),
                    "Jours": d.get("n_days",""),
                })
            except: pass
        st.dataframe(pd.DataFrame(rows_h), hide_index=True, use_container_width=True)
    else:
        st.info("Aucun historique. Lancez un premier rééquilibrage ci-dessus.")


# ── PAGE: HEDGE CALCULATOR ────────────────────────────────────────────────────
def page_hedge(prices, meta):
    st.title("🛡️ Calculateur de Couverture Futures MASI20")

    latest = load_latest()

    # ── Inputs ──────────────────────────────────────────────────────────────
    st.subheader("📥 Paramètres du portefeuille")
    r1c1, r1c2, r1c3 = st.columns(3)

    portfolio_val = r1c1.number_input(
        "Valeur du portefeuille futures (MAD)",
        min_value=100_000.0, max_value=1_000_000_000.0,
        value=10_000_000.0, step=100_000.0, format="%.0f")

    futures_px = r1c2.number_input(
        "Prix contrat MASI20 Futures",
        min_value=1000.0, max_value=50_000.0,
        value=15000.0, step=10.0)

    futures_lot = r1c3.number_input(
        "Multiplicateur (MAD/point)",
        min_value=10, max_value=10, value=10,
        disabled=True,
        help="Standard MASI20 Futures BVC : 10 MAD par point d'indice — fixe"
    )

    r2c1, r2c2 = st.columns(2)
    hedge_ratio = r2c1.slider("Ratio de couverture β", 0.0, 1.0, 1.0, 0.05)
    method      = r2c2.radio("Méthode de pondération",
                             ["Lasso + WAL","Bayes + WAL","Manuel"], horizontal=True)

    # Weight source
    if method == "Manuel":
        st.subheader("✏️ Poids manuels")
        manual_tickers = st.multiselect("Sélectionner les tickers", TICKERS,
                                         default=TICKERS[:5])
        custom_w = {}
        cols_m = st.columns(min(len(manual_tickers), 5))
        for i, t in enumerate(manual_tickers):
            with cols_m[i % 5]:
                w = st.number_input(f"{t}", 0.0, 100.0, 20.0, key=f"mw_{t}")
                custom_w[t] = w/100.0
        tot = sum(custom_w.values())
        weights = {t: w/tot for t,w in custom_w.items()} if tot > 0 else {}
    elif latest:
        weights = latest["lasso"]["weights"] if "Lasso" in method \
                  else latest["bayes"]["weights"]
    else:
        st.warning("⚠️ Aucun rééquilibrage effectué. Allez dans ⚙️ Rééquilibrage d'abord.")
        weights = {}

    # Current prices — sync with latest scrape (live or close)
    st.subheader("💰 Cours actuels")
    _sess_hedge = bvc_session_status()
    st.caption(
        f"{'🟢 Live' if _sess_hedge['is_live'] else '⚪ Clôture'} — "
        "auto-chargés depuis le dernier scrape. Modifiables."
    )

    # Priority: 1) live_data/<t>_live.json (most recent intraday snapshot)
    #           2) last row of data/<t>.xlsx (previous close)
    current_prices = {}
    for t in TICKERS:
        # Try live snapshot first
        lf = LIVE_DATA_DIR / f"{t}_live.json"
        if lf.exists():
            try:
                snaps = json.loads(lf.read_text())
                if snaps:
                    px = snaps[-1].get("price")
                    if px and float(px) > 0:
                        current_prices[t] = float(px)
                        continue
            except Exception:
                pass
        # Fall back to Excel close
        if prices is not None and t in prices.columns:
            s = prices[t].dropna()
            if len(s) > 0:
                current_prices[t] = float(s.iloc[-1])

    px_cols = st.columns(5)
    for i, t in enumerate(TICKERS):
        with px_cols[i % 5]:
            current_prices[t] = st.number_input(
                t, min_value=0.01,
                value=float(current_prices.get(t, 100.0)),
                format="%.2f", key=f"cpx_{t}", label_visibility="visible")

    # ── Calculate ───────────────────────────────────────────────────────────
    st.divider()
    if st.button("📊 Calculer la couverture", type="primary",
                 use_container_width=True, disabled=(not weights)):
        result = compute_hedge(portfolio_val, weights, current_prices,
                               futures_px, futures_lot, hedge_ratio)

        # KPIs
        k1,k2,k3,k4,k5 = st.columns(5)
        k1.metric("Portefeuille futures", f"{result['portfolio_value']:,.0f} MAD")
        k2.metric("Portefeuille couverture", f"{result['hedge_value']:,.0f} MAD")
        k3.metric("Gap", f"{result['gap_mad']:+,.0f} MAD",
                  f"{result['gap_pct']:+.3f}%",
                  delta_color="normal" if abs(result['gap_pct']) < 1 else "inverse")
        k4.metric("Frais BVC", f"{result['total_fees']:,.0f} MAD",
                  f"{result['total_fees']/portfolio_val*100:.3f}%")
        k5.metric("Contrats à shorter", f"{result['n_futures']:.2f}")

        gap_pct = abs(result["gap_pct"])
        if gap_pct <= 0.5:   st.success(f"✅ Couverture excellente : gap = {result['gap_pct']:+.3f}%")
        elif gap_pct <= 2.0: st.warning(f"⚠️ Gap modéré : {result['gap_pct']:+.3f}%")
        else:                st.error(f"❌ Gap important : {result['gap_pct']:+.3f}%")

        st.divider()

        # Table
        df = result["table"]
        if not df.empty:
            tk_to_sec = {t: s for s, tks in SECTORS.items() for t in tks}
            df["Secteur"] = df["Ticker"].map(tk_to_sec).fillna("Autre")
            st.dataframe(
                df.style.format({
                    "Poids (%)":     "{:.3f}",
                    "Cours (MAD)":   "{:,.2f}",
                    "Quantité":      "{:,.0f}",
                    "Montant (MAD)": "{:,.0f}",
                    "Frais BVC":     "{:,.0f}",
                }).background_gradient(subset=["Poids (%)"], cmap="Blues"),
                hide_index=True, use_container_width=True
            )

            csv = df.to_csv(index=False, encoding="utf-8-sig")
            st.download_button("⬇️ Exporter CSV", csv.encode("utf-8-sig"),
                               f"hedge_{date.today()}.csv", "text/csv")

        # Charts
        cc1, cc2 = st.columns(2)
        with cc1:
            fig_b = go.Figure(go.Bar(
                x=df["Ticker"], y=df["Montant (MAD)"],
                text=[f"{p:.1f}%" for p in df["Poids (%)"]],
                textposition="outside", marker_color="#2196F3"))
            fig_b.update_layout(template="plotly_dark", height=300,
                                 yaxis_title="MAD", margin=dict(t=10))
            st.plotly_chart(fig_b, use_container_width=True)
        with cc2:
            sec = df.groupby("Secteur")["Montant (MAD)"].sum().reset_index()
            fig_s = go.Figure(go.Pie(labels=sec["Secteur"],
                                     values=sec["Montant (MAD)"], hole=0.4))
            fig_s.update_layout(template="plotly_dark", height=300, margin=dict(t=10))
            st.plotly_chart(fig_s, use_container_width=True)

        # Fees detail
        with st.expander("💸 Détail frais BVC (0.33% one-way)"):
            hv = result["hedge_value"]
            st.markdown(f"""
| Composante | Taux | Montant |
|-----------|------|---------|
| Intermédiaire HT | 0.2000% | {hv*0.002:,.0f} MAD |
| SBVC HT          | 0.1000% | {hv*0.001:,.0f} MAD |
| TVA              | 0.0300% | {hv*0.0003:,.0f} MAD |
| **Total one-way**| **0.3300%** | **{result['total_fees']:,.0f} MAD** |
| Aller-retour     | 0.6600% | {hv*0.0066:,.0f} MAD |
""")



# ── PORTFOLIO TRACKING ────────────────────────────────────────────────────────
PORTFOLIOS_FILE = RESULTS_DIR / "tracked_portfolios.json"
_GH_PORTFOLIOS_PATH = "data/tracked_portfolios.json"

FEES = {
    "intermediation_ht": 0.002000,
    "sbvc_ht":           0.001000,
    "tva":               0.000300,
    "total_one_way":     0.003300,
}


def _gh_headers() -> dict | None:
    try:
        token = (st.secrets.get("GH_TOKEN")
                 or st.secrets.get("github", {}).get("token"))
        if token:
            return {"Authorization": f"token {token}",
                    "Accept": "application/vnd.github.v3+json"}
    except Exception:
        pass
    return None


def _gh_repo() -> str | None:
    try:
        return (st.secrets.get("GH_REPO")
                or st.secrets.get("github", {}).get("repo"))
    except Exception:
        return None


def _load_portfolios() -> list[dict]:
    """Load portfolios: GitHub → local file → session_state."""
    headers = _gh_headers()
    repo    = _gh_repo()

    # 1. GitHub API — survives all restarts
    if headers and repo:
        try:
            import base64
            url  = f"https://api.github.com/repos/{repo}/contents/{_GH_PORTFOLIOS_PATH}"
            resp = requests.get(url, headers=headers, timeout=10)
            if resp.status_code == 200:
                data = json.loads(
                    base64.b64decode(resp.json()["content"]).decode("utf-8"))
                if isinstance(data, list):
                    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
                    PORTFOLIOS_FILE.write_text(
                        json.dumps(data, indent=2, default=str))
                    st.session_state["_portfolios_cache"] = data
                    return data
        except Exception:
            pass

    # 2. Local file
    if PORTFOLIOS_FILE.exists():
        try:
            data = json.loads(PORTFOLIOS_FILE.read_text())
            if isinstance(data, list):
                st.session_state["_portfolios_cache"] = data
                return data
        except Exception:
            pass

    # 3. Session state
    return st.session_state.get("_portfolios_cache", [])


def _save_portfolios(portfolios: list[dict]) -> dict:
    """
    Save portfolios to all 3 layers. Returns a status dict so callers can show
    exactly what happened — never silently swallows errors.
    Status fields: session_state, local_file, github (each: True/False/error_msg)
    """
    payload = json.dumps(portfolios, indent=2, default=str)
    status  = {"session_state": False, "local_file": False, "github": False,
               "github_error": None, "local_error": None}

    # 1. Session state — always works
    try:
        st.session_state["_portfolios_cache"] = portfolios
        status["session_state"] = True
    except Exception as e:
        status["session_state"] = f"error: {e}"

    # 2. Local file
    try:
        RESULTS_DIR.mkdir(parents=True, exist_ok=True)
        PORTFOLIOS_FILE.write_text(payload)
        status["local_file"] = True
    except Exception as e:
        status["local_error"] = str(e)[:100]

    # 3. GitHub API
    headers = _gh_headers()
    repo    = _gh_repo()
    if not headers:
        status["github_error"] = "GH_TOKEN secret not configured"
        return status
    if not repo:
        status["github_error"] = "GH_REPO secret not configured"
        return status

    try:
        import base64
        url      = f"https://api.github.com/repos/{repo}/contents/{_GH_PORTFOLIOS_PATH}"
        get_resp = requests.get(url, headers=headers, timeout=10)

        if get_resp.status_code == 404:
            sha = None   # file doesn't exist yet — create it
        elif get_resp.status_code == 200:
            sha = get_resp.json().get("sha")
        elif get_resp.status_code == 401:
            status["github_error"] = "401 Unauthorized — GH_TOKEN is invalid or expired"
            return status
        elif get_resp.status_code == 403:
            status["github_error"] = (
                f"403 Forbidden — token lacks 'repo' scope, or "
                f"GH_REPO '{repo}' is wrong"
            )
            return status
        else:
            status["github_error"] = f"GET {get_resp.status_code}: {get_resp.text[:120]}"
            return status

        body: dict = {
            "message": f"portfolios {datetime.now().strftime('%Y-%m-%d %H:%M')}",
            "content": base64.b64encode(payload.encode()).decode(),
            "branch":  "main",
        }
        if sha:
            body["sha"] = sha

        put = requests.put(url, headers=headers, json=body, timeout=15)
        if put.status_code in (200, 201):
            status["github"] = True
        else:
            status["github_error"] = f"PUT {put.status_code}: {put.text[:200]}"
    except Exception as e:
        status["github_error"] = f"exception: {type(e).__name__}: {str(e)[:120]}"

    return status


def _compute_transaction_cost(amount_mad: float) -> dict:
    """Compute BVC fees for a given traded amount (one-way)."""
    return {
        "intermediation": amount_mad * FEES["intermediation_ht"],
        "sbvc":           amount_mad * FEES["sbvc_ht"],
        "tva":            amount_mad * FEES["tva"],
        "total":          amount_mad * FEES["total_one_way"],
    }


def _snapshot_portfolio_nav(portfolio: dict, current_prices: dict[str, float],
                             masi20_val: float | None) -> dict:
    """
    Compute current NAV and P&L of a portfolio snapshot.
    Returns dict with nav, pnl_mad, pnl_pct, masi20_val, beta_perf.
    """
    holdings = portfolio.get("holdings", {})
    nav   = sum(holdings.get(t, 0) * current_prices.get(t, 0) for t in holdings)
    cost  = portfolio.get("initial_nav", nav)
    pnl   = nav - cost
    pnl_pct = pnl / cost * 100 if cost > 0 else 0.0
    masi_start = portfolio.get("masi20_at_creation")
    masi_ret   = (masi20_val / masi_start - 1) * 100 \
                 if masi_start and masi_start > 0 and masi20_val else None
    return {
        "date":       datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        "nav":        round(nav, 2),
        "pnl_mad":    round(pnl, 2),
        "pnl_pct":    round(pnl_pct, 4),
        "masi20_val": round(masi20_val, 4) if masi20_val else None,
        "masi20_ret": round(masi_ret, 4) if masi_ret is not None else None,
    }


def page_portfolio_tracking(prices, meta):
    st.title("📊 Suivi de Portefeuilles — Backtesting & Tracking")

    # ── Real-time persistence diagnostic ──────────────────────────────────────
    headers = _gh_headers()
    repo    = _gh_repo()

    with st.expander("🔍 Diagnostic persistance GitHub (cliquez pour voir)",
                     expanded=not bool(headers and repo)):
        diag_col1, diag_col2 = st.columns(2)
        with diag_col1:
            st.markdown("**Secrets Streamlit**")
            st.write({
                "GH_TOKEN trouvé":      "✅" if headers else "❌ manquant",
                "GH_REPO trouvé":       "✅" if repo    else "❌ manquant",
                "Valeur GH_REPO":       repo or "—",
            })
        with diag_col2:
            st.markdown("**Test de connexion GitHub**")
            if headers and repo:
                if st.button("🧪 Tester la lecture/écriture", key="diag_test"):
                    test_status = _save_portfolios(
                        st.session_state.get("_portfolios_cache", [])
                    )
                    st.write(test_status)
                    if test_status.get("github") is True:
                        st.success(
                            "✅ Lecture & écriture GitHub OK. "
                            "Les portefeuilles survivront aux redémarrages."
                        )
                    else:
                        st.error(
                            f"❌ Échec GitHub : "
                            f"{test_status.get('github_error', 'inconnu')}"
                        )
            else:
                st.warning(
                    "Configurez GH_TOKEN et GH_REPO dans Streamlit Cloud → "
                    "Settings → Secrets, format TOML :\n\n"
                    "```toml\n"
                    "GH_TOKEN = \"ghp_xxx\"\n"
                    "GH_REPO = \"Bouain2/MASI20Hedgingfutures\"\n"
                    "```"
                )

    # ── Persistence banner ────────────────────────────────────────────────────
    has_gh = bool(headers and repo)
    if has_gh:
        st.success(
            "✅ **Persistance GitHub active** — vos portefeuilles sont sauvegardés "
            "dans le dépôt et survivent aux redémarrages."
        )
    else:
        st.error(
            "⚠️ **Secrets GitHub non configurés** — les portefeuilles seront perdus "
            "à chaque redémarrage. Configurez `GH_TOKEN` et `GH_REPO` dans "
            "Streamlit Cloud → Settings → Secrets."
        )
        with st.expander("💾 Sauvegarde / Restauration manuelle",
                         expanded=True):
            st.markdown(
                "En attendant la configuration des secrets, exportez vos "
                "portefeuilles avant chaque fermeture."
            )
            portfolios_tmp = st.session_state.get("_portfolios_cache", [])

            if portfolios_tmp:
                st.download_button(
                    "⬇️ Télécharger mes portefeuilles (JSON)",
                    data=json.dumps(portfolios_tmp, indent=2, default=str),
                    file_name=f"portfolios_{date.today()}.json",
                    mime="application/json",
                    use_container_width=True,
                    key="dl_portfolios",
                )
            else:
                st.info("Aucun portefeuille en session — rien à exporter.")

            # Import button
            uploaded = st.file_uploader(
                "⬆️ Restaurer depuis un fichier JSON",
                type="json",
                key="ul_portfolios",
            )
            if uploaded is not None:
                try:
                    restored = json.loads(uploaded.read())
                    if isinstance(restored, list):
                        st.session_state["_portfolios_cache"] = restored
                        # Also write to local file for this session
                        RESULTS_DIR.mkdir(parents=True, exist_ok=True)
                        PORTFOLIOS_FILE.write_text(
                            json.dumps(restored, indent=2, default=str))
                        st.success(
                            f"✅ {len(restored)} portefeuille(s) restauré(s). "
                            "Rechargez la page."
                        )
                        st.rerun()
                    else:
                        st.error("Format invalide — le fichier doit contenir une liste JSON.")
                except Exception as e:
                    st.error(f"Erreur de lecture: {e}")

    st.divider()

    # ── Fee reference (from fees_trades_equity.xlsx) ─────────────────────────
    with st.expander("💸 Barème de frais BVC (fees_trades_equity.xlsx)", expanded=False):
        st.markdown(f"""
| Composante | Taux HT |
|---|---|
| Com. Intermediation HT | {FEES['intermediation_ht']*100:.4f}% |
| Com. SBVC HT | {FEES['sbvc_ht']*100:.4f}% |
| TVA | {FEES['tva']*100:.4f}% |
| **Total one-way** | **{FEES['total_one_way']*100:.4f}%** |
| Aller-retour (round-trip) | {FEES['total_one_way']*2*100:.4f}% |
""")

    portfolios = _load_portfolios()
    latest     = load_latest()

    # Get best available current prices & MASI20
    sess = bvc_session_status()
    current_prices: dict[str, float] = {}
    for t in TICKERS:
        lf = LIVE_DATA_DIR / f"{t}_live.json"
        if lf.exists():
            try:
                snaps = json.loads(lf.read_text())
                if snaps:
                    px = snaps[-1].get("price")
                    if px and float(px) > 0:
                        current_prices[t] = float(px)
                        continue
            except Exception:
                pass
        if prices is not None and t in prices.columns:
            s = prices[t].dropna()
            if len(s) > 0:
                current_prices[t] = float(s.iloc[-1])

    masi20_now = _get_live_masi20(bvc_session_status(), prices)

    st.divider()

    # ════════════════════════════════════════════════════════════════════════
    # SECTION 1 — CREATE NEW PORTFOLIO
    # ════════════════════════════════════════════════════════════════════════
    st.subheader("➕ Créer un nouveau portefeuille")

    with st.form("new_portfolio_form"):
        fc1, fc2 = st.columns([2, 1])
        with fc1:
            pf_name = st.text_input("Nom du portefeuille",
                                     placeholder="ex: Lasso-Hedge-2026-05")
        with fc2:
            pf_budget = st.number_input(
                "Capital initial (MAD)", min_value=10_000.0,
                max_value=1_000_000_000.0, value=1_000_000.0,
                step=50_000.0, format="%.0f")

        fc3, fc4 = st.columns(2)
        with fc3:
            pf_method = st.selectbox(
                "Source des poids",
                ["Lasso + WAL", "Bayes + WAL", "Manuel"],
                help="Utilise les derniers poids calculés dans ⚙️ Rééquilibrage"
            )
        with fc4:
            pf_rebal = st.selectbox(
                "Rééquilibrage",
                ["Jamais", "Hebdomadaire", "Mensuel"],
                help="Fréquence de réajustement des poids (génère des frais)"
            )

        # Manual weights if needed
        if pf_method == "Manuel":
            st.markdown("**Poids manuels (doivent sommer à 100%)**")
            manual_tickers = st.multiselect(
                "Tickers", TICKERS, default=TICKERS[:5],
                key="pf_manual_tickers")
            w_cols = st.columns(min(len(manual_tickers) or 1, 5))
            manual_weights: dict[str, float] = {}
            for i, t in enumerate(manual_tickers):
                with w_cols[i % 5]:
                    w = st.number_input(f"{t} (%)", 0.0, 100.0, 20.0,
                                        key=f"pfw_{t}")
                    manual_weights[t] = w / 100.0
            tot_w = sum(manual_weights.values())
            if abs(tot_w - 1.0) > 0.01 and tot_w > 0:
                st.warning(f"Somme poids = {tot_w*100:.1f}% — sera normalisée à 100%")
        else:
            manual_weights = {}

        submitted = st.form_submit_button(
            "🚀 Créer et verrouiller le portefeuille",
            type="primary", use_container_width=True)

    if submitted:
        if not pf_name.strip():
            st.error("Donnez un nom au portefeuille.")
        elif any(p["name"] == pf_name.strip() for p in portfolios):
            st.error(f"Un portefeuille nommé '{pf_name}' existe déjà.")
        else:
            # Resolve weights
            if pf_method == "Manuel":
                tot_w = sum(manual_weights.values())
                weights = {t: w/tot_w for t, w in manual_weights.items()} \
                          if tot_w > 0 else {}
            elif latest:
                weights = latest["lasso"]["weights"] if "Lasso" in pf_method \
                          else latest["bayes"]["weights"]
            else:
                weights = {}

            if not weights:
                st.error("Aucun poids disponible. Lancez un rééquilibrage d'abord "
                         "ou choisissez 'Manuel'.")
            else:
                # Compute holdings (number of shares per ticker)
                holdings: dict[str, float] = {}
                alloc_rows = []
                total_fees = 0.0
                allocated  = 0.0

                for t, w in weights.items():
                    px = current_prices.get(t)
                    if px and px > 0:
                        amount  = pf_budget * w
                        qty     = amount / px
                        fees    = _compute_transaction_cost(amount)["total"]
                        holdings[t] = qty
                        total_fees += fees
                        allocated  += amount
                        alloc_rows.append({
                            "Ticker":        t,
                            "Société":       TICKER_NAMES.get(t, t),
                            "Poids (%)":     round(w * 100, 3),
                            "Cours (MAD)":   round(px, 2),
                            "Montant (MAD)": round(amount, 0),
                            "Quantité":      round(qty, 4),
                            "Frais (MAD)":   round(fees, 0),
                        })

                initial_nav = sum(holdings.get(t, 0) * current_prices.get(t, 0)
                                  for t in holdings)

                portfolio_obj = {
                    "name":              pf_name.strip(),
                    "created_at":        datetime.now().isoformat(),
                    "method":            pf_method,
                    "rebalance":         pf_rebal,
                    "initial_budget":    pf_budget,
                    "initial_nav":       round(initial_nav, 2),
                    "total_fees_entry":  round(total_fees, 2),
                    "masi20_at_creation": masi20_now,
                    "weights":           weights,
                    "holdings":          holdings,
                    "prices_at_creation": {t: current_prices.get(t) for t in holdings},
                    "snapshots": [{
                        "date":       datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
                        "nav":        round(initial_nav, 2),
                        "pnl_mad":    0.0,
                        "pnl_pct":    0.0,
                        "masi20_val": masi20_now,
                        "masi20_ret": 0.0,
                        "fees":       round(total_fees, 2),
                        "event":      "creation",
                    }],
                    "total_fees_all_time": round(total_fees, 2),
                    "rebalance_count":     0,
                }

                portfolios.append(portfolio_obj)
                _save_portfolios(portfolios)

                st.success(
                    f"✅ Portefeuille **{pf_name}** créé — "
                    f"NAV: **{initial_nav:,.0f} MAD** · "
                    f"Frais entrée: **{total_fees:,.0f} MAD** "
                    f"({total_fees/pf_budget*100:.3f}%)"
                )

                # Show allocation table with pre-formatted strings (avoids truncation)
                df_alloc_show = pd.DataFrame([{
                    "Ticker":        r["Ticker"],
                    "Société":       r["Société"],
                    "Poids (%)":     f"{r['Poids (%)']:.2f}%",
                    "Cours (MAD)":   f"{r['Cours (MAD)']:,.2f}",
                    "Montant (MAD)": f"{r['Montant (MAD)']:,.0f}",
                    "Quantité":      f"{r['Quantité']:.2f}",
                    "Frais (MAD)":   f"{r['Frais (MAD)']:,.0f}",
                } for r in alloc_rows])
                st.dataframe(df_alloc_show, hide_index=True, use_container_width=True)
                st.rerun()

    # ════════════════════════════════════════════════════════════════════════
    # SECTION 2 — ACTIVE PORTFOLIOS
    # ════════════════════════════════════════════════════════════════════════
    st.divider()
    st.subheader(f"📂 Portefeuilles actifs ({len(portfolios)})")

    if not portfolios:
        st.info("Aucun portefeuille créé. Utilisez le formulaire ci-dessus.")
        return

    for idx, pf in enumerate(portfolios):
        snap_now = _snapshot_portfolio_nav(pf, current_prices, masi20_now)
        pnl_color = "🟢" if snap_now["pnl_pct"] >= 0 else "🔴"
        masi_ret  = snap_now.get("masi20_ret")
        vs_masi   = (snap_now["pnl_pct"] - masi_ret) if masi_ret is not None else None

        # Compute portfolio beta vs MASI20
        pf_beta = None
        if prices is not None and "MASI20" in prices.columns:
            try:
                rets_all  = np.log(prices / prices.shift(1)).dropna()
                r_masi_pf = rets_all["MASI20"].dropna()
                holdings  = pf.get("holdings", {})
                tks_held  = [t for t in holdings if t in rets_all.columns and holdings[t] > 0]
                if tks_held and len(r_masi_pf) > 20:
                    total_val   = sum(holdings[t] * current_prices.get(t, 0) for t in tks_held)
                    w_held      = {t: holdings[t] * current_prices.get(t, 0) / total_val
                                   for t in tks_held if total_val > 0}
                    r_pf_series = rets_all[tks_held].dot(
                        pd.Series({t: w_held.get(t, 0) for t in tks_held}))
                    common_idx  = r_pf_series.index.intersection(r_masi_pf.index)
                    if len(common_idx) >= 20:
                        var_m   = float(r_masi_pf.loc[common_idx].var())
                        cov_pm  = float(r_pf_series.loc[common_idx].cov(r_masi_pf.loc[common_idx]))
                        pf_beta = round(cov_pm / var_m, 4) if var_m > 0 else None
            except Exception:
                pass

        with st.expander(
            f"{pnl_color} **{pf['name']}** "
            f"| NAV: {snap_now['nav']:,.0f} MAD "
            f"| P&L: {snap_now['pnl_pct']:+.2f}% "
            f"| vs MASI20: {f'{vs_masi:+.2f}%' if vs_masi is not None else '—'} "
            f"| {pf['method']} | {pf['rebalance']}",
            expanded=(idx == 0)
        ):
            # ── KPI strip — 2 rows of 4 so values never truncate ─────────
            r1c1, r1c2, r1c3, r1c4 = st.columns(4)
            r1c1.metric("NAV actuelle (MAD)",
                        f"{snap_now['nav']:,.0f}",
                        f"{snap_now['pnl_pct']:+.2f}%")
            r1c2.metric("P&L (MAD)",
                        f"{snap_now['pnl_mad']:+,.0f}")
            r1c3.metric("MASI20 actuel",
                        f"{masi20_now:,.2f}" if masi20_now else "—",
                        f"{masi_ret:+.2f}%" if masi_ret is not None else None)
            r1c4.metric("Alpha vs MASI20",
                        f"{vs_masi:+.2f}%" if vs_masi is not None else "—")

            r2c1, r2c2, r2c3, r2c4 = st.columns(4)
            r2c1.metric("Bêta (β / MASI20)",
                        f"{pf_beta:.4f}" if pf_beta is not None else "—")
            r2c2.metric("Frais cumulés (MAD)",
                        f"{pf.get('total_fees_all_time', 0):,.0f}")
            r2c3.metric("Rééquilibrages",
                        str(pf.get("rebalance_count", 0)))
            r2c4.metric("Capital initial (MAD)",
                        f"{pf.get('initial_budget', 0):,.0f}")

            # ── Tabs inside each portfolio ────────────────────────────────
            pt1, pt2, pt3, pt4 = st.tabs([
                "📋 Snapshots", "📊 Positions", "🔄 Rééquilibrer", "🗑️ Supprimer"
            ])

            # ── TAB: Snapshots history (no chart) ─────────────────────────
            with pt1:
                snaps = pf.get("snapshots", [])

                # Snapshot button first so it's always visible
                if st.button("📸 Prendre un snapshot maintenant",
                             key=f"snap_{idx}", type="primary"):
                    snap = _snapshot_portfolio_nav(pf, current_prices, masi20_now)
                    snap["fees"]  = 0.0
                    snap["event"] = "snapshot"
                    # Always store as full ISO datetime string — no mixing of formats
                    snap["date"]  = datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
                    pf["snapshots"].append(snap)
                    _save_portfolios(portfolios)
                    masi_str = f"{snap['masi20_ret']:+.2f}%" \
                               if snap.get("masi20_ret") is not None else "—"
                    st.success(
                        f"✅ Snapshot #{len(pf['snapshots'])}: "
                        f"NAV={snap['nav']:,.0f} MAD · "
                        f"P&L={snap['pnl_pct']:+.2f}% · "
                        f"vs MASI20={masi_str}"
                    )
                    st.rerun()

                st.divider()

                if not snaps:
                    st.info("Aucun snapshot encore. Cliquez le bouton ci-dessus.")
                else:
                    def _parse_snap_date(raw) -> str:
                        """
                        Robustly parse any date/datetime string stored in snapshots.
                        Handles: '2026-05-12', '2026-05-12T14:30:00',
                                 '12/05/2026', '12/05/2026 14:30', None.
                        Returns formatted string dd/mm/YYYY HH:MM or dd/mm/YYYY.
                        """
                        if raw is None or str(raw).strip() in ("None","nan",""):
                            return "—"
                        raw = str(raw).strip()
                        # Try pandas — handles most ISO and French formats
                        try:
                            ts = pd.to_datetime(raw, dayfirst=True, errors="raise")
                            if pd.isna(ts):
                                return "—"
                            if "T" in raw or " " in raw.split("/")[-1]:
                                return ts.strftime("%d/%m/%Y %H:%M")
                            return ts.strftime("%d/%m/%Y")
                        except Exception:
                            return raw[:16]  # return raw truncated as last resort

                    snap_rows = []
                    for s in snaps:
                        snap_rows.append({
                            "Date":          _parse_snap_date(s.get("date")),
                            "NAV (MAD)":     f"{s['nav']:,.0f}" if s.get("nav") is not None else "—",
                            "P&L (MAD)":     f"{s.get('pnl_mad', 0):+,.0f}",
                            "P&L (%)":       f"{s.get('pnl_pct', 0):+.3f}%",
                            "MASI20":        f"{s['masi20_val']:,.4f}" if s.get("masi20_val") else "—",
                            "vs MASI20 (%)": f"{s['masi20_ret']:+.3f}%" if s.get("masi20_ret") is not None else "—",
                            "Frais (MAD)":   f"{s.get('fees', 0):,.0f}",
                            "Évènement":     s.get("event", "—"),
                        })

                    st.dataframe(
                        pd.DataFrame(snap_rows),
                        hide_index=True,
                        use_container_width=True,
                    )


            # ── TAB: Current positions ────────────────────────────────────
            with pt2:
                holdings = pf.get("holdings", {})
                pos_rows = []
                for t, qty in holdings.items():
                    px_now   = current_prices.get(t, 0)
                    px_orig  = pf.get("prices_at_creation", {}).get(t, px_now) or px_now
                    val_now  = qty * px_now
                    val_orig = qty * px_orig
                    pnl_t    = val_now - val_orig
                    pos_rows.append({
                        "Ticker":        t,
                        "Société":       TICKER_NAMES.get(t, t),
                        "Quantité":      round(qty, 4),
                        "Px création":   round(px_orig, 2),
                        "Px actuel":     round(px_now, 2),
                        "Val. actuelle": round(val_now, 0),
                        "P&L (MAD)":     round(pnl_t, 0),
                        "P&L (%)":       round((px_now/px_orig-1)*100, 2) if px_orig > 0 else 0,
                        "Poids actuel":  0.0,
                    })
                total_nav = sum(r["Val. actuelle"] for r in pos_rows)
                for r in pos_rows:
                    r["Poids actuel"] = round(r["Val. actuelle"] / total_nav * 100, 2) \
                                        if total_nav > 0 else 0

                df_pos = pd.DataFrame(pos_rows)
                if not df_pos.empty:
                    df_disp = df_pos.copy()
                    for _c, _fmt in [("Quantité","{:.4f}"), ("Px création","{:,.2f}"),
                                     ("Px actuel","{:,.2f}"), ("Val. actuelle","{:,.0f}"),
                                     ("P&L (MAD)","{:+,.0f}"), ("P&L (%)","{:+.2f}%"),
                                     ("Poids actuel","{:.2f}%")]:
                        if _c in df_pos.columns and df_pos[_c].dtype != object:
                            df_disp[_c] = pd.to_numeric(df_pos[_c], errors="coerce").apply(
                                lambda v, f=_fmt: f.format(v) if pd.notna(v) else "—")
                    st.dataframe(df_disp, hide_index=True, use_container_width=True)

                    fig_pie = go.Figure(go.Pie(
                        labels=df_pos["Ticker"],
                        values=df_pos["Val. actuelle"],
                        hole=0.4,
                        texttemplate="%{label}<br>%{percent:.1%}"
                    ))
                    fig_pie.update_layout(
                        template="plotly_dark", height=300,
                        margin=dict(t=5, b=5),
                        showlegend=False
                    )
                    st.plotly_chart(fig_pie, use_container_width=True)

                    csv = df_pos.to_csv(index=False, encoding="utf-8-sig")
                    st.download_button(
                        "⬇️ Exporter positions CSV",
                        csv.encode("utf-8-sig"),
                        f"positions_{pf['name']}_{date.today()}.csv",
                        "text/csv",
                        key=f"dl_pos_{idx}"
                    )

            # ── TAB: Rebalance ────────────────────────────────────────────
            with pt3:
                st.markdown("**Rééquilibrage — nouveau calcul de poids et ajustement**")
                st.caption(
                    "Le rééquilibrage vend/achète des actions pour revenir aux poids cibles. "
                    "Des frais BVC s'appliquent sur chaque transaction."
                )

                rebal_method = st.selectbox(
                    "Nouveaux poids depuis",
                    ["Lasso + WAL", "Bayes + WAL", "Garder poids actuels"],
                    key=f"rebal_method_{idx}"
                )

                if st.button(f"🔄 Calculer le rééquilibrage",
                              key=f"rebal_calc_{idx}"):
                    # New target weights
                    if rebal_method == "Garder poids actuels":
                        new_weights = pf["weights"]
                    elif latest:
                        new_weights = latest["lasso"]["weights"] if "Lasso" in rebal_method \
                                      else latest["bayes"]["weights"]
                    else:
                        st.warning("Aucun rééquilibrage Lasso/Bayes disponible.")
                        new_weights = pf["weights"]

                    nav_now = snap_now["nav"]
                    rebal_rows = []
                    total_rebal_fees = 0.0

                    for t in set(list(pf["holdings"].keys()) + list(new_weights.keys())):
                        px       = current_prices.get(t, 0)
                        qty_curr = pf["holdings"].get(t, 0)
                        w_new    = new_weights.get(t, 0)
                        qty_new  = (nav_now * w_new / px) if px > 0 else 0
                        qty_diff = qty_new - qty_curr
                        val_diff = abs(qty_diff * px)
                        fees     = _compute_transaction_cost(val_diff)["total"] \
                                   if val_diff > 0 else 0
                        total_rebal_fees += fees
                        if abs(qty_diff) > 0.001:
                            rebal_rows.append({
                                "Ticker":        t,
                                "Quantité curr": round(qty_curr, 4),
                                "Quantité cible":round(qty_new, 4),
                                "Δ Qté":         round(qty_diff, 4),
                                "Prix (MAD)":    round(px, 2),
                                "Δ Montant":     round(qty_diff * px, 0),
                                "Frais (MAD)":   round(fees, 0),
                                "Action":        "🟢 Acheter" if qty_diff > 0 else "🔴 Vendre",
                            })
                    if rebal_rows:
                        df_rebal = pd.DataFrame(rebal_rows)
                        df_rb = df_rebal.copy()
                        for _c, _fmt in [
                            ("Δ Qté",         "{:+.4f}"),
                            ("Quantité curr",  "{:.4f}"),
                            ("Quantité cible", "{:.4f}"),
                            ("Prix (MAD)",     "{:,.2f}"),
                            ("Δ Montant",      "{:+,.0f}"),
                            ("Frais (MAD)",    "{:,.0f}"),
                        ]:
                            if _c in df_rb.columns and df_rb[_c].dtype != object:
                                df_rb[_c] = pd.to_numeric(df_rb[_c], errors="coerce").apply(
                                    lambda v, f=_fmt: f.format(v) if pd.notna(v) else "—")
                        st.dataframe(df_rb, hide_index=True, use_container_width=True)

                        k_fee1, k_fee2, k_fee3 = st.columns(3)
                        k_fee1.metric("Frais rééquilibrage",
                                       f"{total_rebal_fees:,.0f} MAD",
                                       f"{total_rebal_fees/nav_now*100:.3f}% du NAV")
                        k_fee2.metric("Round-trip (A/R)",
                                       f"{total_rebal_fees*2:,.0f} MAD")
                        k_fee3.metric("Frais cumulés (total)",
                                       f"{pf.get('total_fees_all_time',0)+total_rebal_fees:,.0f} MAD")

                        if st.button("✅ Confirmer le rééquilibrage",
                                      key=f"rebal_confirm_{idx}", type="primary"):
                            # Update holdings
                            new_holdings = {}
                            for t, w_new in new_weights.items():
                                px = current_prices.get(t, 0)
                                if px > 0:
                                    new_holdings[t] = nav_now * w_new / px
                            pf["holdings"]  = new_holdings
                            pf["weights"]   = new_weights
                            pf["method"]    = rebal_method
                            pf["rebalance_count"] = pf.get("rebalance_count", 0) + 1
                            pf["total_fees_all_time"] = round(
                                pf.get("total_fees_all_time", 0) + total_rebal_fees, 2)
                            snap_rebal = _snapshot_portfolio_nav(
                                pf, current_prices, masi20_now)
                            snap_rebal["fees"]  = round(total_rebal_fees, 2)
                            snap_rebal["event"] = f"rebalance→{rebal_method[:5]}"
                            pf["snapshots"].append(snap_rebal)
                            pf["prices_at_creation"] = {t: current_prices.get(t)
                                                         for t in new_holdings}
                            pf["initial_nav"] = snap_rebal["nav"]
                            _save_portfolios(portfolios)
                            st.success(
                                f"✅ Rééquilibrage confirmé · Frais: {total_rebal_fees:,.0f} MAD"
                            )
                            st.rerun()
                    else:
                        st.info("Aucune transaction nécessaire — poids déjà optimaux.")

            # ── TAB: Delete ───────────────────────────────────────────────
            with pt4:
                st.warning(
                    f"⚠️ Supprimer **{pf['name']}** ? Cette action est irréversible."
                )
                confirm_name = st.text_input(
                    "Tapez le nom exact pour confirmer",
                    key=f"del_confirm_{idx}"
                )
                if st.button("🗑️ Supprimer définitivement",
                              key=f"del_btn_{idx}", type="secondary"):
                    if confirm_name == pf["name"]:
                        portfolios.pop(idx)
                        _save_portfolios(portfolios)
                        st.success(f"✅ Portefeuille '{pf['name']}' supprimé.")
                        st.rerun()
                    else:
                        st.error("Le nom ne correspond pas — suppression annulée.")

    # ════════════════════════════════════════════════════════════════════════
    # SECTION 3 — COMPARISON TABLE (all portfolios vs MASI20)
    # ════════════════════════════════════════════════════════════════════════
    if len(portfolios) >= 2:
        st.divider()
        st.subheader("🏆 Comparaison de tous les portefeuilles")

        comp_rows = []
        for pf in portfolios:
            snap   = _snapshot_portfolio_nav(pf, current_prices, masi20_now)
            masi_r = snap.get("masi20_ret")
            comp_rows.append({
                "Portefeuille":   pf["name"],
                "Méthode":        pf["method"],
                "Rééquilibrage":  pf["rebalance"],
                "NAV (MAD)":      f"{snap['nav']:,.0f}",
                "P&L (%)": f"{snap['pnl_pct']:+.3f}%",
                "MASI20 (%)": f"{masi_r:+.3f}%" if masi_r is not None else "—",
                "Alpha (%)": f"{snap['pnl_pct'] - masi_r:+.3f}%" if masi_r is not None else "—",
                "Frais cumulés": f"{pf.get('total_fees_all_time', 0):,.0f}",
                "Rééquilibrages": pf.get("rebalance_count", 0),
                "Créé le": pf["created_at"][:10],
            })

        df_comp    = pd.DataFrame(comp_rows)
        best_alpha = None
        try:
            _alphas = [float(str(r["Alpha (%)"]).replace("%","").replace("+",""))
                       for r in comp_rows if r["Alpha (%)"] != "—"]
            if _alphas:
                best_alpha = max(_alphas)
        except Exception:
            pass

        st.dataframe(df_comp, hide_index=True, use_container_width=True)

        if best_alpha is not None:
            best_pf = next(r["Portefeuille"] for r in comp_rows
                           if str(r["Alpha (%)"]).replace("+","").replace("%","") == str(best_alpha) 
                           or r["Alpha (%)"] == f"{best_alpha:+.3f}%")
            sign = "🟢" if best_alpha >= 0 else "🔴"
            st.markdown(f"{sign} Meilleur alpha : **{best_pf}** avec **{best_alpha:+.3f}%** vs MASI20")

            st.markdown(
                f"{sign} Meilleur alpha : **{best_pf}** avec "
                f"**{best_alpha:+.3f}%** vs MASI20"
            )


# ── PAGE: LIQUIDITY ───────────────────────────────────────────────────────────
def page_liquidity():
    st.title("💧 Analyse de Liquidité WAL")
    latest = load_latest()
    if not latest or not latest.get("liquidity"):
        st.info("Lancez un rééquilibrage pour générer les scores de liquidité.")
        return

    liq = pd.DataFrame(latest["liquidity"])
    if liq.empty:
        st.warning("Scores de liquidité vides — volumes absents des fichiers Excel?")
        return

    fig = make_subplots(rows=1, cols=3, subplot_titles=["AveVol","Amihud","CVVol"])
    clr = {"AveVol":"#2196F3","Amihud":"#4CAF50","CVVol":"#FF9800"}
    for i, col in enumerate(["AveVol","Amihud","CVVol"]):
        if col in liq.columns:
            s = liq[col].sort_values(ascending=False)
            fig.add_bar(x=s.index,
                        y=s.values,
                        marker_color=[clr[col] if v>=LIQ_PREFILTER else "#555" for v in s],
                        row=1, col=i+1)
            fig.add_hline(y=LIQ_PREFILTER, line_dash="dot",
                          line_color=GOLD, row=1, col=i+1)
    fig.update_layout(template="plotly_dark", height=360,
                      showlegend=False, margin=dict(t=40,b=10))
    st.plotly_chart(fig, use_container_width=True)

    display = liq.copy().reset_index().rename(columns={"index":"Ticker"})
    display["Société"] = display["Ticker"].map(TICKER_NAMES)
    st.dataframe(
        display.style.format({c:"{:.5f}" for c in ["AveVol","Amihud","CVVol"]
                               if c in display.columns})
        .background_gradient(subset=[c for c in ["AveVol","Amihud","CVVol"]
                                      if c in display.columns], cmap="RdYlGn"),
        hide_index=True, use_container_width=True)

    with st.expander("📖 Méthodologie WAL"):
        st.markdown("""
**Mesures (normalisées [0,1]) :**

| Mesure | Formule | Interprétation |
|--------|---------|----------------|
| AveVol | E[Vol_MAD] | Volume moyen journalier |
| Amihud | 1 / E[|r| / Vol] | Inverse de l'illiquidité |
| CVVol  | E[Vol] / σ[Vol] | Stabilité du volume |

**Contrainte WAL (eq.13):** `Σᵢ xᵢ · lᵢ ≥ L_cible`

**Résultat contre-intuitif:** Contrainte plus stricte → *moins* d'actifs sélectionnés.
""")


# ─────────────────────────────────────────────────────────────────────────────
#  ══ MAIN  ════════════════════════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
#  ══ MASI20 FUTURES PRICER  ══════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

# ── Contract definitions (exact BVC active contracts from screenshot) ────────
# futures.casablanca-bourse.com shows: JUI26, SEP26, DEC26, MAR27
FUTURES_EXPIRIES = {
    "JUI26": date(2026,  6, 18),
    "SEP26": date(2026,  9, 18),
    "DEC26": date(2026, 12, 18),
    "MAR27": date(2027,  3, 19),
}

# BKAM reference rates log path
BKAM_LOG = LOG_DIR / "bkam_rates.json"

# ── Dividend schedule (MAD per share, detach date) — update annually ─────────
DIVIDEND_SCHEDULE = {
    # ticker: (div_per_share_MAD, ex_date)
    # Source: masi20_futures_pricer_v10.xlsm — Pricer sheet, cols F & H
    "AKT": (14.00,   date(2026,  7, 24)),
    "ADI": ( 4.00,   date(2026,  7, 10)),
    "ATW": (22.00,   date(2026,  5, 27)),
    "BOA": ( 5.00,   date(2026,  7, 10)),
    "BCP": (10.50,   date(2026,  7, 15)),
    "CDM": (48.00,   date(2026,  7,  1)),
    "CFG": ( 4.00,   date(2026,  6, 13)),
    "CMA": (65.00,   date(2026,  7, 18)),
    "CMG": ( 6.50,   date(2026,  9, 16)),
    "CSR": (10.00,   date(2026,  7, 21)),
    "ADH": ( 0.00,   date(2026,  9, 19)),
    "IAM": ( 4.00,   date(2026,  9,  1)),
    "JET": (20.00,   date(2026,  7, 18)),
    "LBV": (121.63,  date(2026,  7, 21)),
    "LHM": (96.00,   date(2026,  6, 13)),
    "MSA": (11.00,   date(2026,  7, 17)),
    "RDS": ( 0.00,   date(2026,  9, 19)),
    "SID": (52.00,   date(2026,  7, 21)),
    "TGC": (15.00,   date(2026,  8,  4)),
    "TQM": (38.00,   date(2026,  9, 16)),
}

# MASI20 float weights  (Poids G — col M of Pricer sheet)
# Source: masi20_futures_pricer_v10.xlsm
MASI20_WEIGHTS = {
    "AKT": 0.042925, "ADI": 0.019627, "ATW": 0.240194, "BOA": 0.060304,
    "BCP": 0.039975, "CDM": 0.014865, "CFG": 0.033098, "CMA": 0.046879,
    "CMG": 0.016604, "CSR": 0.029664, "ADH": 0.024472, "IAM": 0.088202,
    "JET": 0.013727, "LBV": 0.028781, "LHM": 0.077638, "MSA": 0.109470,
    "RDS": 0.008913, "SID": 0.013695, "TGC": 0.055656, "TQM": 0.035310,
}

# MASI20 float shares Nᵢ — exact values from col E of Pricer sheet
# Source: masi20_futures_pricer_v10.xlsm  (Actions flottant)
MASI20_FLOAT_SHARES = {
    "AKT":   7_079_603.5,
    "ADI":   8_831_435.2,
    "ATW":  64_542_251.7,
    "BOA":  55_070_470.25,
    "BCP":  30_496_870.95,
    "CDM":   2_720_303.5,
    "CFG":  29_756_766.0,
    "CMA":   5_052_601.4,
    "CMG":   8_500_450.0,
    "CSR":  28_346_142.9,
    "ADH": 140_892_938.9,
    "IAM": 175_819_068.0,
    "JET":   1_211_808.8,
    "LBV":   1_302_280.65,
    "LHM":   8_200_934.0,
    "MSA":  25_688_460.0,
    "RDS":  11_793_982.5,
    "SID":   1_365_000.0,
    "TGC":  13_869_732.8,
    "TQM":   3_538_281.3,
}


# ─────────────────────────────────────────────────────────────────────────────
#  BKAM RATES SCRAPER
# ─────────────────────────────────────────────────────────────────────────────

def scrape_bkam_rates_selenium() -> dict:
    """
    Scrape BKAM reference rates from:
    https://www.bkam.ma/Marches/Principaux-indicateurs/Marche-obligataire/
    Marche-des-bons-de-tresor/Marche-secondaire/Taux-de-reference-des-bons-du-tresor

    Returns dict with:
      rates: list of {maturity_days, maturity_years, rate_pct, label, date_echeance}
      scrape_ts, date, error
    """
    result = {"scrape_ts": datetime.now().isoformat(), "date": date.today().isoformat(),
              "rates": [], "error": None, "method": None}
    try:
        from selenium import webdriver
        # Options replaced by _get_chrome_opts()
        # Service replaced by _get_chrome_service()
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        # ChromeDriverManager replaced by _get_chrome_service()
        from bs4 import BeautifulSoup

        opts   = _get_chrome_opts(headless=True)
        service = _get_chrome_service()
        driver  = webdriver.Chrome(service=service, options=opts)
        driver.execute_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

        url = ("https://www.bkam.ma/Marches/Principaux-indicateurs/Marche-obligataire/"
               "Marche-des-bons-de-tresor/Marche-secondaire/"
               "Taux-de-reference-des-bons-du-tresor")
        driver.get(url)

        try:
            WebDriverWait(driver, 25).until(
                EC.presence_of_element_located(
                    (By.XPATH, "//*[contains(text(),'%') or contains(text(),'Taux')]"))
            )
            time.sleep(3)
        except Exception:
            time.sleep(8)

        html   = driver.page_source
        driver.quit()
        result["method"] = "selenium"

        soup  = BeautifulSoup(html, "html.parser")
        today = date.today()
        rates = []

        for tbl in soup.find_all("table"):
            rows = tbl.find_all("tr")
            if len(rows) < 3:
                continue

            # Parse header row to find which column index holds the rate
            hdr_cells = rows[0].find_all(["th", "td"])
            hdrs = [th.get_text(strip=True).lower() for th in hdr_cells]

            # Must have a date column and a rate/taux column
            has_date = any("ch" in h or "date" in h or "maturit" in h for h in hdrs)
            has_rate = any("taux" in h or "rate" in h or "%" in h for h in hdrs)
            if not (has_date or has_rate):
                continue

            # Find the rate column index — prefer columns whose header contains
            # "taux", "rate", "%" — take the LAST numeric-looking header column
            # (BKAM layout: Échéance | Taux moyen pondéré)
            rate_col_idx = None
            for i, h in enumerate(hdrs):
                if "taux" in h or "%" in h or "moyen" in h or "pondéré" in h or "rate" in h:
                    rate_col_idx = i

            for row in rows[1:]:
                cells = [td.get_text(strip=True) for td in row.find_all(["td", "th"])]
                if len(cells) < 2:
                    continue

                # Date is always in the first column
                d_str = cells[0].strip()
                echeance = None
                for fmt in ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"]:
                    try:
                        echeance = datetime.strptime(d_str, fmt).date()
                        break
                    except ValueError:
                        continue
                if echeance is None:
                    continue

                T_days  = (echeance - today).days
                T_years = T_days / 365.0
                if T_years <= 0:
                    continue

                # Get rate from identified column first, then fall back to scanning
                rate_pct = None

                if rate_col_idx is not None and rate_col_idx < len(cells):
                    r_str = cells[rate_col_idx].replace("%", "").replace(",", ".").strip()
                    try:
                        v = float(r_str)
                        if 0.01 < v < 30:   # sanity: BKAM rates are 1%–15%
                            rate_pct = v
                    except ValueError:
                        pass

                # Fallback: scan all non-date cells for a plausible rate value
                if rate_pct is None:
                    for c in cells[1:]:
                        c_clean = c.replace("%", "").replace(",", ".").strip()
                        try:
                            v = float(c_clean)
                            if 0.01 < v < 30:   # must be a plausible % rate
                                rate_pct = v
                                break
                        except ValueError:
                            continue

                if rate_pct is None or rate_pct <= 0:
                    continue

                rates.append({
                    "label":          d_str,
                    "date_echeance":  echeance.isoformat(),
                    "maturity_days":  T_days,
                    "maturity_years": round(T_years, 6),
                    "rate_pct":       rate_pct,
                    "rate":           rate_pct / 100.0,
                })

        result["rates"] = sorted(rates, key=lambda x: x["maturity_years"])

    except ImportError:
        result["error"] = "selenium non installé"
    except Exception as e:
        result["error"] = str(e)[:200]

    # Log only if we got valid (non-zero) rates
    if result["rates"] and result["rates"][0]["rate_pct"] > 0:
        existing = []
        if BKAM_LOG.exists():
            try: existing = json.loads(BKAM_LOG.read_text())
            except: pass
        existing.append(result)
        BKAM_LOG.write_text(json.dumps(existing[-60:], indent=2))

    return result


def load_bkam_rates() -> list[dict]:
    """Load last saved BKAM rates from log, or return hardcoded fallback.
    
    Validates that logged rates are non-zero before trusting them.
    Falls back to hardcoded xlsm values if log is absent or corrupted.
    """
    # Try log — but validate rates are actually non-zero
    if BKAM_LOG.exists():
        try:
            entries = json.loads(BKAM_LOG.read_text())
            # Walk backwards to find the most recent entry with valid rates
            for entry in reversed(entries):
                rates = entry.get("rates", [])
                if rates and len(rates) >= 3:
                    # Check at least half the rates are non-zero
                    nonzero = sum(1 for r in rates if r.get("rate_pct", 0) > 0.01)
                    if nonzero >= len(rates) // 2:
                        return rates
        except Exception:
            pass

    # Hardcoded fallback — exact values from masi20_futures_pricer_v10.xlsm
    # RATES sheet · Taux moyen pondéré · Date de valeur: 03/04/2026
    today = date.today()
    fallback_raw = [
        ("18/05/2026", 2.27), ("17/08/2026", 2.33), ("15/02/2027", 2.45),
        ("20/09/2027", 2.59), ("17/07/2028", 2.83), ("14/04/2031", 3.04),
        ("18/06/2035", 3.28), ("18/07/2039", 3.56), ("14/08/2045", 3.70),
        ("19/04/2055", 4.06),
    ]
    rates = []
    for d_str, r_pct in fallback_raw:
        try:
            echeance = datetime.strptime(d_str, "%d/%m/%Y").date()
            T = (echeance - today).days / 365.0
            if T > 0:
                rates.append({"label": d_str, "date_echeance": echeance.isoformat(),
                              "maturity_days": (echeance - today).days,
                              "maturity_years": round(T, 6),
                              "rate_pct": r_pct, "rate": r_pct / 100.0})
        except Exception:
            continue
    return sorted(rates, key=lambda x: x["maturity_years"])


# ─────────────────────────────────────────────────────────────────────────────
#  BOOTSTRAPPING  —  Par Rates → Zero-Coupon Spot Rates
#  Then: Hagan-West log-linear interpolation on zero rates
# ─────────────────────────────────────────────────────────────────────────────

def bootstrap_zero_rates(par_rates: list[dict]) -> list[dict]:
    """
    Two-step procedure matching the VBA RunPricer:

    Step 1 — Bootstrap par rates → zero-coupon rates (pillar by pillar):
        T < 1 yr  : z(T) = ln(1 + par_rate)          [continuous, T-bill]
        T ≥ 1 yr  : DF(Tₙ) = (1 − c·Σᵢ<ₙ DF(tᵢ)) / (1 + c)
                    z(Tₙ) = −ln(DF(Tₙ)) / Tₙ          [continuous zero]

    Step 2 — Fit Nelson-Siegel to the bootstrapped zero rates and return
    smoothed zero rates at the original pillar maturities.

    Nelson-Siegel:
        r(T) = β₀ + β₁·[(1−e^(−T/τ))/(T/τ)]
                  + β₂·[(1−e^(−T/τ))/(T/τ) − e^(−T/τ)]

    Parameters
    ----------
    par_rates : list of dicts with keys  maturity_years, rate  (decimal)

    Returns
    -------
    list of dicts with keys:
        maturity_years, par_rate, par_rate_pct, zero_rate, zero_rate_pct,
        discount_factor, label, date_echeance, maturity_days
    """
    import math

    if not par_rates:
        return []

    pillars = sorted(par_rates, key=lambda x: x["maturity_years"])

    # ── Step 1: Bootstrap zero rates ─────────────────────────────────────────
    # Store (T, z_cont, DF_cont) tuples
    bootstrapped: list[tuple[float, float, float]] = []

    def _df_interp(T_q: float) -> float:
        """Log-linear interpolation on already-bootstrapped continuous DFs."""
        if not bootstrapped:
            return 1.0
        Ts  = [p[0] for p in bootstrapped]
        DFs = [p[2] for p in bootstrapped]
        if T_q <= Ts[0]:
            return math.exp(-bootstrapped[0][1] * T_q)
        if T_q >= Ts[-1]:
            return math.exp(-bootstrapped[-1][1] * T_q)
        for i in range(len(Ts) - 1):
            if Ts[i] <= T_q <= Ts[i + 1]:
                w   = (T_q - Ts[i]) / (Ts[i + 1] - Ts[i])
                ldf = (1 - w) * math.log(DFs[i]) + w * math.log(DFs[i + 1])
                return math.exp(ldf)
        return DFs[-1]

    raw_zeros: list[dict] = []

    for p in pillars:
        T_n = p["maturity_years"]
        c   = p["rate"]
        if T_n <= 0:
            continue

        if T_n < 1.0:
            # T-bill: continuous zero = ln(1 + par_rate)   (VBA: Log(1 + parRat))
            z_n  = math.log(1.0 + c)
            DF_n = math.exp(-z_n * T_n)
        else:
            # Annual coupon bond at par — bootstrap
            n_periods = int(round(T_n))
            coupon_times = [float(j) for j in range(1, n_periods)]  # 1,2,...,n-1

            sum_pv = sum(c * _df_interp(t_j) for t_j in coupon_times)
            denom  = 1.0 + c
            if abs(denom) < 1e-12:
                continue
            DF_n = (1.0 - sum_pv) / denom

            if DF_n <= 0:
                # Numerical fallback: extrapolate last slope
                if len(bootstrapped) >= 2:
                    T_prev, z_prev, _ = bootstrapped[-1]
                    T_pp,  z_pp,  _  = bootstrapped[-2]
                    slope = (z_prev - z_pp) / max(T_prev - T_pp, 1e-6)
                    z_n   = z_prev + slope * (T_n - T_prev)
                elif bootstrapped:
                    z_n = bootstrapped[-1][1]
                else:
                    z_n = math.log(1.0 + c)
                DF_n = math.exp(-z_n * T_n)
            else:
                z_n = -math.log(DF_n) / T_n

        bootstrapped.append((T_n, z_n, DF_n))
        raw_zeros.append({
            "T":          T_n,
            "z_raw":      z_n,
            "DF_raw":     DF_n,
            "par":        c,
            "pillar":     p,
        })

    if len(raw_zeros) < 2:
        # Not enough pillars for Nelson-Siegel — return bootstrapped as-is
        results = []
        for rz in raw_zeros:
            T_n  = rz["T"]
            z_n  = rz["z_raw"]
            DF_n = rz["DF_raw"]
            p    = rz["pillar"]
            results.append({
                "label":           p.get("label", f"{T_n:.4f}"),
                "date_echeance":   p.get("date_echeance", ""),
                "maturity_years":  T_n,
                "maturity_days":   p.get("maturity_days", round(T_n * 365)),
                "par_rate":        p["rate"],
                "par_rate_pct":    round(p["rate"] * 100, 6),
                "zero_rate":       round(z_n, 8),
                "zero_rate_pct":   round(z_n * 100, 6),
                "discount_factor": round(DF_n, 8),
            })
        return results

    # ── Step 2: Fit Nelson-Siegel to bootstrapped zero rates ─────────────────
    T_arr = [rz["T"]     for rz in raw_zeros]
    z_arr = [rz["z_raw"] for rz in raw_zeros]

    def ns_value(T: float, b0: float, b1: float, b2: float, tau: float) -> float:
        if T < 1e-4:
            return b0 + b1
        x  = T / tau
        ex = math.exp(-x)
        term = (1.0 - ex) / x if x > 1e-4 else 1.0 - x / 2.0
        return b0 + b1 * term + b2 * (term - ex)

    def ns_sse(params: list) -> float:
        b0, b1, b2, tau = params
        if tau < 0.05:
            return 1e18
        return sum((ns_value(T_arr[i], b0, b1, b2, tau) - z_arr[i]) ** 2
                   for i in range(len(T_arr)))

    # Grid search for initial parameters (mirrors VBA NelsonSiegelInterp loop)
    best_sse  = 1e18
    best_b0, best_b1, best_b2, best_tau = 0.025, -0.01, 0.01, 1.5

    for b0_try in [r * 0.002 for r in range(9, 27)]:        # 0.018 to 0.052
        for b1_try in [r * 0.002 for r in range(-13, 5)]:   # -0.025 to 0.008
            for b2_try in [r * 0.005 for r in range(-4, 10)]:  # -0.02 to 0.045
                for tau_try in [0.4 + k * 0.3 for k in range(19)]:  # 0.4 to 5.8
                    s = ns_sse([b0_try, b1_try, b2_try, tau_try])
                    if s < best_sse:
                        best_sse  = s
                        best_b0, best_b1, best_b2, best_tau = (
                            b0_try, b1_try, b2_try, tau_try)

    # Nelder-Mead refinement via scipy
    try:
        from scipy.optimize import minimize as _minimize
        res = _minimize(
            lambda p: ns_sse(p),
            x0     = [best_b0, best_b1, best_b2, best_tau],
            method = "Nelder-Mead",
            options = {"maxiter": 5000, "xatol": 1e-9, "fatol": 1e-12},
        )
        if res.success or res.fun < best_sse:
            best_b0, best_b1, best_b2, best_tau = res.x
    except Exception:
        pass  # keep grid-search result

    # ── Build final results at original pillar maturities ────────────────────
    results = []
    for rz in raw_zeros:
        T_n  = rz["T"]
        p    = rz["pillar"]
        # Nelson-Siegel smoothed continuous zero rate
        z_ns  = ns_value(T_n, best_b0, best_b1, best_b2, best_tau)
        z_ns  = max(z_ns, 0.0)                # floor at 0
        DF_ns = math.exp(-z_ns * T_n)
        results.append({
            "label":           p.get("label", f"{T_n:.4f}"),
            "date_echeance":   p.get("date_echeance", ""),
            "maturity_years":  T_n,
            "maturity_days":   p.get("maturity_days", round(T_n * 365)),
            "par_rate":        p["rate"],
            "par_rate_pct":    round(p["rate"] * 100, 6),
            "zero_rate":       round(z_ns, 8),
            "zero_rate_pct":   round(z_ns * 100, 6),
            "discount_factor": round(DF_ns, 8),
            # keep raw bootstrap for diagnostics
            "zero_rate_raw":   round(rz["z_raw"], 8),
            "ns_params":       {
                "beta0": round(best_b0, 6), "beta1": round(best_b1, 6),
                "beta2": round(best_b2, 6), "tau":   round(best_tau, 6),
            },
        })
    return results


def interpolate_zero_rate(zero_rates: list[dict], T_years: float) -> float:
    """
    Log-linear interpolation on bootstrapped (Nelson-Siegel smoothed) continuous
    zero rates.  The bootstrapped curve now stores CONTINUOUS zero rates so
    DF(T) = exp(−z·T).

    Returns the continuous zero rate as a decimal for maturity T_years.
    """
    import math

    if not zero_rates:
        return 0.025

    Ts  = [r["maturity_years"] for r in zero_rates]
    zs  = [r["zero_rate"]      for r in zero_rates]   # continuous zeros

    if T_years <= Ts[0]:
        return max(zs[0], 0.0)

    if T_years >= Ts[-1]:
        return max(zs[-1], 0.0)

    # Log-linear on discount factors (= linear on -z·T = log DF)
    for i in range(len(Ts) - 1):
        if Ts[i] <= T_years <= Ts[i + 1]:
            ldf_i   = -zs[i]   * Ts[i]
            ldf_ip1 = -zs[i+1] * Ts[i+1]
            w       = (T_years - Ts[i]) / (Ts[i+1] - Ts[i])
            ldf_T   = (1 - w) * ldf_i + w * ldf_ip1
            if T_years <= 0:
                return max(zs[i], 0.0)
            z_T = -ldf_T / T_years
            return max(z_T, 0.0)

    return max(zs[-1], 0.0)


def interpolate_rate(rates: list[dict], T_years: float) -> float:
    """
    Backward-compatible wrapper:
    If rates already contain 'zero_rate' keys (bootstrapped), use log-linear
    interpolation on zero rates.  Otherwise bootstrap first.
    Always returns a zero rate as decimal.
    """
    if not rates:
        return 0.025
    # Check if already bootstrapped
    if "zero_rate" in rates[0]:
        return interpolate_zero_rate(rates, T_years)
    # Raw par rates → bootstrap first
    zero_rates = bootstrap_zero_rates(rates)
    return interpolate_zero_rate(zero_rates, T_years) if zero_rates else 0.025


def discount_factor(zero_rates: list[dict], T_years: float) -> float:
    """
    Return the bootstrapped discount factor DF(T) = exp(−z(T)·T).
    Uses continuous zero rates from Nelson-Siegel bootstrapping.
    """
    import math
    z = interpolate_zero_rate(zero_rates, T_years)
    if T_years <= 0:
        return 1.0
    return math.exp(-z * T_years)


# ─────────────────────────────────────────────────────────────────────────────
#  DISCRETE FUTURES PRICING  (F = (S − PV_div) × (1 + r·T))
# ─────────────────────────────────────────────────────────────────────────────

def price_futures_discrete(
        S: float,
        T_years: float,
        expiry: date,
        r: float,
        prices_today: dict[str, float],
        t0: date | None = None,
        zero_rates: list[dict] | None = None,
) -> dict:
    """
    Discrete carry model — exact VBA formula:

        F = (S - divAdjustment) × exp(r × T)

        divAdjustment = S × SUMPRODUCT(Nᵢ × dᵢ_discounted)
                            / SUMPRODUCT(Nᵢ × Pᵢ)

    where:
        Nᵢ              = float shares of stock i  (from MASI20_FLOAT_SHARES)
        dᵢ_discounted   = dᵢ × exp(−r × tᵢ)       (dividend discounted to today)
        dᵢ              = dividend per share (MAD)
        Pᵢ              = current price of stock i (MAD)
        r               = continuous zero-coupon rate for maturity T
        tᵢ              = time to ex-dividend date in years
        T               = time to expiry in years

    Only dividends with ex-dates strictly in (t0, expiry] are included.

    Parameters
    ----------
    S            : MASI20 spot (index level)
    T_years      : time to expiry in years
    expiry       : expiry date of the contract
    r            : continuous zero rate for maturity T (decimal)
    prices_today : {ticker: last_price}  — live or prev close
    t0           : valuation date (default today)
    zero_rates   : bootstrapped zero curve (list of dicts) — used to derive
                   a continuous r if not already continuous
    """
    import math
    t0 = t0 or date.today()
    div_rows = []

    # The bootstrapped Nelson-Siegel curve already outputs CONTINUOUS zero rates:
    #   z = −ln(DF) / T   (computed directly in bootstrap_zero_rates)
    # So r passed in IS already continuous — use it directly.
    # No conversion needed. The VBA exp(-r*t) and exp(r*T) use the same r.
    r_cont = r   # already continuous zero rate (decimal, e.g. 0.0227)

    # ── Build SUMPRODUCT(Nᵢ × Pᵢ)  — denominator ────────────────────────────
    sum_Ni_Pi = 0.0
    for ticker in TICKERS:
        Ni = MASI20_FLOAT_SHARES.get(ticker, 0.0)
        Pi = prices_today.get(ticker, 0.0)
        if Ni > 0 and Pi > 0:
            sum_Ni_Pi += Ni * Pi

    # ── Build SUMPRODUCT(Nᵢ × dᵢ_discounted)  — numerator ───────────────────
    sum_Ni_div_disc = 0.0

    for ticker, (div_mad, detach) in DIVIDEND_SCHEDULE.items():
        Ni = MASI20_FLOAT_SHARES.get(ticker, 0.0)
        if Ni <= 0 or div_mad <= 0:
            continue

        # Exclude dividends outside the window (t0, expiry]
        if detach <= t0 or detach > expiry:
            status = "exclu (passé)" if detach <= t0 else "exclu (après expiry)"
            div_rows.append({
                "Ticker":       ticker,
                "Div (MAD)":    div_mad,
                "Détachement":  detach.strftime("%d/%m/%Y"),
                "t_i (ans)":    "—",
                "di×exp(−r×ti)": "—",
                "Nᵢ×di_disc":   "—",
                "Statut":       status,
            })
            continue

        Pi = prices_today.get(ticker, 0.0)
        if Pi <= 0:
            continue

        t_i = (detach - t0).days / 365.0

        # Discounted dividend: dᵢ × exp(−r × tᵢ)
        di_disc = div_mad * math.exp(-r_cont * t_i)

        contrib = Ni * di_disc
        sum_Ni_div_disc += contrib

        div_rows.append({
            "Ticker":        ticker,
            "Div (MAD)":     div_mad,
            "Cours (MAD)":   round(Pi, 2),
            "Nᵢ (float sh.)": Ni,
            "t_i (ans)":     round(t_i, 4),
            "r_cont (%)":    round(r_cont * 100, 4),
            "di×exp(−r×ti)": round(di_disc, 6),
            "Nᵢ×di_disc":   round(contrib, 2),
            "Détachement":   detach.strftime("%d/%m/%Y"),
            "Statut":        "inclus",
        })

    # ── divAdjustment = S × numerator / denominator ──────────────────────────
    if sum_Ni_Pi > 0:
        div_adjustment = S * (sum_Ni_div_disc / sum_Ni_Pi)
    else:
        div_adjustment = 0.0

    # ── F = (S − divAdjustment) × exp(r × T) ────────────────────────────────
    S_net      = S - div_adjustment
    carry      = math.exp(r_cont * T_years)
    F_discrete = S_net * carry

    return {
        "F_discrete":      round(F_discrete, 4),
        "S":               S,
        "T_years":         round(T_years, 6),
        "r":               round(r * 100, 4),
        "r_cont":          round(r_cont * 100, 4),
        "carry":           round(carry, 8),
        "PV_div":          round(div_adjustment, 4),   # kept for UI compat
        "S_net":           round(S_net, 4),
        "sum_Ni_Pi":       round(sum_Ni_Pi, 2),
        "sum_Ni_div_disc": round(sum_Ni_div_disc, 4),
        "div_rows":        div_rows,
    }


# ─────────────────────────────────────────────────────────────────────────────
#  PAGE: PRICER
# ─────────────────────────────────────────────────────────────────────────────

def page_pricer(prices, meta):
    st.title("📐 Pricer MASI20 Futures — Modèle Discret")
    st.markdown(
        "**Formule :** `F = (S − divAdjustment) × exp(r·T)` "
        "· Courbe BKAM + Nelson-Siegel · Dividendes actualisés par fenêtre"
    )

    # ── Session status ────────────────────────────────────────────────────────
    sess = bvc_session_status()
    mode_label = "**Prix LIVE**" if sess["is_live"] else "**Clôtures**"
    if sess["is_live"]:
        st.success(f"🟢 {sess['message']}  |  {mode_label}")
    else:
        st.warning(f"🔴 {sess['message']}  |  {mode_label}")

    # ── Refresh button — updates prices + MASI20 from live_data or Excel ─────
    col_refresh, col_info = st.columns([1, 3])
    with col_refresh:
        if st.button("🔄 Actualiser prix & MASI20",
                     use_container_width=True, key="pf_refresh_prices"):
            st.cache_data.clear()
            st.session_state.pop("masi20_live", None)
            st.rerun()
    with col_info:
        st.caption(
            "Recharge les prix des 20 actions et la valeur MASI20 depuis "
            "`live_data/` (si session ouverte) ou les derniers fichiers Excel. "
            "Utilisez ce bouton avant de prendre un snapshot."
        )
    st.divider()

    # ── Load best available prices (live or close, session-aware) ─────────────
    auto_prices = _get_live_prices(TICKERS, sess)

    # ── Load MASI20 spot from futures scraper JSON (priority) ─────────────────
    auto_spot = _get_live_masi20(sess, prices)

    # ── Auto-load market futures prices from scraper ───────────────────────────
    scraped_mkt = _get_market_futures_prices()
    mkt_ts      = "—"
    for fname in ["futures_selenium.json", "futures_manual.json"]:
        lf = LOG_DIR / fname
        if lf.exists():
            try:
                entries = json.loads(lf.read_text())
                if entries:
                    mkt_ts = entries[-1].get("scrape_ts", entries[-1].get("saved_at", "—"))
                    break
            except Exception:
                pass

    # ── Layout: left params | right results ───────────────────────────────────
    col_params, col_results = st.columns([1, 2])

    with col_params:
        st.subheader("⚙️ Paramètres")

        # ── MASI20 Spot ──────────────────────────────────────────────────────
        st.markdown("**Spot MASI20**")
        spot_src = "scraped" if auto_spot else "défaut"
        S = st.number_input(
            "Valeur MASI20 (pts)",
            min_value=100.0, max_value=5000.0,
            value=float(auto_spot) if auto_spot else 1319.68,
            step=0.5, format="%.2f",
            help="Auto-chargé depuis le scraper BVC futures. Modifiable."
        )
        if auto_spot:
            st.caption(
                f"📌 Auto ({spot_src}): **{auto_spot:.2f} pts** "
                f"({'🟢 LIVE' if sess['is_live'] else '⚪ clôture'})"
            )

        st.divider()

        # ── Valuation date ───────────────────────────────────────────────────
        t0 = st.date_input("Date de valorisation t₀", value=date.today())

        st.divider()

        # ── BKAM Rates ───────────────────────────────────────────────────────
        st.markdown("**Courbe BKAM**")
        bkam_col1, bkam_col2 = st.columns(2)
        with bkam_col1:
            if st.button("🔄 Scraper BKAM", use_container_width=True, key="bkam_btn"):
                with st.spinner("Scraping bkam.ma…"):
                    bkam_result = scrape_bkam_rates_selenium()
                if bkam_result.get("rates"):
                    st.success(f"✅ {len(bkam_result['rates'])} points chargés")
                    st.session_state["bkam_rates"] = bkam_result["rates"]
                else:
                    st.error(f"❌ {bkam_result.get('error','Echec')} — courbe de repli utilisée")

        rates_raw  = st.session_state.get("bkam_rates") or load_bkam_rates()
        zero_rates = bootstrap_zero_rates(rates_raw) if rates_raw else []

        with bkam_col2:
            if rates_raw:
                # Detect if we're using the hardcoded fallback
                is_fallback = not st.session_state.get("bkam_rates") and \
                              not (BKAM_LOG.exists() and any(
                                  r.get("rate_pct", 0) > 0.01
                                  for r in (json.loads(BKAM_LOG.read_text())[-1].get("rates", [])
                                            if BKAM_LOG.exists() else [])))
                src_lbl = ("🟢 BKAM live" if st.session_state.get("bkam_rates")
                           else "🟡 Repli xlsm 03/04/2026" if is_fallback
                           else "⚪ Log BKAM")
                st.metric("Points de courbe", len(rates_raw))
                st.caption(f"Source: {src_lbl}")
                if is_fallback:
                    st.warning("⚠️ Taux BKAM du 03/04/2026 utilisés — cliquez 🔄 pour rafraîchir.")
                # Button to purge a bad log
                if BKAM_LOG.exists() and st.button("🗑️ Purger log BKAM", key="purge_bkam"):
                    BKAM_LOG.unlink()
                    st.session_state.pop("bkam_rates", None)
                    st.rerun()

        # Show par vs zero curves
        if zero_rates:
            with st.expander("📈 Courbe BKAM — par & zéro Nelson-Siegel", expanded=False):
                df_curve = pd.DataFrame([{
                    "Échéance":      r["label"],
                    "T (ans)":       round(r["maturity_years"], 4),
                    "Taux par (%)":  round(r["par_rate_pct"], 4),
                    "Taux zéro (%)": round(r["zero_rate_pct"], 4),
                    "DF":            round(r["discount_factor"], 6),
                } for r in zero_rates])
                st.dataframe(df_curve, hide_index=True, use_container_width=True)

                fig_yc = go.Figure()
                fig_yc.add_trace(go.Scatter(
                    x=df_curve["T (ans)"], y=df_curve["Taux par (%)"],
                    name="Taux par (BKAM)", mode="lines+markers",
                    line=dict(color="#C8A951", width=2), marker=dict(size=7)))
                fig_yc.add_trace(go.Scatter(
                    x=df_curve["T (ans)"], y=df_curve["Taux zéro (%)"],
                    name="Taux zéro (NS)", mode="lines+markers",
                    line=dict(color="#2196F3", width=2, dash="dot"),
                    marker=dict(size=7, symbol="diamond")))
                fig_yc.update_layout(
                    template="plotly_dark", height=240,
                    xaxis_title="Maturité (ans)", yaxis_title="Taux (%)",
                    legend=dict(orientation="h", y=-0.4),
                    margin=dict(t=5, b=55))
                st.plotly_chart(fig_yc, use_container_width=True)

                if len(zero_rates) >= 2:
                    fwd_rows = []
                    for i in range(len(zero_rates) - 1):
                        T1  = zero_rates[i]["maturity_years"]
                        T2  = zero_rates[i+1]["maturity_years"]
                        DF1 = zero_rates[i]["discount_factor"]
                        DF2 = zero_rates[i+1]["discount_factor"]
                        dt  = T2 - T1
                        if dt > 0 and DF2 > 0 and DF1 > 0:
                            import math as _m
                            fwd = (_m.log(DF1) - _m.log(DF2)) / dt
                            fwd_rows.append({
                                "Période":      f"{T1:.2f}→{T2:.2f} ans",
                                "Taux fwd (%)": round(fwd * 100, 4),
                            })
                    if fwd_rows:
                        st.markdown("**Taux forward implicites**")
                        df_fwd = pd.DataFrame(fwd_rows)
                        fig_fwd = go.Figure(go.Bar(
                            x=df_fwd["Période"], y=df_fwd["Taux fwd (%)"],
                            marker_color="#FF5722",
                            text=df_fwd["Taux fwd (%)"].round(4).astype(str) + "%",
                            textposition="outside"))
                        fig_fwd.update_layout(
                            template="plotly_dark", height=200,
                            yaxis_title="Taux fwd (%)", margin=dict(t=5, b=5))
                        st.plotly_chart(fig_fwd, use_container_width=True)

        st.divider()

        # ── Component stock prices (session-aware auto-fill) ──────────────────
        with st.expander(
            f"💰 Cours composants ({'🟢 LIVE' if sess['is_live'] else '⚪ clôture'})",
            expanded=False
        ):
            src_note = (
                "Source : `live_data/<ticker>_live.json` (session ouverte)"
                if sess["is_live"]
                else "Source : dernière clôture Excel  `data/<ticker>.xlsx`"
            )
            st.caption(src_note + "  ·  Repli : xlsm 03/04/2026")

            edited_prices: dict[str, float] = {}
            cols_px = st.columns(4)
            for i, t in enumerate(TICKERS):
                with cols_px[i % 4]:
                    edited_prices[t] = st.number_input(
                        t, min_value=0.01,
                        value=float(auto_prices.get(t, 100.0)),
                        format="%.2f", key=f"pricer_px_{t}"
                    )

    # ── Results panel ──────────────────────────────────────────────────────────
    with col_results:
        st.subheader("📊 Prix Théoriques — Contrats MASI20 Futures")

        if not zero_rates:
            st.warning("Chargez la courbe BKAM pour calculer les prix théoriques.")
            return

        t0_dt = t0

        # ── Price all 4 contracts ─────────────────────────────────────────────
        pricer_rows: list[dict] = []
        res_by_label: dict[str, dict] = {}

        for label, expiry in FUTURES_EXPIRIES.items():
            T = (expiry - t0_dt).days / 365.0
            if T <= 0:
                st.warning(f"MASI20 FUTURE {label} a expiré — ignoré.")
                continue
            z   = interpolate_zero_rate(zero_rates, T)
            res = price_futures_discrete(S, T, expiry, z, edited_prices, t0_dt, zero_rates)
            res_by_label[label] = res

            # Number of dividends included for this contract
            n_div_included = sum(1 for r in res["div_rows"] if r.get("Statut") == "inclus")

            pricer_rows.append({
                "Contrat":       f"MASI20 {label}",
                "Expiry":        expiry.strftime("%d/%m/%Y"),
                "T (ans)":       round(T, 4),
                "r (%)":         round(res["r_cont"], 4),   # continuous zero rate in %
                "S":             round(S, 2),
                "Div Adj":       round(res["PV_div"], 6),
                "S - DivAdj":    round(res["S_net"], 4),
                "exp(r*T)":      round(res["carry"], 6),    # must be > 1
                "F Theorique":   round(res["F_discrete"], 2),
                "N div":         n_div_included,
            })

        df_prices = pd.DataFrame(pricer_rows)

        # Pre-format as strings to avoid pandas Styler silently dropping formats
        df_display = pd.DataFrame({
            "Contrat":      df_prices["Contrat"],
            "Expiry":       df_prices["Expiry"],
            "T (ans)":      df_prices["T (ans)"].map("{:.4f}".format),
            "r (%)":        df_prices["r (%)"].map("{:.4f}".format),
            "S":            df_prices["S"].map("{:,.2f}".format),
            "Div Adj":      df_prices["Div Adj"].map("{:.6f}".format),
            "S - DivAdj":   df_prices["S - DivAdj"].map("{:,.4f}".format),
            "exp(r*T)":     df_prices["exp(r*T)"].map("{:.6f}".format),
            "F Theorique":  df_prices["F Theorique"].map("{:,.2f}".format),
            "N div":        df_prices["N div"],
        })
        st.dataframe(df_display, hide_index=True, use_container_width=True)

        # Note explaining why Sep/Dec/Mar divAdj look similar
        st.caption(
            "ℹ️ Les contrats Sep26/Dec26/Mar27 incluent le même ensemble de dividendes "
            "(tous les ex-dates ≤ Sep 18) — le divAdj diffère uniquement par l'actualisation "
            "exp(−r·tᵢ) avec r légèrement différent. Affichage à 6 décimales pour voir la différence."
        )

        # ── Comparison: Théorique vs Marché (auto from scraper) ───────────────
        st.divider()
        st.markdown("#### 📉 Comparaison Théorique vs Marché")

        # Show scraper timestamp and auto-fill status
        n_scraped = len(scraped_mkt)
        if n_scraped > 0:
            st.success(
                f"✅ {n_scraped} prix marché chargés automatiquement depuis le scraper BVC  "
                f"·  Mise à jour : **{mkt_ts}**  ·  Modifiables ci-dessous"
            )
        else:
            st.info("ℹ️ Aucun prix marché scraped — lancez le Scraper BVC (onglet 🤖) puis revenez ici.")

        # Editable market price inputs, pre-filled from scraper
        mkt_cols = st.columns(4)
        mkt_prices: dict[str, float] = {}
        for i, label in enumerate(FUTURES_EXPIRIES):
            auto_mkt = scraped_mkt.get(label, 0.0)
            with mkt_cols[i]:
                mkt_prices[label] = st.number_input(
                    f"F {label} (marché)",
                    min_value=0.0,
                    value=float(auto_mkt),
                    step=0.5, format="%.2f",
                    key=f"mkt_{label}",
                    help="Auto-chargé depuis scraper BVC · 0 = non disponible"
                )

        # Comparison table
        comp_rows = []
        for row in pricer_rows:
            label = row["Contrat"].replace("MASI20 ", "")
            F_th  = row["F Theorique"]
            F_mkt = mkt_prices.get(label, 0.0)
            base  = F_mkt - F_th if F_mkt > 0 else None
            comp_rows.append({
                "Contrat":     row["Contrat"],
                "Expiry":      row["Expiry"],
                "F Theorique": round(F_th, 2),
                "F Marche":    round(F_mkt, 2) if F_mkt > 0 else "—",
                "Base (pts)":  round(base, 2)              if base is not None else "—",
                "Base (%)":    round(base / F_th * 100, 4) if base is not None else "—",
                "Signal":      ("📈 Surévalué"  if base and base > 2 else
                                "📉 Sous-évalué" if base and base < -2 else
                                "✅ Fair value"  if base is not None else "—"),
            })

        df_comp = pd.DataFrame(comp_rows)

        def _color_base(val):
            if not isinstance(val, (int, float)):
                return ""
            return "color: #ff4b4b" if val < 0 else "color: #4CAF50" if val > 0 else ""

        st.dataframe(
            df_comp.style.map(
                _color_base,
                subset=["Base (pts)", "Base (%)"]
                if "Base (pts)" in df_comp.columns else []
            ),
            hide_index=True, use_container_width=True
        )

        # ── Dividend breakdown per contract ────────────────────────────────────
        st.divider()
        st.markdown("#### 🌿 Détail dividendes inclus par contrat")
        sel_contract = st.selectbox(
            "Sélectionner un contrat",
            options=list(FUTURES_EXPIRIES.keys()),
            format_func=lambda x: (
                f"MASI20 {x} ({FUTURES_EXPIRIES[x].strftime('%d/%m/%Y')}) "
                f"— {sum(1 for r in res_by_label.get(x,{}).get('div_rows',[]) if r.get('Statut')=='inclus')} div."
            ),
            key="div_detail_sel"
        )
        res_sel = res_by_label.get(sel_contract)
        if res_sel is None:
            expiry_sel = FUTURES_EXPIRIES[sel_contract]
            T_sel  = (expiry_sel - t0_dt).days / 365.0
            z_sel  = interpolate_zero_rate(zero_rates, T_sel) if T_sel > 0 else 0.0
            res_sel = price_futures_discrete(S, T_sel, expiry_sel, z_sel,
                                             edited_prices, t0_dt, zero_rates)

        c_da, c_sn, c_f = st.columns(3)
        c_da.metric("divAdjustment", f"{res_sel['PV_div']:.6f} pts")
        c_sn.metric("S net (S − divAdj)", f"{res_sel['S_net']:.4f} pts")
        c_f.metric("F Theorique", f"{res_sel['F_discrete']:,.2f} pts")

        if res_sel["div_rows"]:
            df_div = pd.DataFrame(res_sel["div_rows"])
            # Sort: included first, then excluded
            status_order = {"inclus": 0, "exclu (passé)": 1, "exclu (après expiry)": 2}
            if "Statut" in df_div.columns:
                df_div["_ord"] = df_div["Statut"].map(status_order).fillna(9)
                df_div = df_div.sort_values("_ord").drop(columns=["_ord"])

            def _style_div_row(row):
                if row.get("Statut", "") == "inclus":
                    return ["background-color: rgba(76,175,80,0.12)"] * len(row)
                return ["color: #666"] * len(row)

            fmt: dict = {}
            for col in df_div.columns:
                if col in ("Cours (MAD)", "Div (MAD)"):
                    fmt[col] = "{:,.2f}"
                elif col in ("t_i (ans)", "r_cont (%)"):
                    fmt[col] = lambda x: f"{x:.4f}" if isinstance(x, float) else x
                elif col in ("di×exp(−r×ti)",):
                    fmt[col] = lambda x: f"{x:.6f}" if isinstance(x, float) else x
                elif col in ("Nᵢ×di_disc", "Nᵢ (float sh.)"):
                    fmt[col] = lambda x: f"{x:,.0f}" if isinstance(x, float) else x

            st.dataframe(
                df_div.style.apply(_style_div_row, axis=1).format(fmt),
                hide_index=True, use_container_width=True
            )

        # ── Formula expander ──────────────────────────────────────────────────
        with st.expander("📖 Formule complète & hypothèses"):
            z_ex      = interpolate_zero_rate(zero_rates, 0.5) if zero_rates else 0.025
            ns_params = zero_rates[0].get("ns_params", {}) if zero_rates else {}
            ns_str    = (
                f"β₀={ns_params.get('beta0',0):.5f}  "
                f"β₁={ns_params.get('beta1',0):.5f}  "
                f"β₂={ns_params.get('beta2',0):.5f}  "
                f"τ={ns_params.get('tau',0):.4f}"
            ) if ns_params else "*(paramètres non encore estimés)*"

            st.markdown(f"""
**Étape 1 — Bootstrap (par → zéro continu)**
```
T < 1 an :  z = ln(1 + r_par)
T ≥ 1 an :  DF(Tₙ) = (1 − c·Σᵢ<ₙ DF(tᵢ)) / (1 + c)
            z(Tₙ)  = −ln(DF(Tₙ)) / Tₙ
```

**Étape 2 — Lissage Nelson-Siegel** (grid + Nelder-Mead)
```
r(T) = β₀ + β₁·φ(T/τ) + β₂·[φ(T/τ) − e^(−T/τ)]    φ(x) = (1−e^(−x))/x
```
{ns_str}

**Étape 3 — Modèle discret (VBA exact)**
```
divAdjustment = S × SUMPRODUCT(Nᵢ × dᵢ × exp(−r·tᵢ))
                    / SUMPRODUCT(Nᵢ × Pᵢ)

F = (S − divAdjustment) × exp(r × T)
```

| Paramètre | Valeur |
|---|---|
| Spot S | **{S:,.2f}** pts {'🟢 LIVE' if sess['is_live'] else '⚪ clôture'} |
| Source S | Scraper BVC futures (MASI20 Valeur) |
| t₀ | **{t0_dt.strftime('%d/%m/%Y')}** |
| z_NS(6 mois) | **{z_ex*100:.4f}%** |
| Source taux | BKAM · Bootstrap + Nelson-Siegel |
| Prix composants | {'live_data/ 🟢' if sess['is_live'] else 'data/*.xlsx ⚪'} |
| Prix marché futures | Scraper BVC futures (Cours Réf. / Dernier) |

> **Pourquoi divAdj ≈ identique pour Sep/Dec/Mar ?**  
> Tous les ex-dividendes MASI20 2026 tombent avant le 19/09/2026.  
> Donc Sep26, Dec26 et Mar27 incluent exactement le même ensemble de 18 stocks.  
> Le divAdj diffère uniquement par l'actualisation exp(−r·tᵢ), r variant de ≈2.22% à ≈2.23%  
> — soit ~0.001 pt d'écart, visible à 6 décimales. C'est mathématiquement correct.
""")

# ═════════════════════════════════════════════════════════════════════════════
#  TOMORROW'S SIGNAL — ARIMA-GARCH + Kalman Filter + MCMC Portfolio Aggregation
#  Add-on for MASI20 Hedge Platform v2.0
#  Place this entire block ABOVE the `def main():` function.
# ═════════════════════════════════════════════════════════════════════════════

# ─────────────────────────────────────────────────────────────────────────────
#  Dependencies note:
#    pip install statsmodels arch filterpy scipy
#  Already pulled in by other parts of the app via scipy.
#  If statsmodels / arch / filterpy not yet installed, the page will show
#  a helpful message rather than crashing.
# ─────────────────────────────────────────────────────────────────────────────


def _arima_garch_next_day_proba(returns: pd.Series,
                                 window: int = 250,
                                 refit_every: int = 20) -> dict:
    """
    Rolling ARIMA(1,0,1)-GARCH(1,1) on a series of log returns.
    Refits every `refit_every` days on a moving `window`-day sample.

    Returns the next-day P(up) using:
        z       = mu_hat / sigma_hat
        P(up)   = Phi(z)        where Phi is the standard normal CDF.

    Output dict:
        proba     : float in [0, 1]                — P(up) for the very next day
        mu        : float                          — conditional mean (decimal return)
        sigma     : float                          — conditional vol (decimal)
        z         : float                          — standardised mean
        history   : list of {date, proba}          — full backtest series
        n_valid   : int                            — number of valid forecasts
    """
    try:
        from statsmodels.tsa.arima.model import ARIMA
        from arch import arch_model
        from scipy.stats import norm
    except ImportError as e:
        return {"error": f"Missing package: {e}",
                "proba": None, "mu": None, "sigma": None,
                "z": None, "history": [], "n_valid": 0}

    ret = returns.dropna()
    n   = len(ret)
    if n < window + 30:
        return {"error": f"Not enough data: have {n} days, need >={window+30}",
                "proba": None, "mu": None, "sigma": None,
                "z": None, "history": [], "n_valid": 0}

    arima_fit, garch_fit = None, None
    history_rows: list[dict] = []
    last_mu, last_sigma, last_z, last_p = None, None, None, None

    for t in range(window, n):
        if (t - window) % refit_every == 0 or arima_fit is None:
            try:
                window_data = ret.iloc[t - window: t] * 100   # scale for GARCH stability
                arima_fit = ARIMA(window_data, order=(1, 0, 1)).fit()
                garch_fit = arch_model(arima_fit.resid, vol="GARCH",
                                       p=1, q=1, rescale=False).fit(disp="off")
            except Exception:
                continue

        try:
            mu_fc    = float(arima_fit.forecast(steps=1).iloc[0]) / 100.0
            sigma_fc = float(np.sqrt(
                garch_fit.forecast(horizon=1, reindex=False).variance.iloc[-1, 0]
            )) / 100.0
            z_fc     = mu_fc / (sigma_fc + 1e-10)
            p_fc     = float(norm.cdf(z_fc))
            history_rows.append({
                "date":  ret.index[t],
                "proba": p_fc,
                "mu":    mu_fc,
                "sigma": sigma_fc,
            })
            last_mu, last_sigma, last_z, last_p = mu_fc, sigma_fc, z_fc, p_fc
        except Exception:
            continue

    # One-step-ahead from the final fitted model (= signal for tomorrow)
    try:
        if arima_fit is not None and garch_fit is not None:
            mu_fc    = float(arima_fit.forecast(steps=1).iloc[0]) / 100.0
            sigma_fc = float(np.sqrt(
                garch_fit.forecast(horizon=1, reindex=False).variance.iloc[-1, 0]
            )) / 100.0
            z_fc = mu_fc / (sigma_fc + 1e-10)
            p_fc = float(norm.cdf(z_fc))
            last_mu, last_sigma, last_z, last_p = mu_fc, sigma_fc, z_fc, p_fc
    except Exception:
        pass

    return {
        "proba":   last_p,
        "mu":      last_mu,
        "sigma":   last_sigma,
        "z":       last_z,
        "history": history_rows,
        "n_valid": len(history_rows),
        "error":   None,
    }


def _kalman_next_day_proba(prices: pd.Series) -> dict:
    """
    Two-dimensional Kalman filter on log-prices.
        state = [level, velocity]
        F     = [[1,1],[0,1]]
        H     = [[1,0]]
        Q     = small process noise on level, larger on velocity
        R     = small measurement noise on log-price

    Returns next-day P(up) = sigmoid(velocity / sqrt(P_velocity)).

    Output dict:
        proba         : float                 — P(up) for next day
        velocity      : float                 — last log-price velocity
        velocity_std  : float                 — posterior uncertainty
        z             : float                 — standardised velocity
        history       : list of {date, proba} — full path
    """
    try:
        from filterpy.kalman import KalmanFilter
    except ImportError:
        return {"error": "filterpy not installed",
                "proba": None, "velocity": None, "velocity_std": None,
                "z": None, "history": []}

    px = prices.dropna()
    if len(px) < 30:
        return {"error": f"Not enough data: {len(px)} days",
                "proba": None, "velocity": None, "velocity_std": None,
                "z": None, "history": []}

    log_p = np.log(px.values)

    kf      = KalmanFilter(dim_x=2, dim_z=1)
    kf.x    = np.array([[log_p[0]], [0.0]])
    kf.F    = np.array([[1.0, 1.0], [0.0, 1.0]])
    kf.H    = np.array([[1.0, 0.0]])
    kf.P   *= 0.1
    kf.R    = 1e-4
    kf.Q    = np.array([[1e-6, 0.0], [0.0, 1e-5]])

    history_rows: list[dict] = []
    last_v, last_std, last_z, last_p = None, None, None, None

    for t in range(len(log_p)):
        kf.predict()
        kf.update(log_p[t])
        v    = float(kf.x[1, 0])
        vstd = float(np.sqrt(max(kf.P[1, 1], 1e-12)))
        z    = v / (vstd + 1e-10)
        p    = 1.0 / (1.0 + np.exp(-z))
        history_rows.append({
            "date":  px.index[t],
            "proba": p,
            "vel":   v,
            "vstd":  vstd,
        })
        last_v, last_std, last_z, last_p = v, vstd, z, p

    return {
        "proba":        last_p,
        "velocity":     last_v,
        "velocity_std": last_std,
        "z":            last_z,
        "history":      history_rows,
        "error":        None,
    }


def _portfolio_aggregated_signal(prices: pd.DataFrame,
                                  weights: dict[str, float],
                                  use_arima: bool = True,
                                  use_kalman: bool = True,
                                  arima_window: int = 250,
                                  arima_refit_every: int = 20) -> dict:
    """
    Run ARIMA-GARCH and/or Kalman on each constituent of the portfolio (typically
    the Bayesian MCMC sparse hedge) and aggregate the directional probabilities
    using the portfolio weights.

    This is a value-add over running the models on MASI20 directly:
      • the MCMC portfolio already filtered out jumpy / illiquid stocks
      • aggregating 8-12 independent models reduces idiosyncratic noise
      • the signal directly reflects the hedge book the desk actually holds

    Aggregation rule:
        P_portfolio = Σᵢ wᵢ · Pᵢ
    where Pᵢ is the per-stock ARIMA-GARCH (or Kalman) P(up) and wᵢ is the
    MCMC weight, renormalised over stocks where the model could fit.

    Returns dict with arima_proba, kalman_proba, combined_proba, and per-stock
    detail rows.
    """
    if not weights:
        return {"error": "No portfolio weights — run Bayesian MCMC first.",
                "arima_proba": None, "kalman_proba": None,
                "combined_proba": None, "stocks": []}

    stock_rows = []
    arima_num, arima_den = 0.0, 0.0
    kalman_num, kalman_den = 0.0, 0.0

    for ticker, w in weights.items():
        if w <= 0 or ticker not in prices.columns:
            continue
        s = prices[ticker].dropna()
        if len(s) < arima_window + 30:
            stock_rows.append({
                "Ticker": ticker, "Poids (%)": round(w * 100, 3),
                "ARIMA-GARCH P(↑)": "—", "Kalman P(↑)": "—",
                "Note": f"Données insuffisantes ({len(s)} jours)",
            })
            continue

        ret_s = np.log(s / s.shift(1)).dropna()

        p_arima = None
        if use_arima:
            res_a = _arima_garch_next_day_proba(
                ret_s, window=arima_window, refit_every=arima_refit_every)
            p_arima = res_a.get("proba")
            if p_arima is not None and np.isfinite(p_arima):
                arima_num += w * p_arima
                arima_den += w

        p_kalman = None
        if use_kalman:
            res_k = _kalman_next_day_proba(s)
            p_kalman = res_k.get("proba")
            if p_kalman is not None and np.isfinite(p_kalman):
                kalman_num += w * p_kalman
                kalman_den += w

        stock_rows.append({
            "Ticker":            ticker,
            "Poids (%)":         round(w * 100, 3),
            "ARIMA-GARCH P(↑)":  round(p_arima, 4) if p_arima is not None else "—",
            "Kalman P(↑)":       round(p_kalman, 4) if p_kalman is not None else "—",
            "Note":              "OK",
        })

    p_arima_agg  = (arima_num / arima_den)   if arima_den > 0 else None
    p_kalman_agg = (kalman_num / kalman_den) if kalman_den > 0 else None

    # Combined: average of the two aggregated signals (equal weight, both
    # already calibrated to [0,1]).  If only one available, use it alone.
    if p_arima_agg is not None and p_kalman_agg is not None:
        p_combined = 0.5 * (p_arima_agg + p_kalman_agg)
    elif p_arima_agg is not None:
        p_combined = p_arima_agg
    elif p_kalman_agg is not None:
        p_combined = p_kalman_agg
    else:
        p_combined = None

    return {
        "arima_proba":    p_arima_agg,
        "kalman_proba":   p_kalman_agg,
        "combined_proba": p_combined,
        "stocks":         stock_rows,
        "error":          None,
    }


def page_tomorrow_signal(prices, meta):
    """
    Tomorrow's Signal page — ARIMA-GARCH + Kalman applied to MASI20 directly
    and aggregated through the MCMC hedge portfolio.
    """
    st.title("🎯 Tomorrow's Signal — ARIMA-GARCH + Kalman Filter")
    st.markdown(
        "Probabilité directionnelle pour la prochaine séance MASI20. "
        "Deux modèles classiques (ARIMA-GARCH et filtre de Kalman) appliqués "
        "(a) directement sur l'indice MASI20 et (b) aux composants du portefeuille "
        "MCMC, puis agrégés par les poids du portefeuille de couverture."
    )

    # ── Dependency check ────────────────────────────────────────────────────
    missing = []
    try:
        import statsmodels  # noqa
    except ImportError:
        missing.append("statsmodels")
    try:
        import arch  # noqa
    except ImportError:
        missing.append("arch")
    try:
        import filterpy  # noqa
    except ImportError:
        missing.append("filterpy")

    if missing:
        st.error(
            f"❌ Packages manquants: `{', '.join(missing)}`\n\n"
            f"Installez via :\n```\npip install {' '.join(missing)}\n```"
        )
        return

    # ── Data sanity ─────────────────────────────────────────────────────────
    if prices is None or "MASI20" not in prices.columns:
        st.error("❌ Pas de série MASI20. Ajoutez `MASI20.xlsx` dans `data/`.")
        return

    masi = prices["MASI20"].dropna()
    if len(masi) < 280:
        st.warning(
            f"⚠️ Seulement {len(masi)} jours de données MASI20. "
            f"L'ARIMA-GARCH nécessite ≥280 jours pour fonctionner."
        )
        return

    # ── Parameters panel ────────────────────────────────────────────────────
    col_params, col_main = st.columns([1, 3])

    with col_params:
        st.subheader("⚙️ Paramètres")
        arima_window = st.number_input(
            "Fenêtre ARIMA-GARCH (jours)", min_value=120, max_value=500,
            value=250, step=10,
            help="Taille de la fenêtre glissante pour le ré-ajustement."
        )
        arima_refit = st.number_input(
            "Ré-ajustement tous les N jours", min_value=1, max_value=60,
            value=20, step=1,
            help="Plus petit = plus précis mais plus lent."
        )
        st.divider()

        # Pick which signals to compute
        st.markdown("**Signaux à calculer**")
        do_index_arima  = st.checkbox("ARIMA-GARCH sur MASI20",   value=True)
        do_index_kalman = st.checkbox("Kalman sur MASI20",          value=True)
        do_portfolio    = st.checkbox(
            "Agrégation portefeuille MCMC",
            value=True,
            help="Applique les deux modèles à chaque composant de la couverture "
                 "MCMC puis les pondère par les poids du portefeuille."
        )

        st.divider()
        compute_btn = st.button("🔄 Calculer le signal",
                                 type="primary", use_container_width=True)

    # ── Main area ───────────────────────────────────────────────────────────
    with col_main:

        # Load latest MCMC portfolio
        latest    = load_latest()
        mcmc_w    = latest["bayes"]["weights"] if latest else {}
        lasso_w   = latest["lasso"]["weights"] if latest else {}

        if do_portfolio and not mcmc_w:
            st.info(
                "ℹ️ Aucun portefeuille MCMC disponible. Lancez un rééquilibrage "
                "dans l'onglet **⚙️ Rééquilibrage** pour générer les poids Bayes "
                "qui seront utilisés ici."
            )

        if not compute_btn:
            # Show last MASI20 stats while idle
            st.subheader("📈 Aperçu MASI20 récent")
            last_close = float(masi.iloc[-1])
            log_rets   = np.log(masi / masi.shift(1)).dropna()
            up_rate    = (log_rets > 0).mean() * 100

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Dernière clôture",    f"{last_close:,.2f}")
            c2.metric("Jours de données",    f"{len(masi):,}")
            c3.metric("Volatilité annualisée", f"{log_rets.std()*np.sqrt(252)*100:.2f}%")
            c4.metric("Taux historique ↑",   f"{up_rate:.1f}%")

            st.caption(
                "ℹ️ Cliquez **Calculer le signal** pour exécuter les deux modèles. "
                "Le ARIMA-GARCH glissant prend environ 30–60 secondes."
            )
            return

        # ── Compute everything ───────────────────────────────────────────────
        ret_masi = np.log(masi / masi.shift(1)).dropna()

        # 1. ARIMA-GARCH on MASI20 index directly
        res_arima_idx = None
        if do_index_arima:
            with st.spinner("ARIMA-GARCH glissant sur MASI20 (≈30-60s)…"):
                res_arima_idx = _arima_garch_next_day_proba(
                    ret_masi,
                    window=int(arima_window),
                    refit_every=int(arima_refit),
                )
            if res_arima_idx.get("error"):
                st.error(f"ARIMA-GARCH error: {res_arima_idx['error']}")
                res_arima_idx = None

        # 2. Kalman on MASI20 index directly
        res_kalman_idx = None
        if do_index_kalman:
            with st.spinner("Filtre de Kalman sur MASI20…"):
                res_kalman_idx = _kalman_next_day_proba(masi)
            if res_kalman_idx.get("error"):
                st.error(f"Kalman error: {res_kalman_idx['error']}")
                res_kalman_idx = None

        # 3. Portfolio aggregation
        res_portfolio = None
        if do_portfolio and mcmc_w:
            with st.spinner(
                f"Application des modèles aux {len(mcmc_w)} composants MCMC…"
            ):
                res_portfolio = _portfolio_aggregated_signal(
                    prices, mcmc_w,
                    use_arima=do_index_arima,
                    use_kalman=do_index_kalman,
                    arima_window=int(arima_window),
                    arima_refit_every=int(arima_refit),
                )

        # ── Headline KPI strip ───────────────────────────────────────────────
        st.subheader("📊 Signal pour la prochaine séance")

        # Combined headline number (50% index ARIMA + 50% index Kalman)
        # Mirrors the meta-learner from the research notebooks.
        idx_signals = []
        if res_arima_idx  and res_arima_idx.get("proba")  is not None:
            idx_signals.append(res_arima_idx["proba"])
        if res_kalman_idx and res_kalman_idx.get("proba") is not None:
            idx_signals.append(res_kalman_idx["proba"])
        p_index_combined = float(np.mean(idx_signals)) if idx_signals else None

        # Threshold = rolling base rate of up-days
        recent_up_rate = float((ret_masi.iloc[-252:] > 0).mean()) \
                         if len(ret_masi) >= 252 else 0.5

        k1, k2, k3, k4 = st.columns(4)

        if res_arima_idx and res_arima_idx.get("proba") is not None:
            p = res_arima_idx["proba"]
            k1.metric(
                "ARIMA-GARCH P(↑)",
                f"{p*100:.2f}%",
                f"{'↑ Haussier' if p > recent_up_rate else '↓ Baissier'}",
            )
        else:
            k1.metric("ARIMA-GARCH P(↑)", "—")

        if res_kalman_idx and res_kalman_idx.get("proba") is not None:
            p = res_kalman_idx["proba"]
            k2.metric(
                "Kalman P(↑)",
                f"{p*100:.2f}%",
                f"{'↑ Haussier' if p > recent_up_rate else '↓ Baissier'}",
            )
        else:
            k2.metric("Kalman P(↑)", "—")

        if p_index_combined is not None:
            k3.metric(
                "Index combiné (moy.)",
                f"{p_index_combined*100:.2f}%",
                f"{'↑' if p_index_combined > recent_up_rate else '↓'} "
                f"vs seuil {recent_up_rate*100:.1f}%",
            )
        else:
            k3.metric("Index combiné", "—")

        if res_portfolio and res_portfolio.get("combined_proba") is not None:
            p = res_portfolio["combined_proba"]
            k4.metric(
                "Portefeuille MCMC P(↑)",
                f"{p*100:.2f}%",
                f"{'↑' if p > recent_up_rate else '↓'} "
                f"({len([r for r in res_portfolio['stocks'] if r['Note']=='OK'])} stocks)",
            )
        else:
            k4.metric("Portefeuille MCMC", "—")

        # ── Decision banner ──────────────────────────────────────────────────
        # If both index models AND the portfolio model agree, the signal is strong.
        votes = []
        if p_index_combined is not None:
            votes.append(("Index", p_index_combined > recent_up_rate))
        if res_portfolio and res_portfolio.get("combined_proba") is not None:
            votes.append(("Portfolio", res_portfolio["combined_proba"] > recent_up_rate))

        if len(votes) >= 1:
            up_votes = sum(1 for _, v in votes if v)
            if up_votes == len(votes) and len(votes) >= 2:
                st.success(
                    f"✅ **Signal haussier confirmé** — les {len(votes)} approches "
                    f"convergent vers une hausse (vs seuil {recent_up_rate*100:.1f}%)."
                )
            elif up_votes == 0 and len(votes) >= 2:
                st.error(
                    f"🔻 **Signal baissier confirmé** — les {len(votes)} approches "
                    f"convergent vers une baisse (vs seuil {recent_up_rate*100:.1f}%)."
                )
            elif len(votes) >= 2:
                st.warning(
                    "⚠️ **Signaux divergents** — un modèle penche haussier, l'autre baissier. "
                    "Position prudente recommandée (réduction de l'inventaire asymétrique)."
                )
            else:
                tag = "haussier" if votes[0][1] else "baissier"
                st.info(f"ℹ️ Signal {tag} ({votes[0][0]} uniquement disponible).")

        st.divider()

        # ── Model details ────────────────────────────────────────────────────
        tab_idx, tab_pf, tab_hist = st.tabs([
            "📐 Modèles sur MASI20",
            "📊 Agrégation portefeuille MCMC",
            "📜 Historique de probabilités",
        ])

        # ── Tab: Index models detail ─────────────────────────────────────────
        with tab_idx:
            cc1, cc2 = st.columns(2)

            with cc1:
                st.markdown("**ARIMA(1,0,1)-GARCH(1,1) sur MASI20**")
                if res_arima_idx and res_arima_idx.get("proba") is not None:
                    mu_pct    = res_arima_idx["mu"] * 100
                    sigma_pct = res_arima_idx["sigma"] * 100
                    st.markdown(f"""
| Paramètre | Valeur |
|---|---|
| μ̂ (rendement attendu) | **{mu_pct:+.4f}%** |
| σ̂ (volatilité conditionnelle) | **{sigma_pct:.4f}%** |
| z = μ̂/σ̂ | **{res_arima_idx['z']:+.3f}** |
| P(↑) = Φ(z) | **{res_arima_idx['proba']*100:.2f}%** |
| Forecasts valides | {res_arima_idx['n_valid']} |
| Fenêtre glissante | {arima_window} jours |
| Ré-ajustement | tous les {arima_refit} jours |
""")
                else:
                    st.info("Non calculé ou non disponible.")

            with cc2:
                st.markdown("**Filtre de Kalman 2D sur MASI20**")
                if res_kalman_idx and res_kalman_idx.get("proba") is not None:
                    st.markdown(f"""
| Paramètre | Valeur |
|---|---|
| vélocité log-prix | **{res_kalman_idx['velocity']*100:+.5f}%** |
| std postérieur | **{res_kalman_idx['velocity_std']*100:.5f}%** |
| z = v / σ_v | **{res_kalman_idx['z']:+.3f}** |
| P(↑) = sigmoid(z) | **{res_kalman_idx['proba']*100:.2f}%** |
| Observations | {len(masi)} jours |
""")
                else:
                    st.info("Non calculé ou non disponible.")

            # ── Combined-probability plot vs realised direction ──────────────
            if res_arima_idx and res_arima_idx.get("history"):
                st.divider()
                st.markdown("**Historique des probabilités ARIMA-GARCH**")
                hist_df = pd.DataFrame(res_arima_idx["history"])
                hist_df["date"] = pd.to_datetime(hist_df["date"])

                # Tag realised direction for the same days
                realised = (masi / masi.shift(1)).reindex(hist_df["date"]) - 1
                hist_df["realised_up"] = (realised.values > 0).astype(float)

                # Last 100 days only
                tail = hist_df.tail(100)
                fig_h = go.Figure()
                fig_h.add_trace(go.Scatter(
                    x=tail["date"], y=tail["proba"] * 100,
                    name="P(↑) prédite", mode="lines",
                    line=dict(color="#C8A951", width=2),
                ))
                fig_h.add_trace(go.Scatter(
                    x=tail["date"], y=tail["realised_up"] * 100,
                    name="Réalisé (1=↑, 0=↓)", mode="markers",
                    marker=dict(
                        color=["#22c55e" if v > 0.5 else "#ef4444"
                               for v in tail["realised_up"]],
                        size=6, opacity=0.7,
                    ),
                ))
                fig_h.add_hline(y=50, line_dash="dash", line_color="#666",
                                annotation_text="Seuil 50%")
                fig_h.update_layout(
                    template="plotly_dark", height=320,
                    yaxis_title="P(↑) %", xaxis_title="",
                    legend=dict(orientation="h", y=-0.25),
                    margin=dict(t=10, b=50),
                )
                st.plotly_chart(fig_h, use_container_width=True)

                # Honest backtest score on the historical window
                n_pred   = len(hist_df)
                n_up     = int(hist_df["realised_up"].sum())
                base_rt  = n_up / n_pred if n_pred else 0.5
                hist_df["pred_up"] = (hist_df["proba"] > base_rt).astype(int)
                hits     = (hist_df["pred_up"] == hist_df["realised_up"]).sum()
                accuracy = hits / n_pred if n_pred else 0.0
                st.caption(
                    f"📊 Hit-rate historique ARIMA-GARCH (sur {n_pred} prévisions, "
                    f"seuil = {base_rt*100:.1f}% taux de hausse) : **{accuracy*100:.1f}%**"
                )

        # ── Tab: Portfolio aggregation ───────────────────────────────────────
        with tab_pf:
            if not res_portfolio:
                st.info(
                    "Sélectionnez **Agrégation portefeuille MCMC** dans les paramètres "
                    "et lancez un rééquilibrage Bayes au préalable."
                )
            else:
                stocks = res_portfolio.get("stocks", [])
                if not stocks:
                    st.warning("Aucun composant analysé.")
                else:
                    st.markdown(
                        f"**Composants MCMC analysés : {len(stocks)}** — "
                        "les modèles sont appliqués à chaque action puis agrégés "
                        "par les poids du portefeuille de couverture."
                    )

                    df_stocks = pd.DataFrame(stocks)
                    df_stocks["Société"] = df_stocks["Ticker"].map(TICKER_NAMES)
                    df_stocks = df_stocks[
                        ["Ticker", "Société", "Poids (%)",
                         "ARIMA-GARCH P(↑)", "Kalman P(↑)", "Note"]
                    ]
                    st.dataframe(df_stocks, hide_index=True, use_container_width=True)

                    cc1, cc2, cc3 = st.columns(3)
                    if res_portfolio.get("arima_proba") is not None:
                        p = res_portfolio["arima_proba"] * 100
                        cc1.metric("ARIMA-GARCH (pondéré)", f"{p:.2f}%")
                    if res_portfolio.get("kalman_proba") is not None:
                        p = res_portfolio["kalman_proba"] * 100
                        cc2.metric("Kalman (pondéré)", f"{p:.2f}%")
                    if res_portfolio.get("combined_proba") is not None:
                        p = res_portfolio["combined_proba"] * 100
                        cc3.metric("Combiné (moy.)", f"{p:.2f}%")

                    st.caption(
                        "ℹ️ L'agrégation par les poids du portefeuille MCMC bénéficie de deux "
                        "avantages : les pré-filtres BNS / Amihud du MCMC ont déjà retiré les "
                        "actions illiquides ou erratiques, et la combinaison de 8–12 modèles "
                        "indépendants réduit le bruit idiosyncratique par rapport à un seul "
                        "modèle sur l'indice."
                    )

        # ── Tab: History plots ───────────────────────────────────────────────
        with tab_hist:
            st.markdown("**Comparaison ARIMA-GARCH vs Kalman sur les 200 derniers jours**")

            if (res_arima_idx and res_arima_idx.get("history")) and \
               (res_kalman_idx and res_kalman_idx.get("history")):

                arima_df  = pd.DataFrame(res_arima_idx["history"])
                arima_df["date"] = pd.to_datetime(arima_df["date"])
                kalman_df = pd.DataFrame(res_kalman_idx["history"])
                kalman_df["date"] = pd.to_datetime(kalman_df["date"])

                merged = arima_df[["date", "proba"]].rename(
                    columns={"proba": "p_arima"}
                ).merge(
                    kalman_df[["date", "proba"]].rename(columns={"proba": "p_kalman"}),
                    on="date", how="inner"
                )
                merged = merged.tail(200)

                fig_c = go.Figure()
                fig_c.add_trace(go.Scatter(
                    x=merged["date"], y=merged["p_arima"] * 100,
                    name="ARIMA-GARCH", mode="lines",
                    line=dict(color="#2196F3", width=1.8),
                ))
                fig_c.add_trace(go.Scatter(
                    x=merged["date"], y=merged["p_kalman"] * 100,
                    name="Kalman", mode="lines",
                    line=dict(color="#FF5722", width=1.8),
                ))
                fig_c.add_hline(y=50, line_dash="dot", line_color="#666")
                fig_c.update_layout(
                    template="plotly_dark", height=380,
                    yaxis_title="P(↑) %", xaxis_title="",
                    legend=dict(orientation="h", y=-0.2),
                    margin=dict(t=10, b=50),
                )
                st.plotly_chart(fig_c, use_container_width=True)

                # Correlation between the two signals
                corr = float(merged[["p_arima", "p_kalman"]].corr().iloc[0, 1])
                st.caption(
                    f"📊 Corrélation des deux signaux sur la fenêtre affichée : **{corr:+.3f}**. "
                    "Une faible corrélation est bénéfique : les modèles capturent des aspects "
                    "différents du marché et leur moyenne est plus stable que chacun seul."
                )
            else:
                st.info("Les deux modèles doivent être calculés pour afficher la comparaison.")

        # ── Methodology expander ─────────────────────────────────────────────
        with st.expander("📖 Méthodologie & formules"):
            st.markdown(r"""
**1. ARIMA(1,0,1)-GARCH(1,1) glissant**

Sur une fenêtre mobile de $W$ jours (par défaut 250), ré-ajustée tous les $N$ jours :

$$
r_t = \phi_1 r_{t-1} + \theta_1 \varepsilon_{t-1} + \varepsilon_t, \qquad
h_t = \gamma_0 + \delta_1 h_{t-1} + \gamma_1 u_{t-1}^2
$$

La probabilité directionnelle du jour suivant est obtenue via :

$$
P(\text{↑}) = \Phi\!\left(\dfrac{\hat{\mu}_{t+1}}{\hat{\sigma}_{t+1}}\right)
$$

où $\Phi$ est la fonction de répartition normale standard.

**2. Filtre de Kalman 2D sur log-prix**

État latent $\theta_t = (\ell_t, v_t)^\top$ avec $\ell_t$ le niveau log-prix et
$v_t$ la vélocité.  Équations :

$$
\theta_t = F\,\theta_{t-1} + w_t, \qquad
y_t = H^\top \theta_t + v_t
$$

avec $F=\begin{pmatrix}1&1\\0&1\end{pmatrix}$, $H=(1,0)^\top$ et bruits gaussiens.

Probabilité directionnelle :

$$
P(\text{↑}) = \sigma\!\left(\dfrac{\hat{v}_t}{\sqrt{P_{v,t}}}\right)
$$

où $\sigma$ est la fonction sigmoïde.

**3. Agrégation portefeuille MCMC**

Plutôt que d'appliquer les modèles uniquement sur la série MASI20, on les exécute
sur chaque composant du portefeuille MCMC (pré-filtré pour la liquidité et les
sauts BNS) puis on agrège :

$$
P_\text{ptf}(\text{↑}) = \sum_i w_i \cdot P_i(\text{↑})
$$

Cela apporte deux avantages :

- **Diversification du modèle** : la moyenne de 8–12 modèles indépendants réduit
  la variance des prédictions.
- **Cohérence avec le book de couverture** : le signal reflète directement le
  portefeuille que la table tient effectivement.

**4. Décision combinée**

Lorsque les deux approches (modèles sur l'indice + agrégation portefeuille)
convergent vers le même côté du seuil (taux de hausse historique sur 252 jours),
le signal est considéré comme robuste.  Sinon, recommandation de prudence.

**5. Limites honnêtes**

- Le marché MASI20 a un horizon de prévisibilité limité (≈53–55 % de précision
  directionnelle dans les régimes baissiers, autour du hasard dans les régimes
  haussiers — c'est la limite de prévisibilité d'un marché frontière).
- Le P(↑) ne doit jamais être interprété comme une certitude, mais comme un
  ajustement d'asymétrie pour les quotes (skew) du market making.
- En présence de signaux divergents, la position prudente est de réduire
  l'inventaire asymétrique plutôt que de prendre une position directionnelle
  forte.
""")
          
def main():
    st.set_page_config(
        page_title="MASI20 Hedge Platform",
        page_icon="🇲🇦",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    st.markdown("""
    <style>
    .stApp { background:#0d1117; color:#c9d1d9; }
    h1,h2,h3 { color:#C8A951 !important; }
    .stButton>button { background:#C8A951; color:#0d1117; font-weight:700;
                       border:none; border-radius:6px; }
    .stButton>button:hover { background:#d4b04a; }
    div[data-testid="stSidebar"] { background:#161b22; }
    .stMetric { background:#161b22; border-radius:8px; padding:10px;
                border:1px solid #30363d; }
    </style>""", unsafe_allow_html=True)

    # ── Sidebar ──────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown(f"## 🇲🇦 MASI20 Hedge")
        st.caption("Omar Bouaouina")
        st.divider()

        page = st.radio("Navigation", [
            "📊 Tableau de Bord",
            "🤖 Scraper BVC",
            "⚙️ Rééquilibrage",
            "🛡️ Calculateur Couverture",
            "📂 Suivi Portefeuilles",
            "📐 Pricer Futures",
            "🎯 Tomorrow's Signal",
            "💧 Liquidité WAL",
        ])
        st.divider()

        data_dir_input = st.text_input("📁 Dossier données", str(DATA_DIR))
        if st.button("🔄 Recharger données"):
            st.cache_data.clear()
            st.rerun()

        st.divider()

    # ── Load data ─────────────────────────────────────────────────────────────
    with st.spinner("Chargement…"):
        prices, volumes, meta = load_all_data(data_dir_input)

    if prices is None:
        st.error(f"""
**Aucune donnée dans `{data_dir_input}/`**

Placez vos fichiers Excel dans ce dossier :
- `ATW.xlsx`, `IAM.xlsx`, ... (colonnes : Séance, Dernier Cours, Volume des échanges, ...)
- `MASI20.xlsx` (colonnes : Séance, Valeur)

Ou utilisez le **Scraper BVC** pour télécharger les données.
""")
        if page == "🤖 Scraper BVC":
            page_scraper({})
        return

    # ── Route ─────────────────────────────────────────────────────────────────
    if page == "📊 Tableau de Bord":
        page_dashboard(prices, volumes, meta)
    elif page == "🤖 Scraper BVC":
        page_scraper(meta)
    elif page == "⚙️ Rééquilibrage":
        page_rebalance(prices, volumes)
    elif page == "🛡️ Calculateur Couverture":
        page_hedge(prices, meta)
    elif page == "📂 Suivi Portefeuilles":
        page_portfolio_tracking(prices, meta)
    elif page == "📐 Pricer Futures":
        page_pricer(prices, meta)
    elif page == "🎯 Tomorrow's Signal":      # ← ADD THESE 2 LINES
        page_tomorrow_signal(prices, meta)  
    elif page == "💧 Liquidité WAL":
        page_liquidity()


if __name__ == "__main__":
    main()
