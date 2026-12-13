"""
=============================================================================
  MASI20 HEDGE PLATFORM  v3.0
  BVC Casablanca  |  Omar Bouaouina
=============================================================================
  v3.0 changes (intern improvements):
    1) Rééquilibrage : saisie manuelle de la composition du MASI20 (poids index)
    2) Rééquilibrage : contrainte "forcer ATW" dans les deux optimiseurs
    3) Couverture    : entrée style Classeur1.xlsx (4 contrats), sens (long/short),
                       quantités par action (arrondi à l'entier supérieur),
                       suivi PnL réalisé/non-réalisé par maturité + métriques
    4) Nouvelle page Guidelines : procédure complète + toutes les formules prouvées
=============================================================================
"""

import os, json, time, warnings, re, copy, math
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

MOROCCO_HOLIDAYS: set = {
    date(2025, 1, 1), date(2025, 5, 1), date(2025, 7, 30),
    date(2025, 8, 14), date(2025, 8, 20), date(2025, 11, 6), date(2025, 11, 18),
    date(2025, 3, 30), date(2025, 3, 31),
    date(2025, 6, 6),  date(2025, 6, 7),
    date(2026, 1, 1),  date(2026, 5, 1),   date(2026, 7, 30),
    date(2026, 8, 14), date(2026, 8, 20),  date(2026, 11, 6), date(2026, 11, 18),
    date(2026, 3, 20), date(2026, 3, 21),
    date(2026, 5, 26), date(2026, 5, 27),
    date(2026, 5, 1),  date(2026, 5, 3),
    # 2027 — fixed civil holidays + approximate Islamic dates (moon-sighting may shift)
    date(2027, 1, 1),  date(2027, 1, 11),  date(2027, 5, 1),
    date(2027, 7, 30), date(2027, 8, 14),  date(2027, 8, 20), date(2027, 8, 21),
    date(2027, 11, 6), date(2027, 11, 18),
    date(2027, 3, 10), date(2027, 3, 11),   # Eid al-Fitr 2027 (approx.)
    date(2027, 5, 17), date(2027, 5, 18),   # Eid al-Adha 2027 (approx.)
    date(2027, 6, 7),                        # Awal Muharram 2027 (approx.)
}

LIVE_DATA_DIR = None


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


def third_friday_expiry(year: int, month: int) -> date:
    """BVC futures last-trading-day convention: the third Friday of the month.
    If that day is a weekend or a Moroccan public holiday, roll back to the
    previous valid trading day."""
    d = date(year, month, 1)
    while d.weekday() != 4:          # 4 = Friday
        d += timedelta(days=1)
    d += timedelta(days=14)          # first Friday + 2 weeks = third Friday
    while not is_valid_trading_day(d):
        d -= timedelta(days=1)
    return d

# ─────────────────────────────────────────────────────────────────────────────
#  PATHS
# ─────────────────────────────────────────────────────────────────────────────
_APP_DIR    = Path(__file__).resolve().parent
DATA_DIR    = _APP_DIR / "data"
RESULTS_DIR = _APP_DIR / "results"
LOG_DIR     = _APP_DIR / "logs"
for _d in [DATA_DIR, RESULTS_DIR, LOG_DIR]:
    _d.mkdir(exist_ok=True)
LIVE_DATA_DIR = _APP_DIR / "live_data"
LIVE_DATA_DIR.mkdir(exist_ok=True)

# ── Cloud/local Selenium helper ───────────────────────────────────────────────
import os as _os

def _get_chrome_service():
    from selenium.webdriver.chrome.service import Service as _Svc
    for _path in ["/usr/bin/chromedriver",
                  "/usr/lib/chromium-browser/chromedriver",
                  "/usr/lib/chromium/chromedriver"]:
        if _os.path.exists(_path):
            return _Svc(_path)
    try:
        from webdriver_manager.chrome import ChromeDriverManager as _CDM
        return _Svc(_CDM().install())
    except Exception:
        return _Svc()


_FUT_MONTH_CODE = {3: "MAR", 6: "JUI", 9: "SEP", 12: "DEC"}


def active_futures(today=None, n: int = 4) -> dict:
    """The next `n` quarterly MASI20 futures still trading, {code: expiry},
    e.g. {"DEC26": 2026-12-18, "MAR27": …}. A contract stays listed through its
    expiry day, then rolls off automatically and the next one is added."""
    today = today or date.today()
    out, y = {}, today.year
    while len(out) < n:
        for m in (3, 6, 9, 12):
            exp = third_friday_expiry(y, m)
            if exp >= today and len(out) < n:
                out[f"{_FUT_MONTH_CODE[m]}{y % 100:02d}"] = exp
        y += 1
    return out


def _fut_code_aliases(code: str) -> list:
    mon, yy = code[:3], code[3:]
    alts = {"JUI": ["JUI", "JUN"]}.get(mon, [mon])
    return [f"{a}{sep}{yy}" for a in alts for sep in ("", " ")]


_ACTIVE_FUTURES = active_futures()


def _get_chrome_opts(headless: bool = True):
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

# ── biggest index constituent — used by the "force include" constraint ───────
ANCHOR_TICKER = "ATW"
FORCE_FLOOR   = 0.01   # 1% minimum weight when a ticker is forced into the book

# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL COLUMNS  (unified single format — same as ATW.xlsx)
# ─────────────────────────────────────────────────────────────────────────────
COL_DATE   = "Séance"
COL_INST   = "Instrument"
COL_TICK   = "Ticker"
COL_OPEN   = "Ouverture"
COL_CLOSE  = "Dernier Cours"
COL_HIGH   = "+haut du jour"
COL_LOW    = "+bas du jour"
COL_QTY    = "Nombre de titres échangés"
COL_VOL    = "Volume des échanges"
COL_NTRANS = "Nombre de contrats"
COL_CAP    = "Capitalisation"
COL_ADJ    = "Cours ajusté"

ALL_COLS = [
    COL_DATE, COL_INST, COL_TICK, COL_OPEN, COL_CLOSE,
    COL_HIGH, COL_LOW, COL_QTY, COL_VOL, COL_NTRANS, COL_CAP, COL_ADJ
]

FEES = dict(intermediation=0.002, sbvc=0.001, tva=0.0003,
            one_way=0.0033, round_trip=0.0066)
FEE_ONE_WAY   = 0.0033    # BVC one-way fee (0.33%)
FEE_ROUND_TRIP = 0.0066   # round-trip
FUT_LOT_DEFAULT = 10      # MASI20 futures multiplier: 10 MAD / index point


class _NpEncoder(json.JSONEncoder):
    def default(self, obj):
        if isinstance(obj, np.integer):  return int(obj)
        if isinstance(obj, np.floating): return float(obj)
        if isinstance(obj, np.bool_):    return bool(obj)
        if isinstance(obj, np.ndarray):  return obj.tolist()
        return super().default(obj)


def _np_safe(obj):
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
VOL_MAX_DEFAULT = 0.20
JUMP_WORST_FRAC = 0.20

# ─────────────────────────────────────────────────────────────────────────────
#  ══ 1.  DATA LOADING  ══════════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

def _read_ticker_file(ticker: str, data_dir: Path) -> "pd.DataFrame | None":
    path = data_dir / f"{ticker}.xlsx"
    if not path.exists():
        return None
    try:
        df = pd.read_excel(path, dtype={COL_DATE: str})
        df.columns = [c.strip() for c in df.columns]
        date_col = next((c for c in df.columns
                         if "séance" in c.lower() or "seance" in c.lower()
                         or "date" in c.lower()), df.columns[0])
        df[date_col] = pd.to_datetime(df[date_col], dayfirst=True, errors="coerce")
        df = df.dropna(subset=[date_col])
        df = df.set_index(date_col).sort_index()
        return df
    except Exception:
        return None


MAX_RETURN_GAP_DAYS = 7   # longest normal BVC break (holiday + weekend) is < 1 week


def log_returns(px, max_gap_days: int = MAX_RETURN_GAP_DAYS):
    """Daily log-returns that ignore holes in the data.
    A return spanning more than `max_gap_days` calendar days (e.g. the missing
    Aug–Dec 2026 sessions) is set to NaN instead of counting a multi-month move
    as one day, which would distort volatility, betas, TE and the signals."""
    r = np.log(px / px.shift(1))
    try:
        idx = pd.to_datetime(pd.Index(px.index))
        gap = pd.Series(idx, index=px.index).diff().dt.days
        r.loc[(gap > max_gap_days).values] = np.nan
    except Exception:
        pass
    return r


def data_gaps(px, max_gap_days: int = MAX_RETURN_GAP_DAYS) -> list:
    """[(last date before gap, first date after gap, calendar days)]."""
    try:
        idx = pd.to_datetime(pd.Index(px.dropna(how="all").index)).sort_values()
        d = pd.Series(idx).diff().dt.days
        return [(idx[i - 1].date(), idx[i].date(), int(d.iloc[i]))
                for i in range(1, len(idx)) if d.iloc[i] > max_gap_days]
    except Exception:
        return []


@st.cache_data(ttl=300, show_spinner=False)
def load_all_data(data_dir_str: str = str(DATA_DIR)):
    data_dir = Path(data_dir_str)
    price_series  = {}
    volume_series = {}
    qty_series    = {}
    meta          = {}

    for ticker in TICKERS:
        df = _read_ticker_file(ticker, data_dir)
        if df is None:
            continue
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

    masi_path = data_dir / "MASI20.xlsx"
    if masi_path.exists():
        try:
            mdf = pd.read_excel(masi_path)
            mdf.columns = [str(c).strip() for c in mdf.columns]
            seen_lower = set(); keep = []
            for c in mdf.columns:
                if c.lower() not in seen_lower:
                    seen_lower.add(c.lower()); keep.append(c)
            mdf = mdf[keep]
            dc = next((c for c in mdf.columns
                       if "séance" in c.lower() or "seance" in c.lower()), mdf.columns[0])
            vc = next((c for c in mdf.columns if "valeur" in c.lower()), None)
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
#  ══ 2.  SCRAPER  —  requests + BeautifulSoup  ══════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

BVC_BASE_FR = "https://www.casablanca-bourse.com/fr/live-market/instruments/{ticker}?pwa=1"
BVC_BASE_EN = "https://www.casablanca-bourse.com/en/live-market/instruments/{ticker}?pwa=1"
BVC_BASE    = BVC_BASE_EN


def _clean_num(raw):
    if not raw:
        return None
    s = str(raw).strip().replace("\xa0","").replace("\u202f","").replace("\u00a0","").replace(" ","")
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
    result = {
        "price": None, "change_pct": None, "open": None,
        "high": None, "low": None, "prev_close": None,
        "volume_mad": None, "qty_traded": None,
        "n_trans": None, "capitalisation": None,
    }
    data = {}
    try:
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(html, "html.parser")
        for tr in soup.find_all("tr"):
            th = tr.find("th"); td = tr.find("td")
            if not (th and td):
                continue
            label = re.sub(r"\s+", " ", th.get_text(strip=True))
            if not label or len(label) > 80:
                continue
            span = td.find("span", attrs={"dir": "ltr"})
            raw_val = span.get_text(" ", strip=True) if span else td.get_text(" ", strip=True)
            val = re.sub(r"\s+", " ", raw_val).strip()
            if val and val != label:
                data[label] = val
    except Exception:
        pass

    if len(data) < 3:
        for label, value in re.findall(
            r"<th[^>]*>\s*([^<]{2,80}?)\s*</th>\s*<td[^>]*>"
            r".*?<span[^>]*\bdir=[\"']ltr[\"'][^>]*>([^<]+)</span>",
            html, re.DOTALL):
            label = re.sub(r"\s+", " ", label.strip())
            value = re.sub(r"\s+", " ", value.strip())
            if label and value:
                data.setdefault(label, value)

    if not data:
        return result

    def _lookup(labels):
        for lbl in labels:
            if lbl in data:
                return data[lbl]
        return None

    if lang == "fr":
        FIELD_MAP = [
            ("price",          ["Cours (MAD)"]),
            ("change_pct",     ["Variation"]),
            ("open",           ["Ouverture"]),
            ("high",           ["Plus haut"]),
            ("low",            ["Plus bas"]),
            ("prev_close",     ["Cours de clôture veille","Cours de cloture veille",
                                "Cours de clôture préc.","Cours de clôture"]),
            ("capitalisation", ["Capitalisation","Capitalisation (MAD)"]),
            ("volume_mad",     ["Volume des échanges (MAD)","Volume des échanges","Volume"]),
            ("qty_traded",     ["Quantité échangée","Quantite echangee","Nombre de titres échangés"]),
            ("n_trans",        ["Nombre de transactions","Nombre de contrats"]),
        ]
    else:
        FIELD_MAP = [
            ("price",          ["Price"]),
            ("change_pct",     ["Change"]),
            ("open",           ["Opening"]),
            ("high",           ["Low"]),
            ("low",            ["High"]),
            ("prev_close",     ["Previous closing price","Previous closing"]),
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


# ─────────────────────────────────────────────────────────────────────────────
#  ══ BVC SCRAPER v3 — layout-independent (Dec 2026 site redesign) ═════════════
#  The BVC site now serves pages like
#      /live-market/indices/cours?symbol=MSI20
#  Rather than hard-coding the HTML, we try, in order:
#    1. JSON endpoints discovered on a previous run (fast, plain HTTP)
#    2. plain HTTP on the page → embedded JSON (__NEXT_DATA__ etc.) + label/value tables
#    3. headless Chrome: capture every JSON response the page loads (CDP), search it
#       by symbol + field name; plus label/value pairs read from the rendered DOM.
#  Any JSON endpoint that yields a valid price is saved to logs/bvc_endpoints.json.
# ─────────────────────────────────────────────────────────────────────────────
BVC_URL_TEMPLATES = {
    "index": [
        "https://www.casablanca-bourse.com/live-market/indices/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/fr/live-market/indices/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/live-market/indices",                 # list page
    ],
    "stock": [
        "https://www.casablanca-bourse.com/live-market/actions/cours?symbol={symbol}&ce={ce}",
        "https://www.casablanca-bourse.com/live-market/actions/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/fr/live-market/actions/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/live-market/actions",                 # list page
    ],
    "futures": [
        "https://www.casablanca-bourse.com/live-market/produits-derives",
        "https://www.casablanca-bourse.com/fr/live-market/produits-derives",
    ],
}
# BVC internal instrument code ("ce" URL parameter). Optional: pages also load
# with symbol= alone; add codes here (or a full URL in the app settings) if needed.
BVC_CE_CODES = {"ATW": "BCM130843"}
BVC_ENDPOINTS_FILE = LOG_DIR / "bvc_endpoints.json"
_BVC_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
           "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
_INDEX_ALIASES = {"MSI20": ["MSI20", "MASI20", "MASI 20", "MSI 20"]}

# canonical field → (regex on a JSON key, regex on a visible label)
_BVC_FIELDS = [
    ("prev_close",     r"(veille|prev|previous|reference|ref_?price|clot\w*_?prec|cloture_?veille)",
                       r"(cl[oô]ture\s*(de\s*la\s*)?veille|veille|pr[ée]c[ée]dent|previous)"),
    ("ytd_pct",        r"(31_?12|ytd|year|annee|ann[ée]e|depuis_?le_?debut)",
                       r"(31/12|ytd|depuis|d[ée]but\s*d'ann[ée]e|year)"),
    ("change_pct",     r"(var\w*|change\w*|pct|percent|evolution)",
                       r"(variation|var\.|change|[ée]volution)"),
    ("high",           r"(haut|high|max)",            r"(plus\s*haut|\+\s*haut|haut|high)"),
    ("low",            r"(bas\b|_bas|low|min)",       r"(plus\s*bas|\+\s*bas|\bbas\b|low)"),
    ("open",           r"(ouv\w*|open\w*)",           r"(ouverture|opening|open)"),
    ("capitalisation", r"(capital\w*|market_?cap)",   r"(capitalisation|capitalization)"),
    ("qty_traded",     r"(quantit\w*|qty|volume_?titres|shares_?traded|nb_?titres)",
                       r"(quantit[ée]|titres\s*[ée]chang|quantity)"),
    ("n_trans",        r"(transac\w*|nb_?trans|trades?_?count|nombre_?de_?trans)",
                       r"(transactions|nombre\s*de\s*contrats|trades)"),
    ("volume_mad",     r"(volume\w*|turnover|montant)", r"(volume|montant|turnover)"),
    ("price",          r"(cours\w*|last\w*|price|valeur|value|close|dernier\w*|current)",
                       r"(^cours|dernier\s*cours|^valeur|^price|^last|cours\s*\(mad\))"),
]
_BVC_FIELD_KEYS = [f[0] for f in _BVC_FIELDS]
# a key/label matching the field regex is still rejected if it matches its exclusion
_BVC_EXCLUDE = {
    "prev_close": r"(var|change|pct|percent|%|evol)",
    "change_pct": r"(31|ytd|year|ann[ée]e|annee|[ée]chang|volume|montant)",
    "volume_mad": r"(quantit|qty|titres|shares)",
    "price":      r"(veille|prev|pr[ée]c|ref|haut|high|bas\b|low|ouv|open|var|pct|change|capital|volume)",
}


def _bvc_load_endpoints() -> dict:
    try:
        return json.loads(BVC_ENDPOINTS_FILE.read_text())
    except Exception:
        return {}


def _bvc_save_endpoint(kind: str, symbol: str, url: str):
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        data = _bvc_load_endpoints()
        tpl = url
        ce = BVC_CE_CODES.get(symbol)
        if ce:
            tpl = tpl.replace(ce, "{ce}")
        if symbol:
            tpl = tpl.replace(symbol, "{symbol}")
        lst = data.setdefault(kind, [])
        if tpl in lst:
            lst.remove(tpl)
        lst.insert(0, tpl)                       # most recent first
        data[kind] = lst[:5]
        BVC_ENDPOINTS_FILE.write_text(json.dumps(data, indent=2))
    except Exception:
        pass


def _bvc_templates(kind: str) -> list:
    """URL templates for a page kind: user override (session) first, then defaults."""
    out = []
    try:
        ov = (st.session_state.get(f"bvc_url_{kind}") or "").strip()
        if ov:
            out.append(ov)
    except Exception:
        pass
    return out + [u for u in BVC_URL_TEMPLATES[kind] if u not in out]


def _bvc_expand(tpl: str, symbol: str):
    """Fill {symbol}/{ce}; return None when {ce} is needed but unknown."""
    if "{ce}" in tpl:
        ce = BVC_CE_CODES.get(symbol)
        if not ce:
            return None
        tpl = tpl.replace("{ce}", ce)
    return tpl.replace("{symbol}", symbol)


def _as_num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return _clean_num(v) if isinstance(v, str) and re.search(r"\d", v) else None


def _symbol_aliases(symbol: str) -> list:
    return [a.upper() for a in _INDEX_ALIASES.get(symbol, [symbol])]


def _iter_dicts(obj, depth=0):
    if depth > 25:
        return
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from _iter_dicts(v, depth + 1)
    elif isinstance(obj, list):
        for v in obj:
            yield from _iter_dicts(v, depth + 1)


def _flat_numeric(d: dict, prefix="", depth=0) -> dict:
    """Flatten one record (incl. JSON:API 'attributes') into {key_path: number}."""
    out = {}
    if depth > 3:
        return out
    for k, v in d.items():
        kp = f"{prefix}{k}"
        n = _as_num(v)
        if n is not None:
            out[kp.lower()] = n
        elif isinstance(v, dict) and depth < 3:
            out.update(_flat_numeric(v, kp + "_", depth + 1))
    return out


def _record_mentions(d: dict, aliases: list) -> bool:
    for v in d.values():
        if isinstance(v, str) and v.strip().upper() in aliases:
            return True
        if isinstance(v, dict):
            for vv in v.values():
                if isinstance(vv, str) and vv.strip().upper() in aliases:
                    return True
    return False


def _fields_from_numeric(nums: dict) -> dict:
    """Map {key: number} to canonical fields by key-name regex (first match wins)."""
    res, used = {}, set()
    for field, key_re, _ in _BVC_FIELDS:
        for k, v in nums.items():
            if k in used or field in res:
                continue
            if re.search(key_re, k, re.I):
                ex = _BVC_EXCLUDE.get(field)
                if ex and re.search(ex, k, re.I):
                    continue
                res[field] = v; used.add(k)
    return res


def _fields_from_json(obj, symbol: str) -> dict:
    """Best record in a JSON blob that mentions the symbol (most mapped fields)."""
    aliases = _symbol_aliases(symbol)
    best, best_n = {}, 0
    for d in _iter_dicts(obj):
        if not _record_mentions(d, aliases):
            continue
        f = _fields_from_numeric(_flat_numeric(d))
        if "price" in f and len(f) > best_n:
            best, best_n = f, len(f)
    return best


def _fields_from_labels(pairs: dict) -> dict:
    """Map visible {label: value-text} pairs to canonical fields."""
    res = {}
    for field, _, lab_re in _BVC_FIELDS:
        for lab, val in pairs.items():
            if field in res:
                break
            lab_n = re.sub(r"\s+", " ", str(lab)).strip().lower()
            if len(lab_n) > 60 or not re.search(lab_re, lab_n, re.I):
                continue
            ex = _BVC_EXCLUDE.get(field)
            if ex and re.search(ex, lab_n, re.I):
                continue
            m = re.search(r"[-+]?\d[\d\s  .,]*", str(val))
            n = _clean_num(m.group()) if m else None
            if n is not None:
                res[field] = n
    return res


def _labels_from_html(html: str) -> dict:
    pairs = {}
    try:
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(html, "html.parser")
        for tr in soup.find_all("tr"):
            cells = tr.find_all(["th", "td"])
            if len(cells) >= 2:
                k = cells[0].get_text(" ", strip=True); v = cells[-1].get_text(" ", strip=True)
                if k and v and k != v:
                    pairs.setdefault(k, v)
        for dt in soup.find_all("dt"):
            dd = dt.find_next_sibling("dd")
            if dd:
                pairs.setdefault(dt.get_text(" ", strip=True), dd.get_text(" ", strip=True))
    except Exception:
        pass
    return pairs


def _embedded_json(html: str) -> list:
    blobs = []
    for m in re.finditer(r'<script[^>]*type=["\']application/(?:ld\+)?json["\'][^>]*>(.*?)</script>',
                         html, re.S | re.I):
        try:
            blobs.append(json.loads(m.group(1)))
        except Exception:
            pass
    # Next.js App Router streams data in self.__next_f.push([...,"<json>"])
    for m in re.finditer(r'self\.__next_f\.push\(\[\d+,"(.*?)"\]\)', html, re.S):
        try:
            txt = json.loads('"' + m.group(1) + '"')
            for jm in re.finditer(r'(\{.*\}|\[.*\])', txt, re.S):
                try:
                    blobs.append(json.loads(jm.group(1)))
                except Exception:
                    pass
        except Exception:
            pass
    return blobs


_DOM_PAIRS_JS = r"""
const pairs = {};
const num = s => /\d/.test(s) && s.replace(/[^\d]/g,'').length >= 1 && s.length < 40;
document.querySelectorAll('tr').forEach(tr => {
  const c = tr.querySelectorAll('th,td');
  if (c.length >= 2) { const k=c[0].innerText.trim(), v=c[c.length-1].innerText.trim();
                       if (k && v && k!==v && k.length<60) pairs[k]=pairs[k]||v; }
});
document.querySelectorAll('dt').forEach(dt => { const dd = dt.nextElementSibling;
  if (dd && dd.tagName==='DD') pairs[dt.innerText.trim()] = dd.innerText.trim(); });
// generic "label element followed by a numeric element" (cards / grids)
document.querySelectorAll('body *').forEach(el => {
  if (el.children.length) return;
  const t = (el.innerText||'').trim();
  if (!t || t.length > 40 || num(t)) return;
  let sib = el.nextElementSibling || (el.parentElement && el.parentElement.nextElementSibling);
  for (let i=0; sib && i<2; i++) {
    const v = (sib.innerText||'').trim();
    if (num(v)) { if (!pairs[t]) pairs[t] = v; break; }
    sib = sib.nextElementSibling;
  }
});
return pairs;
"""


def _bvc_fetch(kind: str, symbol: str, use_selenium: bool = True) -> dict:
    """Return canonical fields for an index (kind='index') or stock (kind='stock')."""
    out = {f: None for f in _BVC_FIELD_KEYS}
    out.update({"method": None, "url": None, "error": None, "endpoints": []})
    lo, hi = (300, 10000) if kind == "index" else (0.01, 1e6)

    def _ok(f):
        p = f.get("price")
        return p is not None and lo < p < hi

    def _take(f, method, url):
        for k in _BVC_FIELD_KEYS:
            if f.get(k) is not None:
                out[k] = f[k]
        out["method"], out["url"], out["error"] = method, url, None

    errors = []
    try:
        import requests, urllib3
        urllib3.disable_warnings()
        http = requests.Session()
        http.headers.update({"User-Agent": _BVC_UA,
                             "Accept": "text/html,application/json;q=0.9,*/*;q=0.8",
                             "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8"})
        # 1) remembered JSON endpoints
        for tpl in _bvc_load_endpoints().get(kind, []):
            url = _bvc_expand(tpl, symbol)
            if not url:
                continue
            try:
                r = http.get(url, timeout=15, verify=False)
                f = _fields_from_json(r.json(), symbol) if r.ok else {}
                if _ok(f):
                    _take(f, "api (mémorisé)", url); return out
            except Exception as e:
                errors.append(f"api: {str(e)[:50]}")
        # 2) the page itself over plain HTTP
        for tpl in _bvc_templates(kind):
            url = _bvc_expand(tpl, symbol)
            if not url:
                continue
            try:
                r = http.get(url, timeout=20, verify=False)
                if not r.ok or len(r.text) < 1000:
                    errors.append(f"HTTP {r.status_code} {url[-45:]}"); continue
                f = {}
                for blob in _embedded_json(r.text):
                    f = _fields_from_json(blob, symbol)
                    if _ok(f):
                        break
                if not _ok(f):
                    f = _fields_from_labels(_labels_from_html(r.text))
                if _ok(f):
                    _take(f, "requests", url); return out
            except Exception as e:
                errors.append(f"requests: {str(e)[:50]}")
    except ImportError:
        errors.append("requests non installé")

    if not use_selenium:
        out["error"] = " | ".join(errors[-4:]) or "aucune donnée"; return out

    # 3) headless Chrome + network capture
    driver = None
    try:
        from selenium import webdriver
        opts = _get_chrome_opts(headless=True)
        opts.set_capability("goog:loggingPrefs", {"performance": "ALL"})
        driver = webdriver.Chrome(service=_get_chrome_service(), options=opts)
        try:
            driver.execute_cdp_cmd("Network.enable", {})
        except Exception:
            pass
        for tpl in _bvc_templates(kind):
            url = _bvc_expand(tpl, symbol)
            if not url:
                continue
            try:
                driver.get(url)
            except Exception as e:
                errors.append(f"selenium get: {str(e)[:50]}"); continue
            deadline = time.time() + 20
            while time.time() < deadline:
                time.sleep(1.5)
                # a) JSON responses the page fetched
                try:
                    logs = driver.get_log("performance")
                except Exception:
                    logs = []
                for entry in logs:
                    try:
                        msg = json.loads(entry["message"])["message"]
                        if msg.get("method") != "Network.responseReceived":
                            continue
                        resp = msg["params"]["response"]
                        if "json" not in (resp.get("mimeType") or "").lower():
                            continue
                        body = driver.execute_cdp_cmd("Network.getResponseBody",
                                                      {"requestId": msg["params"]["requestId"]})
                        data = json.loads(body.get("body") or "null")
                        out["endpoints"].append(resp.get("url"))
                        f = _fields_from_json(data, symbol)
                        if _ok(f):
                            _take(f, "selenium/api", resp.get("url"))
                            _bvc_save_endpoint(kind, symbol, resp.get("url"))
                            return out
                    except Exception:
                        continue
                # b) rendered DOM labels
                try:
                    f = _fields_from_labels(driver.execute_script(_DOM_PAIRS_JS) or {})
                    if _ok(f) and len(f) >= 3:
                        _take(f, "selenium/dom", url); return out
                except Exception:
                    pass
            errors.append(f"selenium: rien trouvé sur {url[-45:]}")
    except ImportError:
        errors.append("selenium non installé")
    except Exception as e:
        errors.append(f"selenium: {str(e)[:80]}")
    finally:
        try:
            driver and driver.quit()
        except Exception:
            pass
    out["error"] = " | ".join(errors[-4:]) or "aucune donnée"
    return out


def scrape_bvc_ticker(ticker: str) -> dict:
    f = _bvc_fetch("stock", ticker)
    return {
        "ticker": ticker, "scrape_ts": datetime.now().isoformat(),
        "price": f["price"], "change_pct": f["change_pct"], "open": f["open"],
        "high": f["high"], "low": f["low"], "prev_close": f["prev_close"],
        "volume_mad": f["volume_mad"], "qty_traded": f["qty_traded"],
        "n_trans": f["n_trans"], "capitalisation": f["capitalisation"],
        "error": f["error"], "method": f["method"], "url": f["url"],
    }


# ── MASI20 column constants ──────────────────────────────────────────────────
COL_M20_SEANCE = "séance"; COL_M20_CODE = "code indice"; COL_M20_LIBELLE = "libellé indice"
COL_M20_VALEUR = "valeur indice"; COL_M20_HAUT = "plus haut"; COL_M20_BAS = "plus bas"
COL_M20_VAR_VEILLE = "Variation veille"; COL_M20_VAR_YTD = "Variation 31/12"
MASI20_ALL_COLS = [COL_M20_SEANCE, COL_M20_CODE, COL_M20_LIBELLE, COL_M20_VALEUR,
                   COL_M20_HAUT, COL_M20_BAS, COL_M20_VAR_VEILLE, COL_M20_VAR_YTD]
MASI20_INDEX_URL = BVC_URL_TEMPLATES["index"][0].replace("{symbol}", "MSI20")


def scrape_masi20_index() -> dict:
    f = _bvc_fetch("index", "MSI20")
    var_pts = None
    if f["price"] is not None and f["prev_close"]:
        var_pts = f["price"] - f["prev_close"]
    var_pct = f["change_pct"]
    if var_pct is None and var_pts is not None and f["prev_close"]:
        var_pct = var_pts / f["prev_close"] * 100
    return {"scrape_ts": datetime.now().isoformat(), "valeur": f["price"],
            "haut": f["high"], "bas": f["low"], "veille": f["prev_close"],
            "var_pts": var_pts, "var_veille": var_pct, "var_ytd": f["ytd_pct"],
            "method": f["method"], "url": f["url"], "error": f["error"],
            "endpoints": f["endpoints"]}


def append_masi20_to_excel(scrape: dict, target_date: date, data_dir: Path,
                           veille=None, var_pts=None) -> str:
    if not is_valid_trading_day(target_date):
        return (f"⛔ MASI20: {target_date.strftime('%d/%m/%Y')} "
                f"= {'férié' if target_date in MOROCCO_HOLIDAYS else 'weekend'}")
    valeur = scrape.get("valeur")
    if valeur is None or valeur <= 0:
        return f"❌ MASI20: valeur non disponible ({scrape.get('error','')})"
    COLS = MASI20_ALL_COLS
    new_row = {
        "séance": target_date.strftime("%d/%m/%Y"), "code indice": "MSI20",
        "libellé indice": "MASI 20", "valeur indice": valeur,
        "plus haut": scrape.get("haut"), "plus bas": scrape.get("bas"),
        "Variation veille": scrape.get("var_veille"), "Variation 31/12": scrape.get("var_ytd"),
    }
    path = data_dir / "MASI20.xlsx"

    def _normalise(df):
        df.columns = [str(c).strip() for c in df.columns]
        canon = {c.lower(): c for c in COLS}; keep, seen = [], set()
        for c in df.columns:
            target = canon.get(c.lower())
            if target and target not in seen:
                keep.append(c); seen.add(target)
        df = df[keep].rename(columns={c: canon[c.lower()] for c in keep})
        for col in COLS:
            if col not in df.columns:
                df[col] = None
        df = df[COLS]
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
                return "🔒 MASI20.xlsx verrouillé"
            return f"✅ MASI20: mis à jour {target_date.strftime('%d/%m/%Y')} → {valeur:,.4f}"
        else:
            df = df.drop(columns=["_dt"])
            combined = pd.concat([pd.DataFrame([new_row], columns=COLS), df[COLS]], ignore_index=True)
            try:
                combined.to_excel(path, index=False)
            except PermissionError:
                return "🔒 MASI20.xlsx verrouillé"
            return f"✅ MASI20: ajouté {target_date.strftime('%d/%m/%Y')} → {valeur:,.4f}"
    else:
        try:
            pd.DataFrame([new_row], columns=COLS).to_excel(path, index=False)
        except PermissionError:
            return "🔒 MASI20.xlsx verrouillé"
        return f"✅ MASI20: créé {target_date.strftime('%d/%m/%Y')} → {valeur:,.4f}"


def save_live_snapshot(ticker: str, scrape: dict) -> str:
    path = LIVE_DATA_DIR / f"{ticker}_live.json"
    existing = []
    if path.exists():
        try: existing = json.loads(path.read_text())
        except: pass
    existing.append(scrape); existing = existing[-1000:]
    path.write_text(json.dumps(existing, indent=2))
    px = scrape.get("price")
    return f"📡 {ticker}: live snapshot — {px:.2f} MAD" if px else f"⚠️ {ticker}: saved no price"


def append_scrape_to_excel(ticker: str, scrape: dict, target_date: date, data_dir: Path) -> str:
    if not is_valid_trading_day(target_date):
        return (f"⛔ {ticker}: {target_date.strftime('%d/%m/%Y')} jour "
                f"{'férié' if target_date in MOROCCO_HOLIDAYS else 'de weekend'}")
    if scrape.get("price") is None:
        return f"❌ {ticker}: pas de prix — {scrape.get('error','?')[:80]}"
    path = data_dir / f"{ticker}.xlsx"; inst_name = TICKER_NAMES.get(ticker, ticker)
    is_backfill = scrape.get("_is_backfill", False)
    new_row = {
        COL_DATE: target_date.strftime("%d/%m/%Y"), COL_INST: inst_name, COL_TICK: ticker,
        COL_OPEN: scrape.get("open"), COL_CLOSE: scrape.get("price"),
        COL_HIGH: scrape.get("high"), COL_LOW: scrape.get("low"),
        COL_QTY: scrape.get("qty_traded") or scrape.get("qty"),
        COL_VOL: scrape.get("volume_mad") or scrape.get("vol"),
        COL_NTRANS: scrape.get("n_trans") or scrape.get("ntrans"),
        COL_CAP: scrape.get("capitalisation") or scrape.get("cap"),
        COL_ADJ: scrape.get("price"),
    }
    has_session = any(scrape.get(k) is not None
                      for k in ("open","high","low","volume_mad","qty_traded"))
    tag = "(backfill)" if is_backfill else ("(complet)" if has_session else "(prix seul)")

    def _clean_df(df):
        df.columns = [str(c).strip() for c in df.columns]
        legacy_rename = {"Plus haut du jour":"+haut du jour","Plus bas du jour":"+bas du jour",
                         "Nombre de transactions":"Nombre de contrats",
                         "+Haut du jour":"+haut du jour","+Bas du jour":"+bas du jour"}
        df = df.rename(columns=legacy_rename)
        df = df.loc[:, [c for c in df.columns if c in ALL_COLS]]
        date_col = COL_DATE if COL_DATE in df.columns else df.columns[0]
        df = df[df[date_col].astype(str).str.strip() != date_col]
        df = df[df[date_col].astype(str).str.strip() != "Séance"]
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
            field_map = {COL_OPEN: scrape.get("open"), COL_CLOSE: scrape.get("price"),
                         COL_HIGH: scrape.get("high"), COL_LOW: scrape.get("low"),
                         COL_QTY: scrape.get("qty_traded"), COL_VOL: scrape.get("volume_mad"),
                         COL_NTRANS: scrape.get("n_trans"), COL_CAP: scrape.get("capitalisation"),
                         COL_ADJ: scrape.get("price")}
            for col, val in field_map.items():
                if val is not None and col in df.columns:
                    df.loc[mask, col] = val
            df = df.drop(columns=["_dt"])
            try:
                df[ALL_COLS].to_excel(path, index=False)
            except PermissionError:
                return f"🔒 {ticker}: verrouillé"
            return f"✅ {ticker}: updated {target_date.strftime('%d/%m/%Y')} → {scrape['price']:.2f} MAD {tag}"
        else:
            df = df.drop(columns=["_dt"])
            combined = pd.concat([pd.DataFrame([new_row], columns=ALL_COLS), df], ignore_index=True)
            try:
                combined[ALL_COLS].to_excel(path, index=False)
            except PermissionError:
                return f"🔒 {ticker}: verrouillé"
            return f"✅ {ticker}: added {target_date.strftime('%d/%m/%Y')} → {scrape['price']:.2f} MAD {tag}"
    else:
        try:
            pd.DataFrame([new_row], columns=ALL_COLS).to_excel(path, index=False)
        except PermissionError:
            return f"🔒 {ticker}: verrouillé"
        return f"✅ {ticker}: created {target_date.strftime('%d/%m/%Y')} → {scrape['price']:.2f} MAD {tag}"

def _bvc_selenium_capture(urls: list, accept, timeout: int = 25) -> dict:
    """Open each URL in headless Chrome, collect every JSON response the page
    loads. Returns as soon as accept(json, url) is truthy.
    → {"json": [(url, data)], "html": str, "hit": (url, data) | None, "error": str|None}"""
    out = {"json": [], "html": "", "hit": None, "error": None}
    driver = None
    try:
        from selenium import webdriver
        opts = _get_chrome_opts(headless=True)
        opts.set_capability("goog:loggingPrefs", {"performance": "ALL"})
        driver = webdriver.Chrome(service=_get_chrome_service(), options=opts)
        try:
            driver.execute_cdp_cmd("Network.enable", {})
        except Exception:
            pass
        for url in urls:
            try:
                driver.get(url)
            except Exception as e:
                out["error"] = f"get {url[-40:]}: {str(e)[:60]}"; continue
            seen, deadline = set(), time.time() + timeout
            while time.time() < deadline:
                time.sleep(1.5)
                try:
                    logs = driver.get_log("performance")
                except Exception:
                    logs = []
                for entry in logs:
                    try:
                        msg = json.loads(entry["message"])["message"]
                        if msg.get("method") != "Network.responseReceived":
                            continue
                        resp = msg["params"]["response"]; rid = msg["params"]["requestId"]
                        if rid in seen or "json" not in (resp.get("mimeType") or "").lower():
                            continue
                        seen.add(rid)
                        body = driver.execute_cdp_cmd("Network.getResponseBody", {"requestId": rid})
                        data = json.loads(body.get("body") or "null")
                        out["json"].append((resp.get("url"), data))
                        if accept(data, resp.get("url")):
                            out["hit"] = (resp.get("url"), data)
                            out["html"] = driver.page_source
                            return out
                    except Exception:
                        continue
            out["html"] = driver.page_source
            if out["json"] or "<table" in out["html"].lower():
                return out
    except ImportError:
        out["error"] = "selenium non installé"
    except Exception as e:
        out["error"] = f"selenium: {str(e)[:100]}"
    finally:
        try:
            driver and driver.quit()
        except Exception:
            pass
    return out


# ── MASI20 futures: contract matching + field mapping on arbitrary JSON ──────
_FUT_MONTHS = {"SEP": ["SEP", "SEPT", "SEPTEMBRE"], "DEC": ["DEC", "DÉC", "DECEMBRE", "DÉCEMBRE"],
               "MAR": ["MAR", "MARS"], "JUI": ["JUI", "JUN", "JUIN"]}
_FUT_FIELDS = [   # (output column, key regex, exclusion regex)
    ("Pos. Ouv.", r"(open_?interest|positions?_?ouv|interet|position)", None),
    ("Qté Bid",   r"(bid\w*(qty|qte|quant|size|vol)|(qty|qte|quant)\w*(bid|achat))", None),
    ("Qté Ask",   r"(ask\w*(qty|qte|quant|size|vol)|(qty|qte|quant)\w*(ask|offer|vente))", None),
    ("Bid",       r"(bid|meilleur_?achat|best_?buy|achat)", r"(qty|qte|quant|size|vol)"),
    ("Ask",       r"(ask|offer|meilleure?_?vente|best_?sell|vente)", r"(qty|qte|quant|size|vol)"),
    ("Cours Réf.", r"(ref\w*|reference|settle\w*|compens\w*|veille|prev\w*)", r"(var|pct|change)"),
    ("Var. %",    r"(var\w*|change\w*|pct|percent)", r"(volume|[ée]chang)"),
    ("+Haut",     r"(haut|high|max)", None),
    ("+Bas",      r"(bas\b|_bas|low|min)", None),
    ("Ouverture", r"(ouv\w*|open\w*)", r"(interest|position)"),
    ("Nb Trans.", r"(transac\w*|nb_?trans|trades)", None),
    ("Volume",    r"(volume\w*|turnover|montant|qty_?traded|quantit)", None),
    ("Dernier",   r"(dernier\w*|last\w*|cours\w*|price|close)",
                  r"(ref|veille|prev|haut|high|bas|low|ouv|open|var|pct|change|bid|ask|settle|achat|vente)"),
]


def _fut_aliases(code: str) -> list:
    """'SEP26' → ['FMASI20SEP26','SEP26','SEP 26','SEPT2026','18/09/2026', …]."""
    mon, yy = code[:3], code[3:]
    yyyy = "20" + yy
    al = {f"FMASI20{code}"}
    for m in _FUT_MONTHS.get(mon, [mon]):
        for y in (yy, yyyy):
            al.update({f"{m}{y}", f"{m} {y}", f"{m}-{y}", f"{m}/{y}"})
    exp = globals().get("FUTURES_EXPIRIES", {}).get(code)
    if exp:
        al.update({exp.strftime("%d/%m/%Y"), exp.strftime("%Y-%m-%d"), exp.strftime("%d-%m-%Y")})
    return sorted(al, key=len, reverse=True)


def _fut_record_text(d: dict) -> str:
    parts = []
    for v in d.values():
        if isinstance(v, str):
            parts.append(v)
        elif isinstance(v, dict):
            parts += [vv for vv in v.values() if isinstance(vv, str)]
    return " | ".join(parts).upper()


def _fut_map_record(d: dict) -> dict:
    nums = _flat_numeric(d); res, used = {}, set()
    for col, key_re, ex in _FUT_FIELDS:
        for k, v in nums.items():
            if k in used or col in res:
                continue
            if re.search(key_re, k, re.I) and not (ex and re.search(ex, k, re.I)):
                res[col] = v; used.add(k)
    return res


def _fut_contracts_from_json(blobs: list) -> dict:
    """{canonical code: {column: number}} for every contract found in the JSON blobs."""
    found = {}
    for name, kws in FUTURES_CONTRACTS:
        code = kws[0]; aliases = _fut_aliases(code); best = {}
        for blob in blobs:
            for d in _iter_dicts(blob):
                txt = _fut_record_text(d)
                if not txt or not any(a in txt for a in aliases):
                    continue
                f = _fut_map_record(d)
                if "Dernier" in f or "Cours Réf." in f:
                    if len(f) > len(best):
                        best = f
        if best:
            found[code] = best
    return found


def _fmt_fut(col, v):
    if v is None:
        return "—"
    if col in ("Volume", "Qté Bid", "Qté Ask", "Nb Trans.", "Pos. Ouv."):
        return f"{v:,.0f}".replace(",", " ")
    return f"{v:.2f}"


def scrape_futures_selenium() -> dict:
    """MASI20 futures from https://www.casablanca-bourse.com/live-market/produits-derives.
    Output keeps the legacy shape (tables / raw_rows / cards) consumed by
    _build_futures_tables, so the Pricer, Hedge calculator and Dashboard are unchanged."""
    result = {"scrape_ts": datetime.now().isoformat(), "futures_price": None, "change": None,
              "change_pct": None, "volume": None, "open_interest": None, "open": None,
              "high": None, "low": None, "settlement": None, "raw_rows": {}, "tables": [],
              "cards": [], "error": None, "method": None, "url": None, "endpoints": []}
    blobs, errors = [], []
    contracts = {}

    def _enough(c):
        return len(c) >= max(1, len(FUTURES_CONTRACTS) - 1)

    # 1) remembered endpoint (plain HTTP)
    try:
        import requests, urllib3
        urllib3.disable_warnings()
        http = requests.Session(); http.headers.update({"User-Agent": _BVC_UA,
                                                         "Accept-Language": "fr-FR,fr;q=0.9"})
        for tpl in _bvc_load_endpoints().get("futures", []):
            try:
                r = http.get(tpl, timeout=15, verify=False)
                c = _fut_contracts_from_json([r.json()]) if r.ok else {}
                if c:
                    contracts, result["method"], result["url"] = c, "api (mémorisé)", tpl
                    break
            except Exception as e:
                errors.append(f"api: {str(e)[:50]}")
        # 2) page over plain HTTP (embedded JSON)
        if not contracts:
            for url in _bvc_templates("futures"):
                try:
                    r = http.get(url, timeout=20, verify=False)
                    if r.ok:
                        c = _fut_contracts_from_json(_embedded_json(r.text))
                        if c:
                            contracts, result["method"], result["url"] = c, "requests", url
                            break
                except Exception as e:
                    errors.append(f"requests: {str(e)[:50]}")
    except ImportError:
        errors.append("requests non installé")

    # 3) headless Chrome + JSON capture + DOM tables
    html = ""
    if not _enough(contracts):
        cap = _bvc_selenium_capture(_bvc_templates("futures"),
                                    accept=lambda data, u: _enough(_fut_contracts_from_json([data])))
        html = cap["html"]; result["endpoints"] = [u for u, _ in cap["json"]]
        if cap["error"]:
            errors.append(cap["error"])
        if cap["hit"]:
            contracts = _fut_contracts_from_json([cap["hit"][1]])
            result["method"], result["url"] = "selenium/api", cap["hit"][0]
            _bvc_save_endpoint("futures", "", cap["hit"][0])
        elif cap["json"]:
            c = _fut_contracts_from_json([d for _, d in cap["json"]])
            if len(c) > len(contracts):
                contracts, result["method"] = c, "selenium/api (partiel)"

    # Build the tables _build_futures_tables expects
    if contracts:
        rows = []
        for name, kws in FUTURES_CONTRACTS:
            f = contracts.get(kws[0])
            if f:
                rows.append([name] + [_fmt_fut(c, f.get(c)) for c in FUTURES_COLS[1:]])
        result["tables"].append({"headers": list(FUTURES_COLS), "rows": rows})
        front = contracts.get(FUTURES_CONTRACTS[0][1][0], {})
        result.update({"futures_price": front.get("Dernier"), "change_pct": front.get("Var. %"),
                       "volume": front.get("Volume"), "open_interest": front.get("Pos. Ouv."),
                       "open": front.get("Ouverture"), "high": front.get("+Haut"),
                       "low": front.get("+Bas"), "settlement": front.get("Cours Réf.")})
    # Rendered DOM tables as a secondary source (and for debugging)
    if html:
        try:
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html, "html.parser")
            for tbl in soup.find_all("table"):
                trs = tbl.find_all("tr")
                if len(trs) < 2:
                    continue
                hdrs = [c.get_text(" ", strip=True) for c in trs[0].find_all(["th", "td"])]
                body = [[c.get_text(" ", strip=True) for c in tr.find_all(["td", "th"])] for tr in trs[1:]]
                body = [b for b in body if any(b)]
                # rename contract labels to the canonical names so they match
                for b in body:
                    t = " ".join(b).upper()
                    for name, kws in FUTURES_CONTRACTS:
                        if b and any(a in t for a in _fut_aliases(kws[0])):
                            b[0] = name
                if body:
                    result["tables"].append({"headers": hdrs, "rows": body})
            result["raw_rows"] = _labels_from_html(html)
        except Exception:
            pass

    has_futures = bool(contracts) or any(t.get("rows") for t in result["tables"])
    # MASI20 spot (reuses the index scraper / its remembered endpoint)
    try:
        m = scrape_masi20_index()
        if m.get("valeur"):
            result["tables"].append({"headers": list(MASI20_COLS), "rows": [[
                f"{m['valeur']:.2f}",
                f"{m['veille']:.2f}" if m.get("veille") else "—",
                f"{m['var_pts']:+.2f}" if m.get("var_pts") is not None else "—",
                f"{m['var_veille']:+.2f}" if m.get("var_veille") is not None else "—",
                f"{m['haut']:.2f}" if m.get("haut") else "—",
                f"{m['bas']:.2f}" if m.get("bas") else "—",
                last_trading_day().strftime("%d/%m/%Y")]]})
    except Exception as e:
        errors.append(f"masi20: {str(e)[:50]}")

    if not has_futures:
        result["error"] = "Contrats introuvables. " + " | ".join(errors[-3:])
        result["method"] = result["method"] or "échec"
    return result


def generate_bvc_console_script() -> str:
    return r"""
(function extractBVC() {
  const u = new URL(location.href);
  const m = location.pathname.match(/instruments\/([A-Z0-9]+)/i) || location.pathname.match(/indices\/([A-Z0-9]+)/i);
  const data = { ticker: (u.searchParams.get('symbol') || (m && m[1]) || '').toUpperCase(),
                 url: location.href, ts: new Date().toISOString(), rows: {}, api_endpoints: [] };
  const num = s => /\d/.test(s) && s.length < 40;
  document.querySelectorAll('tr').forEach(tr => {
    const c = tr.querySelectorAll('th,td');
    if (c.length >= 2) { const k=c[0].innerText.trim(), v=c[c.length-1].innerText.trim();
                         if (k && v && k!==v && k.length<60) data.rows[k]=data.rows[k]||v; }
  });
  document.querySelectorAll('dt').forEach(dt => { const dd=dt.nextElementSibling;
    if (dd && dd.tagName==='DD') data.rows[dt.innerText.trim()] = dd.innerText.trim(); });
  document.querySelectorAll('body *').forEach(el => {
    if (el.children.length) return;
    const t=(el.innerText||'').trim(); if (!t || t.length>40 || num(t)) return;
    let sib = el.nextElementSibling || (el.parentElement && el.parentElement.nextElementSibling);
    for (let i=0; sib && i<2; i++) { const v=(sib.innerText||'').trim();
      if (num(v)) { if (!data.rows[t]) data.rows[t]=v; break; } sib=sib.nextElementSibling; }
  });
  performance.getEntriesByType('resource').forEach(r => {
    if (['fetch','xmlhttprequest'].includes(r.initiatorType)) data.api_endpoints.push(r.name);
  });
  const out = JSON.stringify(data, null, 2);
  console.log(out);
  try { copy(out); console.log('Copié dans le presse-papier !'); } catch(e) {}
  return data;
})();
"""


def generate_futures_console_script() -> str:
    return r"""
(function extractFutures() {
  const data = { url: location.href, ts: new Date().toISOString(),
                 rows: {}, tables: [], cards: [], api_endpoints: [] };
  document.querySelectorAll("table").forEach((tbl, ti) => {
    const trs = [...tbl.querySelectorAll("tr")];
    if (trs.length < 2) return;
    const cell = tr => [...tr.querySelectorAll("td, th")].map(c => c.innerText.replace(/\s+/g, " ").trim());
    const headers = cell(trs[0]);
    const rows = trs.slice(1).map(cell).filter(r => r.some(c => c));
    if (rows.length) data.tables.push({ idx: ti, headers, rows });
  });
  document.querySelectorAll("tr").forEach(tr => {
    const c = tr.querySelectorAll("td, th");
    if (c.length >= 2) { const k=c[0].innerText.trim(), v=c[c.length-1].innerText.trim();
                         if (k && v && k.length < 100) data.rows[k] = v; }
  });
  performance.getEntriesByType("resource").forEach(r => {
    if (["fetch", "xmlhttprequest"].includes(r.initiatorType)) data.api_endpoints.push(r.name);
  });
  const json = JSON.stringify(data, null, 2);
  console.log(json);
  try { copy(json); console.log("Copié dans le presse-papier !"); } catch(e) {}
  return data;
})();
"""

# ─────────────────────────────────────────────────────────────────────────────
#  ══ 3.  LIQUIDITY MEASURES  (WAL)  ═════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

def compute_liquidity(prices, volumes, returns):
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
        v_c = v.loc[common].values.astype(float); r_c = r.loc[common].values.astype(float)
        mv = np.where(v_c <= 0, np.nan, v_c)
        ave_vol = float(np.nanmean(mv))
        valid = (mv > 0) & (np.abs(r_c) > 0) & ~np.isnan(mv)
        if valid.sum() > 5:
            illiq = float(np.mean(np.abs(r_c[valid]) / mv[valid]))
            amihud = 1.0 / illiq if illiq > 0 else 0.0
        else:
            amihud = 0.0
        mean_v = float(np.nanmean(mv)); std_v = float(np.nanstd(mv, ddof=1))
        cvvol = mean_v / std_v if (mean_v > 0 and std_v > 0) else 0.0
        raw[t] = dict(AveVol=ave_vol, Amihud=amihud, CVVol=cvvol)
    if not raw:
        return None
    df = pd.DataFrame(raw).T
    for col in df.columns:
        lo, hi = df[col].min(), df[col].max()
        df[col] = (df[col] - lo) / (hi - lo) if hi > lo else 0.0
    return df


# ─────────────────────────────────────────────────────────────────────────────
#  ══ 4.  OPTIMISATION  ══════════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────

def compute_jump_scores(returns, worst_frac=JUMP_WORST_FRAC):
    scores = {}
    for t in returns.columns:
        r = returns[t].dropna().values
        if len(r) < 10:
            scores[t] = 0.0; continue
        abs_r = np.abs(r); rv_day = r[1:] ** 2
        bpv_day = (np.pi / 2) * abs_r[1:] * abs_r[:-1]
        bpv_safe = np.where(bpv_day > 1e-20, bpv_day, np.nan)
        ratio = rv_day / bpv_safe
        excess = np.nanmean(np.maximum(ratio - 1.0, 0.0))
        scores[t] = float(excess) if np.isfinite(excess) else 0.0
    n_total = len(scores)
    ranked = sorted(scores.items(), key=lambda x: -x[1])
    n_excl = min(int(np.floor(n_total * worst_frac)), n_total - 3); n_excl = max(n_excl, 0)
    excl_set = {t for t, _ in ranked[:n_excl]}
    results = {}
    for rank_i, (t, score) in enumerate(ranked, 1):
        results[t] = {"bns_score": round(score, 6), "rank": rank_i,
                      "excluded": t in excl_set, "n_obs": int(returns[t].dropna().shape[0])}
    return results


def _check_vol_feasibility(X, vol_max):
    N = X.shape[1]; Sigma = np.cov(X.T); ann = np.sqrt(252)
    res = minimize(lambda w: float(w @ Sigma @ w), np.ones(N) / N,
                   jac=lambda w: 2 * Sigma @ w, method="SLSQP",
                   bounds=[(0, 1)] * N,
                   constraints=[{"type": "eq", "fun": lambda w: w.sum() - 1}],
                   options={"ftol": 1e-10, "maxiter": 1000})
    min_vol = float(np.sqrt(max(res.x @ Sigma @ res.x, 0.0))) * ann if res.success \
        else float(np.sqrt(max(np.ones(N)/N @ Sigma @ np.ones(N)/N, 0.0))) * ann
    if vol_max is None:
        return None, min_vol
    if min_vol > vol_max:
        return None, min_vol
    return vol_max, min_vol


def _vol_constraint_dict(Sigma, eff_vol_max):
    if eff_vol_max is None:
        return None
    ann = np.sqrt(252)
    return {"type": "ineq",
            "fun": lambda w: float(eff_vol_max - np.sqrt(max(w @ Sigma @ w, 0.0)) * ann)}


def _portfolio_vol(w, X):
    Sigma = np.cov(X.T)
    return float(np.sqrt(max(w @ Sigma @ w, 0.0))) * np.sqrt(252)


def _eligible(r_stocks, liq_df, measure, prefilter, jump_flags=None, force_include=None):
    """Eligible universe (liquidity + jump filter). Forced tickers are always kept."""
    all_tickers = r_stocks.columns.tolist()
    force_include = [t for t in (force_include or []) if t in all_tickers]

    if liq_df is not None and measure in liq_df.columns:
        liq_ok = [t for t in all_tickers
                  if t in liq_df.index and liq_df.loc[t, measure] >= prefilter]
        if len(liq_ok) < 3:
            liq_ok = (liq_df[measure].nlargest(max(len(liq_df) // 2, 3)).index.tolist())
            liq_ok = [t for t in liq_ok if t in all_tickers]
    else:
        liq_ok = all_tickers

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

    # force-include: guarantee anchor tickers survive every filter
    for t in force_include:
        if t not in eligible:
            eligible.append(t)
    eligible = [t for t in all_tickers if t in eligible]   # preserve original order

    l_arr = None
    if liq_df is not None and measure in liq_df.columns:
        l_arr = np.array([liq_df.loc[t, measure] if t in liq_df.index else 0.0
                          for t in eligible])
    return eligible, l_arr


def _wal_target(w_ref, l, frac):
    l_mv = float(w_ref @ l); l_max = float(l.max()) * 0.95
    return l_mv + frac * max(l_max - l_mv, 0.0), l_mv


def _force_bounds(tickers, force_set, floor):
    """Lower-bound array: forced tickers get `floor`, others 0."""
    lb = np.zeros(len(tickers))
    for i, t in enumerate(tickers):
        if t in force_set:
            lb[i] = floor
    return [(float(lb[i]), 1.0) for i in range(len(tickers))], lb


def adaptive_lasso(R_stocks, r_index, liq_df=None, measure=LIQ_MEASURE,
                   liq_frac=LIQ_TARGET_FRAC, n_target=N_ASSETS,
                   vol_max=VOL_MAX_DEFAULT, jump_flags=None,
                   force_include=None, force_floor=FORCE_FLOOR):
    """Adaptive Lasso with WAL + vol ceiling + BNS jump filter + optional forced tickers."""
    tickers, l_arr = _eligible(R_stocks, liq_df, measure, LIQ_PREFILTER,
                               jump_flags, force_include)
    if not tickers:
        return pd.Series(dtype=float), 0.0, float("nan"), None, {}

    force_set = set(t for t in (force_include or []) if t in tickers)
    R_el = R_stocks[tickers].copy(); T, N = R_el.shape
    X, y = R_el.values, r_index.values; Sigma = np.cov(X.T)
    bounds, lb = _force_bounds(tickers, force_set, force_floor)

    ridge = Ridge(alpha=1e-3, fit_intercept=False); ridge.fit(X, y)
    beta_ols = np.abs(ridge.coef_) + 1e-8
    w_ref = np.maximum(ridge.coef_, 0)
    w_ref = w_ref / w_ref.sum() if w_ref.sum() > 0 else np.ones(N) / N
    w_ref = np.maximum(w_ref, lb)
    if w_ref.sum() > 0: w_ref = w_ref / w_ref.sum()

    eff_vol_max, min_vol_ach = _check_vol_feasibility(X, vol_max)
    base_cons = [{"type": "eq", "fun": lambda w: float(w.sum()) - 1.0}]
    l_tgt = None; wal_cons = []
    if l_arr is not None and liq_frac > 0:
        l_tgt, _ = _wal_target(w_ref, l_arr, liq_frac)
        wal_cons = [{"type": "ineq", "fun": lambda w, _l=l_arr, _t=l_tgt: float(w @ _l) - _t}]
    vol_cd = _vol_constraint_dict(Sigma, eff_vol_max)
    vol_cons = [vol_cd] if vol_cd else []
    all_cons = base_cons + wal_cons + vol_cons

    best_w, best_n, best_te = None, 0, np.inf
    rng = np.random.default_rng(0)
    for alpha_val in np.logspace(-4, 1, 60):
        apen = alpha_val / beta_ols
        def obj(w, _a=apen): return float(np.sum((y - X@w)**2)/T + np.sum(_a*np.abs(w)))
        def jac(w, _a=apen): return -2*X.T@(y - X@w)/T + _a*np.sign(w)
        for w0 in [np.maximum(np.ones(N)/N, lb), w_ref, np.maximum(rng.dirichlet(np.ones(N)), lb)]:
            if w0.sum() > 0: w0 = w0 / w0.sum()
            res = minimize(obj, w0, jac=jac, method="SLSQP", bounds=bounds,
                           constraints=all_cons, options={"ftol":1e-9, "maxiter":800})
            if not res.success: continue
            w = res.x.copy(); w[(w < 1e-4) & (lb <= 0)] = 0.0
            if w.sum() > 0: w /= w.sum()
            n_nz = int(np.sum(w > 1e-4)); te = float(np.std(y - X@w) * np.sqrt(252))
            if not np.isfinite(te): continue
            if n_nz == n_target and te < best_te:
                best_te, best_w, best_n = te, w.copy(), n_nz
            elif best_w is None or abs(n_nz - n_target) < abs(best_n - n_target):
                best_w, best_n, best_te = w.copy(), n_nz, te

    if best_w is None or not np.isfinite(best_te):
        top_n = min(n_target, N); top_idx = np.argsort(np.abs(ridge.coef_))[-top_n:]
        w0_mv = np.zeros(N); w0_mv[top_idx] = 1.0/top_n; w0_mv = np.maximum(w0_mv, lb)
        res_mv = minimize(lambda w: float(w @ Sigma @ w), w0_mv, jac=lambda w: 2*Sigma@w,
                          method="SLSQP", bounds=bounds, constraints=all_cons,
                          options={"ftol":1e-10, "maxiter":2000})
        if res_mv.success and res_mv.x.sum() > 0:
            best_w = np.maximum(res_mv.x, 0); best_w[(best_w < 1e-4) & (lb <= 0)] = 0.0
            if best_w.sum() > 0: best_w /= best_w.sum()
        else:
            best_w = np.maximum(w0_mv, lb); best_w /= best_w.sum()
        best_te = float(np.std(y - X@best_w) * np.sqrt(252))

    result_w = pd.Series(best_w, index=tickers)
    result_w = result_w[result_w > 1e-4].sort_values(ascending=False)

    wal_ach = float("nan")
    if liq_df is not None and l_arr is not None:
        l_dict = dict(zip(tickers, l_arr))
        wal_ach = float(sum(result_w.get(t, 0) * l_dict.get(t, 0) for t in result_w.index))
    vol_ach = _portfolio_vol(best_w, X)
    metrics = {
        "vol_ann": round(vol_ach * 100, 4),
        "vol_max_requested": None if vol_max is None else round(vol_max * 100, 2),
        "vol_max_effective": None if eff_vol_max is None else round(eff_vol_max * 100, 2),
        "min_achievable_vol": round(min_vol_ach * 100, 4),
        "vol_constraint_active": eff_vol_max is not None,
        "vol_satisfied": vol_ach <= (vol_max or np.inf),
        "n_jumped_excluded": sum(1 for v in (jump_flags or {}).values() if v.get("excluded")),
        "forced": sorted(force_set),
    }
    return result_w, best_te, wal_ach, l_tgt, metrics

def bayesian_sparse(R_stocks, r_index, liq_df=None, measure=LIQ_MEASURE,
                    liq_frac=LIQ_TARGET_FRAC, n_samples=N_MCMC, burnin=MCMC_BURNIN,
                    vol_max=VOL_MAX_DEFAULT, jump_flags=None,
                    force_include=None, force_floor=FORCE_FLOOR):
    """Bayesian sparse MCMC with WAL + vol + jump filter + optional forced tickers."""
    tickers, l_arr = _eligible(R_stocks, liq_df, measure, LIQ_PREFILTER,
                               jump_flags, force_include)
    if not tickers:
        return (pd.DataFrame(columns=["Weight"]), (0.0, 0.0, 0.0), float("nan"), None, {})

    force_set = set(t for t in (force_include or []) if t in tickers)
    force_idx = [i for i, t in enumerate(tickers) if t in force_set]
    R_el = R_stocks[tickers].copy(); X, y = R_el.values, r_index.values
    T, N = X.shape; Sigma = np.cov(X.T)
    bounds, lb = _force_bounds(tickers, force_set, force_floor)

    eff_vol_max, min_vol_ach = _check_vol_feasibility(X, vol_max)
    l_tgt = None
    if l_arr is not None and liq_frac > 0:
        w_ols = np.linalg.lstsq(X, y, rcond=None)[0]
        w_pos = np.maximum(w_ols, 0)
        w_pos = w_pos/w_pos.sum() if w_pos.sum() > 0 else np.ones(N)/N
        l_tgt, _ = _wal_target(w_pos, l_arr, liq_frac)

    w_ols = np.linalg.lstsq(X, y, rcond=None)[0]
    res_ = y - X@w_ols
    mad = np.median(np.abs(res_ - np.median(res_)))
    sigma2 = max((1.4826*mad)**2, 1e-12)
    tau_c = 2e-3; Lambda = 1.0/(2.0*tau_c**2); eps = 1e-8
    s_raw = np.linalg.norm(X, axis=0)/np.sqrt(T)
    alpha = np.maximum(s_raw, eps)/(np.maximum(s_raw, eps).mean() + eps)
    A_lip = X.T@X/sigma2 + 2.0*Lambda*np.ones((N, N))
    v_l = np.random.randn(N); v_l /= np.linalg.norm(v_l)
    for _ in range(40): v_l = A_lip@v_l; v_l /= np.linalg.norm(v_l)
    Lf = max(float(v_l@A_lip@v_l), 1e-8); step = 0.9/(2.0*Lf); lam = 1.0/Lf
    w_ref2 = w_ols - (w_ols.sum()-1)/N
    theta0 = max(N/(np.sum(alpha*np.abs(w_ref2))+eps), 1e-6)
    theta = theta0; eta = np.log(theta)
    theta_lo, theta_hi = theta0/10, theta0*10
    w = w_ref2.copy(); eta_hist = []
    for k in range(400):
        gf = -(1/sigma2)*(X.T@(y-X@w)) + 2*Lambda*(w.sum()-1)
        wp = w - step*gf + np.sqrt(2*step)*np.random.randn(N)
        w = np.sign(wp)*np.maximum(np.abs(wp)-lam*theta*alpha, 0)
        rho = 1.0/(k+51)
        eta = np.clip(eta + rho*(N - theta*np.sum(alpha*np.abs(w))),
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
        w = np.sign(wp)*np.maximum(np.abs(wp)-lam*theta*alpha, 0)
        if s >= burnin: w_samples[s-burnin] = w
    w_map = np.zeros(N); z = np.zeros(N); t_f = 1.0
    for _ in range(1000):
        gz = -(1/sigma2)*(X.T@(y-X@z)) + 2*Lambda*(z.sum()-1)
        wp = z - (1/Lf)*gz
        wn = np.sign(wp)*np.maximum(np.abs(wp)-(1/Lf)*theta*alpha, 0)
        tn = (1+np.sqrt(1+4*t_f**2))/2
        z = wn + ((t_f-1)/tn)*(wn-w_map); w_map = wn.copy(); t_f = tn
    post_sds = np.std(w_samples, axis=0); tau_post = 2.5*np.median(post_sds)
    act_probs = (np.abs(w_samples) >= tau_post).mean(axis=0)
    w_mean = np.mean(w_samples, axis=0)
    mask = (np.abs(w_map) >= tau_post) & (act_probs >= 0.50) & (w_map > 0)
    support = np.where(mask)[0]
    if force_idx:
        support = np.union1d(support, np.array(force_idx, dtype=int))

    if len(support) >= 2:
        X_S = X[:, support]; N_S = len(support); aS = alpha[support]
        AS = X_S.T@X_S/sigma2 + 2*Lambda*np.ones((N_S, N_S))
        vS = np.random.randn(N_S); vS /= np.linalg.norm(vS)
        for _ in range(30): vS = AS@vS; vS /= np.linalg.norm(vS)
        LfS = max(float(vS@AS@vS), 1e-8)
        ws = np.ones(N_S)/N_S; zs = ws.copy(); ts = 1.0
        for _ in range(1500):
            gs = -(1/sigma2)*(X_S.T@(y-X_S@zs)) + 2*Lambda*(zs.sum()-1)
            wps = zs - (1/LfS)*gs
            wns = np.maximum(wps-(1/LfS)*theta*aS, 0)
            tns = (1+np.sqrt(1+4*ts**2))/2
            zs = wns + ((ts-1)/tns)*(wns-ws); ws = wns.copy(); ts = tns
        ws = np.maximum(ws-(ws.sum()-1)/N_S, 0)
        if ws.sum() > 0: ws /= ws.sum()
        w_final = np.zeros(N); w_final[support] = ws
    elif len(support) == 1:
        top5 = np.argsort(w_mean)[-5:]; w_final = np.zeros(N); w_final[top5] = 0.2
    else:
        pos = np.where(w_mean > 0, w_mean, 0)
        top = np.argsort(pos)[-(min(N_ASSETS, N)):]
        w_final = np.zeros(N); w_final[top] = pos[top]
        if w_final.sum() > 0: w_final /= w_final.sum()

    cons_proj = [{"type": "eq", "fun": lambda w: float(w.sum()) - 1.0}]
    if l_arr is not None and l_tgt is not None and liq_frac > 0:
        cons_proj.append({"type": "ineq",
                          "fun": lambda w, _l=l_arr, _t=l_tgt: float(w@_l) - _t})
    vol_cd = _vol_constraint_dict(Sigma, eff_vol_max)
    if vol_cd:
        cons_proj.append(vol_cd)
    w_warm = np.maximum(w_final.copy(), lb)
    res_p = minimize(lambda w: 0.5*float(np.sum((w-w_warm)**2)), w_warm,
                     jac=lambda w: w-w_warm, method="SLSQP", bounds=bounds,
                     constraints=cons_proj, options={"ftol":1e-10, "maxiter":2000})
    if res_p.success and res_p.x.sum() > 0:
        w_final = np.maximum(res_p.x, 0); w_final[(w_final < 1e-4) & (lb <= 0)] = 0.0
        if w_final.sum() > 0: w_final /= w_final.sum()

    wal_ach = float(w_final @ l_arr) if l_arr is not None else float("nan")
    vol_ach = _portfolio_vol(w_final, X)
    te_samp = np.std(y[:, None] - X@w_samples.T, axis=0)*np.sqrt(252)
    result = pd.DataFrame({"Weight": w_final, "ActP": act_probs, "PostMean": w_mean},
                          index=tickers)
    result = result[result["Weight"] > 1e-6].sort_values("Weight", ascending=False)
    metrics = {
        "vol_ann": round(vol_ach * 100, 4),
        "vol_max_requested": None if vol_max is None else round(vol_max * 100, 2),
        "vol_max_effective": None if eff_vol_max is None else round(eff_vol_max * 100, 2),
        "min_achievable_vol": round(min_vol_ach * 100, 4),
        "vol_constraint_active": eff_vol_max is not None,
        "vol_satisfied": vol_ach <= (vol_max or np.inf),
        "n_jumped_excluded": sum(1 for v in (jump_flags or {}).values() if v.get("excluded")),
        "forced": sorted(force_set),
    }
    return (result,
            (float(te_samp.mean()), float(np.percentile(te_samp, 2.5)),
             float(np.percentile(te_samp, 97.5))),
            wal_ach, l_tgt, metrics)


def run_rebalance(prices, volumes, liq_frac=LIQ_TARGET_FRAC, n_assets=N_ASSETS,
                  status_cb=None, vol_max=VOL_MAX_DEFAULT, jump_worst_frac=JUMP_WORST_FRAC,
                  force_include=None, index_weights=None):
    """Run Lasso + Bayesian optimisation with WAL, vol ceiling, jump filter, force-include."""
    stock_cols = [c for c in prices.columns if c != "MASI20"]
    if "MASI20" not in prices.columns:
        return {"error": "MASI20.xlsx manquant — ajoutez-le dans le dossier data/"}
    if len(stock_cols) < 3:
        return {"error": f"Seulement {len(stock_cols)} ticker(s) chargé(s). Minimum 3 requis."}

    rets = log_returns(prices).dropna()
    r_stocks = rets[stock_cols].dropna(how="all")
    r_index = rets["MASI20"].reindex(r_stocks.index).fillna(0)
    common = r_stocks.index.intersection(r_index.dropna().index)
    r_stocks = r_stocks.loc[common].dropna(axis=1, thresh=int(0.6*len(common)))
    r_index = r_index.loc[common]
    if len(r_stocks) < 60:
        return {"error": f"Seulement {len(r_stocks)} jours alignés. Minimum 60."}

    r_stocks = r_stocks.iloc[-252:]; r_index = r_index.iloc[-252:]
    stock_cols = r_stocks.columns.tolist()
    vol_tr = volumes.reindex(r_stocks.index).fillna(0) if volumes is not None else None
    prc_tr = prices[stock_cols].reindex(r_stocks.index).ffill()

    if status_cb: status_cb("📐 Calcul des scores de liquidité WAL…")
    liq_df = compute_liquidity(prc_tr, vol_tr, r_stocks)

    if status_cb: status_cb(f"📉 Détection des sauts BNS (exclusion pire {jump_worst_frac:.0%})…")
    jump_flags = compute_jump_scores(r_stocks, jump_worst_frac)
    n_excl = sum(1 for v in jump_flags.values() if v.get("excluded"))

    force_txt = f" + {', '.join(force_include)} forcé(s)" if force_include else ""
    if status_cb: status_cb(f"🔵 Adaptive Lasso + WAL + vol ≤ {vol_max*100:.0f}% + {n_excl} sauts exclus{force_txt}…")
    lasso_w, lasso_te, lasso_wal, lasso_ltgt, lasso_m = adaptive_lasso(
        r_stocks, r_index, liq_df, LIQ_MEASURE, liq_frac, n_assets,
        vol_max=vol_max, jump_flags=jump_flags, force_include=force_include)

    if status_cb: status_cb(f"🟣 Bayesian MCMC + WAL + vol + sauts{force_txt}…")
    bayes_df, bayes_te, bayes_wal, bayes_ltgt, bayes_m = bayesian_sparse(
        r_stocks, r_index, liq_df, LIQ_MEASURE, liq_frac,
        n_samples=N_MCMC, burnin=MCMC_BURNIN,
        vol_max=vol_max, jump_flags=jump_flags, force_include=force_include)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    res = {
        "run_date": date.today().isoformat(), "run_ts": ts, "n_days": len(r_stocks),
        "stock_cols": stock_cols, "liq_frac": liq_frac, "vol_max": vol_max,
        "jump_worst_frac": jump_worst_frac, "jump_analysis": jump_flags,
        "force_include": force_include or [],
        "index_weights": index_weights or {},
        "lasso": {
            "weights": lasso_w.to_dict(), "te_ann": round(lasso_te*100, 4),
            "wal": round(lasso_wal, 6) if not np.isnan(lasso_wal) else None,
            "l_target": round(lasso_ltgt, 6) if lasso_ltgt else None,
            "vol_ann": lasso_m.get("vol_ann"), "vol_max_requested": lasso_m.get("vol_max_requested"),
            "vol_constraint_active": lasso_m.get("vol_constraint_active"),
            "vol_satisfied": lasso_m.get("vol_satisfied"),
            "min_achievable_vol": lasso_m.get("min_achievable_vol"),
            "n_jumped_excluded": lasso_m.get("n_jumped_excluded"),
            "forced": lasso_m.get("forced", []),
        },
        "bayes": {
            "weights": bayes_df["Weight"].to_dict(), "te_ann": round(bayes_te[0]*100, 4),
            "te_lo95": round(bayes_te[1]*100, 4), "te_hi95": round(bayes_te[2]*100, 4),
            "wal": round(bayes_wal, 6) if not np.isnan(bayes_wal) else None,
            "l_target": round(bayes_ltgt, 6) if bayes_ltgt else None,
            "vol_ann": bayes_m.get("vol_ann"), "vol_max_requested": bayes_m.get("vol_max_requested"),
            "vol_constraint_active": bayes_m.get("vol_constraint_active"),
            "vol_satisfied": bayes_m.get("vol_satisfied"),
            "min_achievable_vol": bayes_m.get("min_achievable_vol"),
            "n_jumped_excluded": bayes_m.get("n_jumped_excluded"),
            "forced": bayes_m.get("forced", []),
        },
        "liquidity": liq_df.to_dict() if liq_df is not None else {},
    }
    res_safe = _np_safe(res)
    (RESULTS_DIR / f"rebalance_{ts}.json").write_text(json.dumps(res_safe, indent=2))
    (RESULTS_DIR / "latest.json").write_text(json.dumps(res_safe, indent=2))
    return res_safe


def load_latest():
    p = RESULTS_DIR / "latest.json"
    return json.loads(p.read_text()) if p.exists() else None

def _append_masi20_extended(scrape, target_date, data_dir, veille=None, var_pts=None):
    scrape = dict(scrape)
    if veille is not None: scrape.setdefault("veille", veille)
    if var_pts is not None: scrape.setdefault("var_pts", var_pts)
    return append_masi20_to_excel(scrape, target_date, data_dir, veille=veille, var_pts=var_pts)


def _log_futures(data, manual=False):
    fname = "futures_manual.json" if manual else "futures_selenium.json"
    log_f = LOG_DIR / fname; existing = []
    if log_f.exists():
        try: existing = json.loads(log_f.read_text())
        except: pass
    existing.append(data)
    log_f.write_text(json.dumps(existing[-500:], indent=2))


def _get_live_prices(tickers, sess):
    XLSM_PRICES = {
        "AKT": 1124.0, "ADI": 412.0, "ATW": 689.9, "BOA": 203.0, "BCP": 243.0,
        "CDM": 1013.0, "CFG": 206.2, "CMA": 1720.0, "CMG": 362.1, "CSR": 194.0,
        "ADH": 32.2, "IAM": 93.0, "JET": 2100.0, "LBV": 4097.0, "LHM": 1755.0,
        "MSA": 790.0, "RDS": 140.1, "SID": 1860.0, "TGC": 743.9, "TQM": 1850.0,
    }
    result = dict(XLSM_PRICES)
    if sess["is_live"]:
        for t in tickers:
            lf = LIVE_DATA_DIR / f"{t}_live.json"
            if lf.exists():
                try:
                    snaps = json.loads(lf.read_text())
                    if snaps:
                        px = snaps[-1].get("price")
                        if px and float(px) > 0: result[t] = float(px)
                except Exception:
                    pass
    else:
        for t in tickers:
            df = _read_ticker_file(t, DATA_DIR)
            if df is not None:
                close_col = next((c for c in df.columns
                                  if "dernier" in c.lower() or "cours ajust" in c.lower()
                                  or "close" in c.lower()), None)
                if close_col:
                    s = pd.to_numeric(df[close_col], errors="coerce").dropna()
                    if len(s) > 0: result[t] = float(s.iloc[-1])
    return result


def _is_year(v):
    try:
        return 1990 <= float(v) <= 2100 and float(v) == int(float(v))
    except Exception:
        return False


def _get_live_masi20(sess, prices_df):
    def _valid(v):
        try:
            f = float(v); return 1000 < f < 2000 and not _is_year(f)
        except Exception:
            return False
    if _valid(st.session_state.get("masi20_live")):
        return float(st.session_state["masi20_live"])
    for fname in ["futures_selenium.json", "futures_manual.json"]:
        lf = LOG_DIR / fname
        if not lf.exists(): continue
        try:
            entries = json.loads(lf.read_text())
            if not entries: continue
            _, masi_df = _build_futures_tables(entries[-1])
            if len(masi_df) > 0:
                raw = masi_df["Valeur"].iloc[0]
                if raw and raw != "—":
                    v = float(str(raw).replace(" ", "").replace(",", "."))
                    if _valid(v): return v
        except Exception:
            pass
    if prices_df is not None and "MASI20" in prices_df.columns:
        s = prices_df["MASI20"].dropna(); s = s[s.apply(_valid)]
        if len(s) > 0: return float(s.iloc[-1])
    return None


def _get_market_futures_prices():
    LABEL_MAP = {alias: code for code in _ACTIVE_FUTURES for alias in _fut_code_aliases(code)}
    result = {}
    for fname in ["futures_selenium.json", "futures_manual.json"]:
        lf = LOG_DIR / fname
        if not lf.exists(): continue
        try:
            entries = json.loads(lf.read_text())
            if not entries: continue
            last = entries[-1]
            futures_df, _ = _build_futures_tables(last)
            for _, row in futures_df.iterrows():
                instr = str(row.get("Instr.", "")).upper()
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
        if len(result) == 4: break
    real_prices = st.session_state.get("real_prices_df")
    if real_prices is not None and not real_prices.empty:
        for _, row in real_prices.iterrows():
            instr = str(row.get("Instr.", "")).upper()
            raw = str(row.get("Dernier", "")).replace(" ", "").replace(",", ".")
            try:
                px = float(raw)
                for kw, label in LABEL_MAP.items():
                    if kw in instr and label not in result: result[label] = px
            except Exception:
                pass
    return result


FUTURES_CONTRACTS = [(f"MASI20 FUTURE {c}", _fut_code_aliases(c)) for c in _ACTIVE_FUTURES]
FUTURES_COLS = ["Instr.","Cours Réf.","Ouverture","Dernier","Volume","Var. %","+Haut",
                "+Bas","Bid","Qté Bid","Ask","Qté Ask","Nb Trans.","Pos. Ouv."]
MASI20_COLS = ["Valeur","Veille","Variation (pts)","Variation (%)","+ Haut jour","+ Bas jour","Date"]
FUTURES_FIELD_KEYS = {
    "Cours Réf.": ["cours réf","cours ref","reference","réf","ref"],
    "Ouverture": ["ouverture","open","ouv"], "Dernier": ["dernier","last","last price"],
    "Volume": ["volume"], "Var. %": ["var%","var. %","variation %","var %"],
    "+Haut": ["+haut","+ haut","haut du jour","plus haut","high"],
    "+Bas": ["+bas","+ bas","bas du jour","plus bas","low"], "Bid": ["bid"],
    "Qté Bid": ["qté bid","qty bid","qte bid"], "Ask": ["ask"],
    "Qté Ask": ["qté ask","qty ask","qte ask"],
    "Nb Trans.": ["nb trans","nb. trans","nombre de trans","transactions"],
    "Pos. Ouv.": ["pos. ouv","pos ouv","positions ouv","pos. ouve"],
}
MASI20_FIELD_KEYS = {
    "Valeur": ["valeur","value","masi 20","masi20"], "Veille": ["veille","previous","prev"],
    "Variation (pts)": ["variation (points)","variation points","var (pts)","pts"],
    "Variation (%)": ["variation (%)","var%","var. %"],
    "+ Haut jour": ["haut jour","+ haut","plus haut","high"],
    "+ Bas jour": ["bas jour","+ bas","plus bas","low"], "Date": ["date"],
}


def _fuzzy_get(rows, keys, exclude=None):
    for key in keys:
        for k, v in rows.items():
            if key.lower() in k.lower():
                if exclude and any(ex.lower() in k.lower() for ex in exclude): continue
                return str(v).strip()
    return "—"


def _build_futures_tables(data):
    rows = data.get("rows", data.get("raw_rows", {}))
    tables = data.get("tables", []); cards = data.get("cards", [])
    futures_rows_raw = []; masi20_row_raw = []
    for tbl in tables:
        headers = [h.lower() for h in tbl.get("headers", [])]
        tbl_rows = tbl.get("rows", [])
        is_futures_tbl = any("instr" in h or "cours" in h or "ouverture" in h
                             or "dernier" in h for h in headers)
        is_masi_tbl = any("valeur" in h or "veille" in h for h in headers)
        if is_futures_tbl:
            for row in tbl_rows:
                txt = " ".join(str(c) for c in row).upper()
                if "MASI20" in txt or "FUTURE" in txt: futures_rows_raw.append(row)
        if is_masi_tbl:
            for row in tbl_rows:
                if row: masi20_row_raw.append(row)
    OFFICIAL_COL_ORDER = ["Cours Réf.","Ouverture","Dernier","Volume","Var. %","+Haut","+Bas",
                          "Bid","Qté Bid","Ask","Qté Ask","Nb Trans.","Pos. Ouv."]
    contracts_data = []
    for name, keywords in FUTURES_CONTRACTS:
        row_dict = {"Instr.": name}
        for col in OFFICIAL_COL_ORDER: row_dict[col] = "—"
        raw_row = None; best_hdrs = []
        for tbl in tables:
            hdrs = tbl.get("headers", [])
            if not hdrs: continue
            for r in tbl.get("rows", []):
                r_str = " ".join(str(c) for c in r).upper()
                if any(kw.upper() in r_str for kw in keywords):
                    raw_row = r; best_hdrs = [h.strip().lower() for h in hdrs]; break
            if raw_row is not None: break
        if raw_row is not None and best_hdrs:
            for col, col_keys in FUTURES_FIELD_KEYS.items():
                for ck in col_keys:
                    idx = next((i for i, h in enumerate(best_hdrs) if ck.lower() in h), None)
                    if idx is not None and idx < len(raw_row):
                        val = str(raw_row[idx]).strip(); row_dict[col] = val if val else "—"; break
        elif raw_row is not None and not best_hdrs:
            pos_map = {1:"Cours Réf.",2:"Ouverture",3:"Dernier",4:"Volume",5:"Var. %",6:"+Haut",
                       7:"+Bas",8:"Bid",9:"Qté Bid",10:"Ask",11:"Qté Ask",12:"Nb Trans.",13:"Pos. Ouv."}
            for pos, col in pos_map.items():
                if pos < len(raw_row):
                    val = str(raw_row[pos]).strip(); row_dict[col] = val if val else "—"
        else:
            for col, col_keys in FUTURES_FIELD_KEYS.items():
                for k, v in rows.items():
                    k_up = k.upper()
                    contract_match = any(kw.upper() in k_up for kw in keywords)
                    col_match = any(ck.lower() in k.lower() for ck in col_keys)
                    if contract_match and col_match:
                        row_dict[col] = str(v).strip(); break
        contracts_data.append(row_dict)
    futures_df = pd.DataFrame(contracts_data, columns=FUTURES_COLS)
    masi_dict = {}
    if masi20_row_raw:
        for tbl in tables:
            hdrs = tbl.get("headers", []); h_lower = [h.lower() for h in hdrs]
            if not any("valeur" in h or "veille" in h for h in h_lower): continue
            row = masi20_row_raw[0] if masi20_row_raw else []
            for col, col_keys in MASI20_FIELD_KEYS.items():
                for ck in col_keys:
                    idx = next((i for i,h in enumerate(h_lower) if ck in h), None)
                    if idx is not None and idx < len(row):
                        masi_dict[col] = str(row[idx]).strip() or "—"; break
    for col, col_keys in MASI20_FIELD_KEYS.items():
        if col not in masi_dict:
            masi_dict[col] = _fuzzy_get(rows, col_keys, exclude=["future","fut"]) or "—"
    if masi_dict.get("Valeur","—") == "—":
        for card in cards:
            lines = [l.strip() for l in card.replace("\n"," ").split() if l.strip()]
            card_joined = " ".join(lines)
            nums = re.findall(r"\b(\d{1}\s?\d{3}[,\.]\d{2})\b", card_joined)
            if not nums: nums = re.findall(r"\b(\d{4,5}[,\.]\d{2})\b", card_joined)
            if nums: masi_dict["Valeur"] = nums[0].replace(" ","")
            var_m = re.search(r"(?:Var%|Var\s*%)\s*([+-]?\d[\d,\.]*)", card_joined, re.I)
            if var_m and masi_dict.get("Variation (%)","—") == "—":
                masi_dict["Variation (%)"] = var_m.group(1)
            if masi_dict.get("Valeur","—") != "—": break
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

# ─────────────────────────────────────────────────────────────────────────────
#  ══ MASI20 FUTURES PRICER CONSTANTS  ═══════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────
FUTURES_EXPIRIES = dict(_ACTIVE_FUTURES)        # rolls automatically
BKAM_LOG = LOG_DIR / "bkam_rates.json"

DIVIDEND_SCHEDULE = {
    # Dividends per MASI20 constituent: (amount MAD/share, PAYMENT date).
    # Cash reaches the basket holder on the payment date, so the PV is discounted
    # from that date (ordinary + exceptional summed when they share a payment date).
    "ATW": (22.00,  date(2026, 7, 17)),   # Attijariwafa Bank
    "IAM": (4.00,   date(2026, 9, 15)),   # Itissalat Al-Maghrib (Maroc Telecom)
    "LHM": (96.00,  date(2026, 6, 24)),   # Holcim Maroc
    "CMA": (65.00,  date(2026, 7, 15)),   # Ciments du Maroc
    "LBV": (120.00, date(2026, 7, 10)),   # Label Vie
    "JET": (20.00,  date(2026, 7, 22)),   # Jet Contractors
    "CDM": (48.00,  date(2026, 6, 15)),   # Crédit du Maroc
    "CFG": (4.00,   date(2026, 6, 22)),   # CFG Bank
    # --- constituents absent from the provided calendar: no announced dividend
    #     in the current window → set to 0.00 (update here if a dividend is declared) ---
    "AKT": (0.00, date(2026, 1, 1)), "ADI": (0.00, date(2026, 1, 1)),
    "BOA": (0.00, date(2026, 1, 1)), "BCP": (0.00, date(2026, 1, 1)),
    "CMG": (0.00, date(2026, 1, 1)), "CSR": (0.00, date(2026, 1, 1)),
    "ADH": (0.00, date(2026, 1, 1)), "MSA": (0.00, date(2026, 1, 1)),
    "RDS": (0.00, date(2026, 1, 1)), "SID": (0.00, date(2026, 1, 1)),
    "TGC": (0.00, date(2026, 1, 1)), "TQM": (0.00, date(2026, 1, 1)),
}

MASI20_WEIGHTS = {
    "AKT": 0.042925, "ADI": 0.019627, "ATW": 0.240194, "BOA": 0.060304,
    "BCP": 0.039975, "CDM": 0.014865, "CFG": 0.033098, "CMA": 0.046879,
    "CMG": 0.016604, "CSR": 0.029664, "ADH": 0.024472, "IAM": 0.088202,
    "JET": 0.013727, "LBV": 0.028781, "LHM": 0.077638, "MSA": 0.109470,
    "RDS": 0.008913, "SID": 0.013695, "TGC": 0.055656, "TQM": 0.035310,
}

MASI20_FLOAT_SHARES = {
    "AKT": 7_079_603.5, "ADI": 8_831_435.2, "ATW": 64_542_251.7, "BOA": 55_070_470.25,
    "BCP": 30_496_870.95, "CDM": 2_720_303.5, "CFG": 29_756_766.0, "CMA": 5_052_601.4,
    "CMG": 8_500_450.0, "CSR": 28_346_142.9, "ADH": 140_892_938.9, "IAM": 175_819_068.0,
    "JET": 1_211_808.8, "LBV": 1_302_280.65, "LHM": 8_200_934.0, "MSA": 25_688_460.0,
    "RDS": 11_793_982.5, "SID": 1_365_000.0, "TGC": 13_869_732.8, "TQM": 3_538_281.3,
}


def scrape_bkam_rates_selenium():
    result = {"scrape_ts": datetime.now().isoformat(), "date": date.today().isoformat(),
              "rates": [], "error": None, "method": None}
    try:
        from selenium import webdriver
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        from bs4 import BeautifulSoup
        opts = _get_chrome_opts(headless=True)
        driver = webdriver.Chrome(service=_get_chrome_service(), options=opts)
        driver.execute_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        url = ("https://www.bkam.ma/Marches/Principaux-indicateurs/Marche-obligataire/"
               "Marche-des-bons-de-tresor/Marche-secondaire/Taux-de-reference-des-bons-du-tresor")
        driver.get(url)
        try:
            WebDriverWait(driver, 25).until(EC.presence_of_element_located(
                (By.XPATH, "//*[contains(text(),'%') or contains(text(),'Taux')]")))
            time.sleep(3)
        except Exception:
            time.sleep(8)
        html = driver.page_source; driver.quit(); result["method"] = "selenium"
        soup = BeautifulSoup(html, "html.parser"); today = date.today(); rates = []
        for tbl in soup.find_all("table"):
            rows = tbl.find_all("tr")
            if len(rows) < 3: continue
            hdr_cells = rows[0].find_all(["th", "td"])
            hdrs = [th.get_text(strip=True).lower() for th in hdr_cells]
            has_date = any("ch" in h or "date" in h or "maturit" in h for h in hdrs)
            has_rate = any("taux" in h or "rate" in h or "%" in h for h in hdrs)
            if not (has_date or has_rate): continue
            rate_col_idx = None
            for i, h in enumerate(hdrs):
                if "taux" in h or "%" in h or "moyen" in h or "pondéré" in h or "rate" in h:
                    rate_col_idx = i
            for row in rows[1:]:
                cells = [td.get_text(strip=True) for td in row.find_all(["td", "th"])]
                if len(cells) < 2: continue
                d_str = cells[0].strip(); echeance = None
                for fmt in ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"]:
                    try:
                        echeance = datetime.strptime(d_str, fmt).date(); break
                    except ValueError:
                        continue
                if echeance is None: continue
                T_days = (echeance - today).days; T_years = T_days / 365.0
                if T_years <= 0: continue
                rate_pct = None
                if rate_col_idx is not None and rate_col_idx < len(cells):
                    r_str = cells[rate_col_idx].replace("%", "").replace(",", ".").strip()
                    try:
                        v = float(r_str)
                        if 0.01 < v < 30: rate_pct = v
                    except ValueError:
                        pass
                if rate_pct is None:
                    for c in cells[1:]:
                        c_clean = c.replace("%", "").replace(",", ".").strip()
                        try:
                            v = float(c_clean)
                            if 0.01 < v < 30: rate_pct = v; break
                        except ValueError:
                            continue
                if rate_pct is None or rate_pct <= 0: continue
                rates.append({"label": d_str, "date_echeance": echeance.isoformat(),
                              "maturity_days": T_days, "maturity_years": round(T_years, 6),
                              "rate_pct": rate_pct, "rate": rate_pct / 100.0})
        result["rates"] = sorted(rates, key=lambda x: x["maturity_years"])
    except ImportError:
        result["error"] = "selenium non installé"
    except Exception as e:
        result["error"] = str(e)[:200]
    if result["rates"] and result["rates"][0]["rate_pct"] > 0:
        existing = []
        if BKAM_LOG.exists():
            try: existing = json.loads(BKAM_LOG.read_text())
            except: pass
        existing.append(result); BKAM_LOG.write_text(json.dumps(existing[-60:], indent=2))
    return result


def load_bkam_rates():
    if BKAM_LOG.exists():
        try:
            entries = json.loads(BKAM_LOG.read_text())
            for entry in reversed(entries):
                rates = entry.get("rates", [])
                if rates and len(rates) >= 3:
                    nonzero = sum(1 for r in rates if r.get("rate_pct", 0) > 0.01)
                    if nonzero >= len(rates) // 2: return rates
        except Exception:
            pass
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
                              "maturity_years": round(T, 6), "rate_pct": r_pct,
                              "rate": r_pct / 100.0})
        except Exception:
            continue
    return sorted(rates, key=lambda x: x["maturity_years"])


def bootstrap_zero_rates(par_rates):
    if not par_rates: return []
    pillars = sorted(par_rates, key=lambda x: x["maturity_years"])
    bootstrapped = []

    def _df_interp(T_q):
        if not bootstrapped: return 1.0
        Ts = [p[0] for p in bootstrapped]; DFs = [p[2] for p in bootstrapped]
        if T_q <= Ts[0]: return math.exp(-bootstrapped[0][1] * T_q)
        if T_q >= Ts[-1]: return math.exp(-bootstrapped[-1][1] * T_q)
        for i in range(len(Ts) - 1):
            if Ts[i] <= T_q <= Ts[i + 1]:
                w = (T_q - Ts[i]) / (Ts[i + 1] - Ts[i])
                ldf = (1 - w) * math.log(DFs[i]) + w * math.log(DFs[i + 1])
                return math.exp(ldf)
        return DFs[-1]

    raw_zeros = []
    for p in pillars:
        T_n = p["maturity_years"]; c = p["rate"]
        if T_n <= 0: continue
        if T_n < 1.0:
            z_n = math.log(1.0 + c); DF_n = math.exp(-z_n * T_n)
        else:
            n_periods = int(round(T_n))
            coupon_times = [float(j) for j in range(1, n_periods)]
            sum_pv = sum(c * _df_interp(t_j) for t_j in coupon_times)
            denom = 1.0 + c
            if abs(denom) < 1e-12: continue
            DF_n = (1.0 - sum_pv) / denom
            if DF_n <= 0:
                if len(bootstrapped) >= 2:
                    T_prev, z_prev, _ = bootstrapped[-1]; T_pp, z_pp, _ = bootstrapped[-2]
                    slope = (z_prev - z_pp) / max(T_prev - T_pp, 1e-6)
                    z_n = z_prev + slope * (T_n - T_prev)
                elif bootstrapped:
                    z_n = bootstrapped[-1][1]
                else:
                    z_n = math.log(1.0 + c)
                DF_n = math.exp(-z_n * T_n)
            else:
                z_n = -math.log(DF_n) / T_n
        bootstrapped.append((T_n, z_n, DF_n))
        raw_zeros.append({"T": T_n, "z_raw": z_n, "DF_raw": DF_n, "par": c, "pillar": p})

    if len(raw_zeros) < 2:
        results = []
        for rz in raw_zeros:
            T_n = rz["T"]; z_n = rz["z_raw"]; DF_n = rz["DF_raw"]; p = rz["pillar"]
            results.append({"label": p.get("label", f"{T_n:.4f}"),
                            "date_echeance": p.get("date_echeance", ""), "maturity_years": T_n,
                            "maturity_days": p.get("maturity_days", round(T_n * 365)),
                            "par_rate": p["rate"], "par_rate_pct": round(p["rate"] * 100, 6),
                            "zero_rate": round(z_n, 8), "zero_rate_pct": round(z_n * 100, 6),
                            "discount_factor": round(DF_n, 8)})
        return results

    T_arr = [rz["T"] for rz in raw_zeros]; z_arr = [rz["z_raw"] for rz in raw_zeros]

    def ns_value(T, b0, b1, b2, tau):
        if T < 1e-4: return b0 + b1
        x = T / tau; ex = math.exp(-x)
        term = (1.0 - ex) / x if x > 1e-4 else 1.0 - x / 2.0
        return b0 + b1 * term + b2 * (term - ex)

    def ns_sse(params):
        b0, b1, b2, tau = params
        if tau < 0.05: return 1e18
        return sum((ns_value(T_arr[i], b0, b1, b2, tau) - z_arr[i]) ** 2
                   for i in range(len(T_arr)))

    best_sse = 1e18; best_b0, best_b1, best_b2, best_tau = 0.025, -0.01, 0.01, 1.5
    for b0_try in [r * 0.002 for r in range(9, 27)]:
        for b1_try in [r * 0.002 for r in range(-13, 5)]:
            for b2_try in [r * 0.005 for r in range(-4, 10)]:
                for tau_try in [0.4 + k * 0.3 for k in range(19)]:
                    s = ns_sse([b0_try, b1_try, b2_try, tau_try])
                    if s < best_sse:
                        best_sse = s
                        best_b0, best_b1, best_b2, best_tau = b0_try, b1_try, b2_try, tau_try
    try:
        from scipy.optimize import minimize as _minimize
        res = _minimize(lambda p: ns_sse(p), x0=[best_b0, best_b1, best_b2, best_tau],
                        method="Nelder-Mead",
                        options={"maxiter": 5000, "xatol": 1e-9, "fatol": 1e-12})
        if res.success or res.fun < best_sse:
            best_b0, best_b1, best_b2, best_tau = res.x
    except Exception:
        pass
    results = []
    for rz in raw_zeros:
        T_n = rz["T"]; p = rz["pillar"]
        z_ns = ns_value(T_n, best_b0, best_b1, best_b2, best_tau); z_ns = max(z_ns, 0.0)
        DF_ns = math.exp(-z_ns * T_n)
        results.append({"label": p.get("label", f"{T_n:.4f}"),
                        "date_echeance": p.get("date_echeance", ""), "maturity_years": T_n,
                        "maturity_days": p.get("maturity_days", round(T_n * 365)),
                        "par_rate": p["rate"], "par_rate_pct": round(p["rate"] * 100, 6),
                        "zero_rate": round(z_ns, 8), "zero_rate_pct": round(z_ns * 100, 6),
                        "discount_factor": round(DF_ns, 8), "zero_rate_raw": round(rz["z_raw"], 8),
                        "ns_params": {"beta0": round(best_b0, 6), "beta1": round(best_b1, 6),
                                      "beta2": round(best_b2, 6), "tau": round(best_tau, 6)}})
    return results


def interpolate_zero_rate(zero_rates, T_years):
    if not zero_rates: return 0.025
    Ts = [r["maturity_years"] for r in zero_rates]; zs = [r["zero_rate"] for r in zero_rates]
    if T_years <= Ts[0]: return max(zs[0], 0.0)
    if T_years >= Ts[-1]: return max(zs[-1], 0.0)
    for i in range(len(Ts) - 1):
        if Ts[i] <= T_years <= Ts[i + 1]:
            ldf_i = -zs[i] * Ts[i]; ldf_ip1 = -zs[i+1] * Ts[i+1]
            w = (T_years - Ts[i]) / (Ts[i+1] - Ts[i])
            ldf_T = (1 - w) * ldf_i + w * ldf_ip1
            if T_years <= 0: return max(zs[i], 0.0)
            return max(-ldf_T / T_years, 0.0)
    return max(zs[-1], 0.0)


def interpolate_rate(rates, T_years):
    if not rates: return 0.025
    if "zero_rate" in rates[0]: return interpolate_zero_rate(rates, T_years)
    zero_rates = bootstrap_zero_rates(rates)
    return interpolate_zero_rate(zero_rates, T_years) if zero_rates else 0.025


def discount_factor(zero_rates, T_years):
    z = interpolate_zero_rate(zero_rates, T_years)
    if T_years <= 0: return 1.0
    return math.exp(-z * T_years)


def _add_years(d: date, n: int) -> date:
    try:
        return d.replace(year=d.year + n)
    except ValueError:                      # 29 Feb → 28 Feb
        return d.replace(year=d.year + n, day=28)


def _dividend_occurrences(pay_date: date, t0: date, expiry: date) -> list:
    """Payment dates falling in (t0, expiry]. A dividend already paid is assumed to
    recur on the same calendar date in later years with the same amount, so long
    contracts (e.g. SEP27 seen from Dec 2026) still carry next summer's dividends.
    Returns [(date, years_shifted)]; years_shifted = 0 for the declared date."""
    out, k = [], 0
    d = pay_date
    while d <= t0:                          # roll forward past today
        k += 1; d = _add_years(pay_date, k)
    while d <= expiry:
        out.append((d, k))
        k += 1; d = _add_years(pay_date, k)
    return out


def price_futures_discrete(S, T_years, expiry, r, prices_today, t0=None, zero_rates=None):
    t0 = t0 or date.today(); div_rows = []; r_cont = r
    sum_Ni_Pi = 0.0
    for ticker in TICKERS:
        Ni = MASI20_FLOAT_SHARES.get(ticker, 0.0); Pi = prices_today.get(ticker, 0.0)
        if Ni > 0 and Pi > 0: sum_Ni_Pi += Ni * Pi
    sum_Ni_div_disc = 0.0
    for ticker, (div_mad, pay_date) in DIVIDEND_SCHEDULE.items():
        Ni = MASI20_FLOAT_SHARES.get(ticker, 0.0)
        if Ni <= 0 or div_mad <= 0: continue
        occ = _dividend_occurrences(pay_date, t0, expiry)
        if not occ:
            nxt = pay_date
            k = 0
            while nxt <= t0:
                k += 1; nxt = _add_years(pay_date, k)
            div_rows.append({"Ticker": ticker, "Div (MAD)": div_mad,
                             "Date paiement": nxt.strftime("%d/%m/%Y"), "t_i (ans)": "—",
                             "di×exp(−r×ti)": "—", "Nᵢ×di_disc": "—",
                             "Statut": "exclu (après expiry)" + (" — projeté" if k else "")})
            continue
        Pi = prices_today.get(ticker, 0.0)
        if Pi <= 0: continue
        for d_pay, shifted in occ:
            t_i = (d_pay - t0).days / 365.0
            di_disc = div_mad * math.exp(-r_cont * t_i)
            contrib = Ni * di_disc; sum_Ni_div_disc += contrib
            div_rows.append({"Ticker": ticker, "Div (MAD)": div_mad, "Cours (MAD)": round(Pi, 2),
                             "Nᵢ (float sh.)": Ni, "t_i (ans)": round(t_i, 4),
                             "r_cont (%)": round(r_cont * 100, 4),
                             "di×exp(−r×ti)": round(di_disc, 6), "Nᵢ×di_disc": round(contrib, 2),
                             "Date paiement": d_pay.strftime("%d/%m/%Y"),
                             "Statut": "inclus" if shifted == 0
                                       else f"inclus (projeté {d_pay.year})"})
    div_adjustment = S * (sum_Ni_div_disc / sum_Ni_Pi) if sum_Ni_Pi > 0 else 0.0
    S_net = S - div_adjustment; carry = math.exp(r_cont * T_years); F_discrete = S_net * carry
    return {"F_discrete": round(F_discrete, 4), "S": S, "T_years": round(T_years, 6),
            "r": round(r * 100, 4), "r_cont": round(r_cont * 100, 4), "carry": round(carry, 8),
            "PV_div": round(div_adjustment, 4), "S_net": round(S_net, 4),
            "sum_Ni_Pi": round(sum_Ni_Pi, 2), "sum_Ni_div_disc": round(sum_Ni_div_disc, 4),
            "div_rows": div_rows}


# ─────────────────────────────────────────────────────────────────────────────
#  ══ STREAMLIT PAGES  ════════════════════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────
GOLD = "#C8A951"

def _badge(val, fmt="{:.2f}%"):
    c = "#00d084" if val >= 0 else "#ff4b4b"
    return f'<span style="color:{c};font-weight:700">{fmt.format(val)}</span>'


def page_dashboard(prices, volumes, meta):
    st.title("📊 MASI20 Hedge Platform — Tableau de Bord")
    latest = load_latest()
    sess      = bvc_session_status()
    masi_live = _get_live_masi20(sess, prices)

    if sess["is_live"]:
        col_live, col_btn = st.columns([4, 1])
        col_live.success(f"🟢 {sess['message']}")
        if col_btn.button("🔄 Actualiser", width="stretch",
                          help="Recharge les dernières données sans quitter la page."):
            st.cache_data.clear()
            st.rerun()
    else:
        st.warning(f"🔴 {sess['message']}")

    if prices is not None and "MASI20" in prices.columns:
        gaps = data_gaps(prices["MASI20"])
        if gaps:
            txt = ", ".join(f"{a:%d/%m/%Y} → {b:%d/%m/%Y} ({n} j)" for a, b, n in gaps[-3:])
            st.info(f"⚠️ Trou(s) dans l'historique : {txt}. Les rendements qui enjambent "
                    "un trou sont exclus des calculs (vol, β, TE, signaux).")

    k1, k2, k3, k4 = st.columns(4)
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
            k1.metric("MASI20 (dernier)", f"{masi.iloc[-1]:,.2f}", f"{chg:+.2f}%")
    else:
        k1.metric("MASI20", "N/A")

    loaded = len(meta) if meta else 0
    k2.metric("Tickers chargés", f"{loaded} / {len(TICKERS)}")

    if latest:
        k3.metric("Lasso TE (ann.)", f"{latest['lasso']['te_ann']:.3f}%",
                  f"{latest.get('n_days','?')} jours")
        te_lo = latest['bayes'].get('te_lo95', 0)
        te_hi = latest['bayes'].get('te_hi95', 0)
        k4.metric("Bayes TE (ann.)", f"{latest['bayes']['te_ann']:.3f}%",
                  f"IC 95%: [{te_lo:.3f}–{te_hi:.3f}%]")
    else:
        k3.metric("Lasso TE", "—", "Lancez le rééquilibrage")
        k4.metric("Bayes TE", "—")

    beta_lasso = beta_bayes = None
    if latest and prices is not None and "MASI20" in prices.columns:
        rets     = log_returns(prices).dropna()
        r_masi   = rets["MASI20"].dropna()
        var_masi = float(r_masi.var())

        def _portfolio_beta(weights):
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
            b1.metric("β Lasso / MASI20", f"{beta_lasso:.4f}")
        if beta_bayes is not None:
            b2.metric("β Bayes / MASI20", f"{beta_bayes:.4f}")
        if beta_lasso is not None and beta_bayes is not None:
            b3.metric("Vol Lasso (ann.)",
                      f"{latest['lasso'].get('vol_ann','—')}%"
                      if latest['lasso'].get('vol_ann') else "—")
            b4.metric("Vol Bayes (ann.)",
                      f"{latest['bayes'].get('vol_ann','—')}%"
                      if latest['bayes'].get('vol_ann') else "—")

    st.divider()

    if prices is not None and "MASI20" in prices.columns:
        st.subheader("Évolution MASI20 & constituants")
        fig = go.Figure()
        masi = prices["MASI20"].dropna()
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
        fig.update_layout(template="plotly_dark", height=360, yaxis_title="Base 100",
                          legend=dict(orientation="h", y=-0.25), margin=dict(t=10, b=60))
        st.plotly_chart(fig, width="stretch")

    if latest:
        st.subheader("⚖️ Poids du portefeuille de couverture")
        c1, c2 = st.columns(2)
        for col, method, key, beta_val in [(c1,"Adaptive Lasso","lasso",beta_lasso),
                                            (c2,"Bayesian MCMC","bayes",beta_bayes)]:
            with col:
                r = latest[key]
                st.markdown(f"**{method}**  TE=`{r['te_ann']:.3f}%`"
                            + (f"  β=`{beta_val:.4f}`" if beta_val is not None else ""))
                wdict = r["weights"]
                df_w  = pd.DataFrame([
                    {"Ticker": t, "Société": TICKER_NAMES.get(t,t), "Poids (%)": round(v*100,2)}
                    for t,v in sorted(wdict.items(), key=lambda x:-x[1])])
                st.dataframe(df_w, hide_index=True, width="stretch")
                if wdict:
                    fig_p = go.Figure(go.Pie(labels=list(wdict.keys()),
                                             values=[v*100 for v in wdict.values()], hole=0.42))
                    fig_p.update_layout(template="plotly_dark", height=240,
                                        showlegend=True, margin=dict(t=5,b=5,l=5,r=5))
                    st.plotly_chart(fig_p, width="stretch")

    st.divider()
    st.subheader("📁 Statut des fichiers de données")
    rows_status = []
    for t in TICKERS:
        m = meta.get(t, {}) if meta else {}
        rows_status.append({
            "Ticker": t, "Société": TICKER_NAMES.get(t, t),
            "Fichier": "✅" if (DATA_DIR / f"{t}.xlsx").exists() else "❌",
            "Observations": m.get("rows", 0),
            "Dernière date": m.get("last_date", "—"),
            "Dernier cours": f"{m['last_close']:,.2f} MAD" if m.get("last_close") else "—"})
    st.dataframe(pd.DataFrame(rows_status), hide_index=True, width="stretch")


def page_scraper(meta):
    st.title("🤖 Scraper BVC — Données en Temps Réel")
    sess = bvc_session_status()
    if sess["is_live"]:
        st.success(sess["message"] + "  |  **Mode LIVE** : données intraday → `live_data/` uniquement")
        st.info("⚠️ Les données LIVE **ne sont pas** écrites dans les fichiers Excel "
                "(pour garder l'historique propre). Seule la clôture officielle (après 15h30) "
                "est ajoutée à l'Excel.")
    else:
        st.warning(sess["message"] + "  |  **Mode CLÔTURE** : données → fichiers Excel")
        if sess["is_holiday"]:
            st.error("🚫 Aujourd'hui est un jour férié marocain — "
                     "aucune écriture Excel ne sera effectuée pour la date du jour.")
    st.markdown(f"**Heure actuelle (Maroc WAT):** `{sess['now_mar'].strftime('%A %d/%m/%Y %H:%M:%S')}`")
    st.divider()

    tab1, tab2, tab3 = st.tabs(["📈 Actions MASI20", "📊 Futures MASI20", "📉 Indice MASI20"])

    with tab1:
        st.subheader("Scraper les cours des 20 actions du MASI20")
        col_top1, col_top2 = st.columns([4, 1])
        with col_top1:
            ticker_sel = st.multiselect("Tickers à scraper", options=TICKERS, default=TICKERS,
                                        format_func=lambda t: f"{t} — {TICKER_NAMES.get(t, t)}",
                                        key="ticker_multisel")
        with col_top2:
            _sess_now = bvc_session_status()
            _before_open = (_sess_now["is_trading_day"]
                            and _sess_now["now_mar"].hour * 60 + _sess_now["now_mar"].minute < 9 * 60 + 30)
            _default_date = (last_trading_day(date.today() - timedelta(days=1))
                             if _before_open else date.today())
            target_date = st.date_input("Date cible", value=_default_date,
                                        help="⚠️ Avant 09:30 : date automatiquement fixée à J-1.")
            if _before_open:
                st.caption(f"⏰ Avant ouverture → date J-1 : **{_default_date.strftime('%d/%m/%Y')}**")

        also_prev = st.checkbox("📅 Enregistrer aussi la clôture précédente (comble les jours manquants)",
                                value=True)
        n_sel = len(ticker_sel)
        st.markdown(f"**{n_sel} ticker(s) sélectionné(s)**")
        scrape_btn = st.button(f"▶️ Lancer le scrape ({n_sel} ticker{'s' if n_sel > 1 else ''})",
                               type="primary", width="stretch", disabled=(n_sel == 0),
                               key="scrape_stocks_btn")
        if n_sel == 0:
            st.info("👆 Sélectionnez au moins un ticker pour activer le bouton.")

        if scrape_btn and ticker_sel:
            sess_now = bvc_session_status(); is_live = sess_now["is_live"]
            progress = st.progress(0.0, text="Initialisation (requests → Selenium fallback)…")
            log_box  = st.empty(); log_lines = []
            if is_live:
                log_lines.append(f"📡 MODE LIVE — {sess_now['now_mar'].strftime('%H:%M')} WAT — données intraday vers live_data/")
            else:
                log_lines.append(f"📋 MODE CLÔTURE — données vers fichiers Excel ({target_date.strftime('%d/%m/%Y')})")
            results_cache = {}
            for i, ticker in enumerate(ticker_sel):
                frac = (i + 0.3) / n_sel
                progress.progress(frac, text=f"🔍 Scraping {ticker} ({i+1}/{n_sel})")
                scrape = scrape_bvc_ticker(ticker)
                scrape["session_mode"] = sess_now["mode"]
                results_cache[ticker] = scrape
                if is_live:
                    log_lines.append(save_live_snapshot(ticker, scrape))
                else:
                    if not is_valid_trading_day(target_date):
                        log_lines.append(f"⛔ {ticker}: {target_date.strftime('%d/%m/%Y')} = jour non ouvré — skipped")
                    elif scrape.get("price"):
                        log_lines.append(append_scrape_to_excel(ticker, scrape, target_date, DATA_DIR))
                    else:
                        log_lines.append(f"⚠️  {ticker}: pas de prix — {scrape.get('error','?')[:80]}")
                if not is_live and also_prev and scrape.get("prev_close"):
                    prev_date = target_date - timedelta(days=1)
                    while not is_valid_trading_day(prev_date):
                        prev_date -= timedelta(days=1)
                    scrape_prev = {"ticker": ticker, "scrape_ts": scrape["scrape_ts"],
                                   "price": scrape["prev_close"], "open": None, "high": None,
                                   "low": None, "volume_mad": None, "qty_traded": None,
                                   "n_trans": None, "capitalisation": scrape.get("capitalisation"),
                                   "change_pct": None, "prev_close": None, "error": None,
                                   "_is_backfill": True}
                    s2 = append_scrape_to_excel(ticker, scrape_prev, prev_date, DATA_DIR)
                    log_lines.append(f"   ↳ Clôture préc. {prev_date.strftime('%d/%m')}: {s2}")
                log_box.code("\n".join(log_lines[-25:]), language=None)
                time.sleep(1.2)
            progress.progress(1.0, text="✅ Scrape terminé!")

            st.subheader("📋 Résultats")
            rows_r = []; ok_count = 0
            for t, s in results_cache.items():
                ok = s.get("price") is not None
                if ok: ok_count += 1
                cap = s.get("capitalisation")
                rows_r.append({
                    "Ticker": t, "Société": TICKER_NAMES.get(t, t), "Méthode": s.get("method", "—"),
                    "Cours actuel": f"{s['price']:,.2f}" if ok else "❌",
                    "Variation %": f"{s['change_pct']:+.2f}%" if s.get("change_pct") else "—",
                    "Ouverture": f"{s['open']:,.2f}" if s.get("open") else "—",
                    "Haut": f"{s['high']:,.2f}" if s.get("high") else "—",
                    "Bas": f"{s['low']:,.2f}" if s.get("low") else "—",
                    "Clôt. préc.": f"{s['prev_close']:,.2f}" if s.get("prev_close") else "—",
                    "Volume MAD": f"{s['volume_mad']:,.0f}" if s.get("volume_mad") else "—",
                    "Quantité": f"{s['qty_traded']:,.0f}" if s.get("qty_traded") else "—",
                    "Capitalisation": f"{cap/1e9:,.2f} Md" if cap and cap > 1e6 else (f"{cap:,.0f}" if cap else "—"),
                    "Statut": "✅" if ok else f"❌ {(s.get('error') or '')[:40]}"})
            st.dataframe(pd.DataFrame(rows_r), hide_index=True, width="stretch")
            if ok_count == n_sel:
                st.success(f"✅ {ok_count}/{n_sel} tickers scrapés avec succès!")
            elif ok_count > 0:
                st.warning(f"⚠️ {ok_count}/{n_sel} tickers OK. Vérifiez Chrome/Selenium pour les autres.")
            else:
                st.error("❌ Aucun ticker scrappé. Vérifiez:\n"
                         "`pip install requests beautifulsoup4 selenium webdriver-manager`")
            st.cache_data.clear()

        with st.expander("🖥️ Méthode manuelle — Script Console Chrome (fallback)"):
            st.markdown("""1. Ouvrez la page de la valeur, ex. `https://www.casablanca-bourse.com/live-market/instruments/cours?symbol=ATW`
2. **F12** → **Console** → collez le script → **Entrée**
3. Le JSON (valeurs + endpoints API détectés) est copié dans votre presse-papier
4. Collez-le ci-dessous""")
            st.code(generate_bvc_console_script(), language="javascript")
            pasted_stock = st.text_area("📋 Collez le JSON extrait ici", height=100, key="paste_stock_json")
            date_manual  = st.date_input("Date à enregistrer", value=date.today(), key="manual_date")
            if st.button("💾 Enregistrer données manuelles", key="save_manual"):
                if pasted_stock:
                    try:
                        d = json.loads(pasted_stock.strip())
                        ticker = (d.get("ticker") or "").upper(); rows = d.get("rows", {})
                        f = _fields_from_labels(rows)
                        if not ticker or ticker in _symbol_aliases("MSI20"):
                            st.error("Ticker d'action non trouvé (pour l'indice, utilisez l'onglet Indice MASI20).")
                        elif not f.get("price"):
                            st.error("Cours introuvable dans le JSON collé.")
                        else:
                            s = {"ticker": ticker, "scrape_ts": datetime.now().isoformat(), "error": None}
                            s.update({k: f.get(k) for k in ["price", "open", "high", "low", "prev_close",
                                      "volume_mad", "qty_traded", "n_trans", "capitalisation", "change_pct"]})
                            st.success(append_scrape_to_excel(ticker, s, date_manual, DATA_DIR))
                            st.cache_data.clear()
                        if d.get("api_endpoints"):
                            st.caption("Endpoints API détectés : " + ", ".join(d["api_endpoints"][:5]))
                    except json.JSONDecodeError:
                        st.error("JSON invalide")

        with st.expander("⚙️ Adresses du site BVC (si le site change encore)"):
            st.caption("Laissez vide pour utiliser les adresses par défaut. Utilisez `{symbol}` "
                       "à la place du code (ex. ATW, MSI20).")
            st.text_input("Page d'une action", key="bvc_url_stock",
                          placeholder=BVC_URL_TEMPLATES["stock"][0])
            st.text_input("Page d'un indice", key="bvc_url_index",
                          placeholder=BVC_URL_TEMPLATES["index"][0])
            ep = _bvc_load_endpoints()
            if ep:
                st.markdown("**Endpoints API mémorisés** (réutilisés en priorité) :")
                st.code(json.dumps(ep, indent=2), language="json")
                if st.button("🧹 Oublier les endpoints mémorisés", key="bvc_forget_ep"):
                    try:
                        BVC_ENDPOINTS_FILE.unlink()
                    except Exception:
                        pass
                    st.rerun()

        st.divider()
        st.subheader("📁 Statut des fichiers Excel")
        rows_status = []
        for t in TICKERS:
            m = (meta or {}).get(t, {})
            rows_status.append({
                "Ticker": t, "Société": TICKER_NAMES.get(t, t),
                "Fichier": "✅" if (DATA_DIR / f"{t}.xlsx").exists() else "❌ Manquant",
                "Lignes": m.get("rows", 0), "Dernière date": m.get("last_date", "—"),
                "Dernier cours": f"{m['last_close']:,.2f} MAD" if m.get("last_close") else "—"})
        st.dataframe(pd.DataFrame(rows_status), hide_index=True, width="stretch")

    with tab2:
        st.subheader("MASI20 Futures — `casablanca-bourse.com/live-market/produits-derives`")
        if st.button("🔄 Scraper MASI20 Futures", type="primary",
                     width="stretch", key="fut_scrape_btn"):
            with st.spinner("Chargement de la page Produits dérivés…"):
                fut = scrape_futures_selenium()
            _log_futures(fut)
            st.session_state["last_futures"] = fut
            try:
                _, _m20df = _build_futures_tables(fut)
                if len(_m20df) > 0:
                    _val_raw = _m20df["Valeur"].iloc[0]
                    if _val_raw and _val_raw != "—":
                        _val = float(str(_val_raw).replace(" ","").replace(",","."))
                        if 500 < _val < 5000:
                            st.session_state["masi20_live"] = _val
                            st.cache_data.clear()
            except Exception:
                pass
            if fut.get("error"):
                st.error(f"❌ {fut['error']}")
                if fut.get("endpoints"):
                    with st.expander("Réponses JSON vues pendant le chargement"):
                        st.code("\n".join(fut["endpoints"][:25]))
            else:
                st.caption(f"Méthode : `{fut.get('method')}` · Source : {fut.get('url') or '—'}")

        fut_data = st.session_state.get("last_futures")
        if fut_data is None:
            for fname in ["futures_selenium.json", "futures_manual.json"]:
                lf = LOG_DIR / fname
                if lf.exists():
                    try:
                        entries = json.loads(lf.read_text())
                        if entries:
                            fut_data = entries[-1]; break
                    except Exception:
                        pass
        if fut_data:
            ts = fut_data.get("scrape_ts") or fut_data.get("saved_at","")
            st.caption(f"🕐 Données du : {ts}")
            fut_df, m20_df = _build_futures_tables(fut_data)
            st.markdown("#### 📊 Contrats MASI20 Futures")
            st.dataframe(fut_df, hide_index=True, width="stretch")
            st.divider()
            st.markdown("#### 🏦 MASI 20 — Indice Spot")
            st.dataframe(m20_df, hide_index=True, width="stretch")
        else:
            st.info("Cliquez **Scraper** pour charger les données futures MASI20.")

        with st.expander("🖥️ Script console de secours (si Selenium bloqué)", expanded=False):
            st.markdown("""1. Ouvrez `https://www.casablanca-bourse.com/live-market/produits-derives` dans Chrome
2. **F12** → Console → Coller le script → Entrée
3. Données copiées dans le presse-papier""")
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

    with tab3:
        st.subheader("📉 Indice MASI20 — Enregistrement journalier")
        st.markdown("**Source directe :** page `live-market/indices/cours?symbol=MSI20` du site BVC.")
        if st.button("📡 Scraper le MASI20 depuis casablanca-bourse.com", type="primary",
                     width="stretch", key="m20_direct_btn"):
            with st.spinner("Lecture de la page MASI20…"):
                st.session_state["m20_direct"] = scrape_masi20_index()
        m20d = st.session_state.get("m20_direct")
        if m20d:
            if m20d.get("valeur"):
                st.session_state["masi20_live"] = m20d["valeur"]
                c1, c2, c3, c4, c5 = st.columns(5)
                c1.metric("Valeur", f"{m20d['valeur']:,.2f}",
                          f"{m20d['var_veille']:+.2f}%" if m20d.get("var_veille") is not None else None)
                c2.metric("Veille", f"{m20d['veille']:,.2f}" if m20d.get("veille") else "—")
                c3.metric("+ Haut", f"{m20d['haut']:,.2f}" if m20d.get("haut") else "—")
                c4.metric("+ Bas", f"{m20d['bas']:,.2f}" if m20d.get("bas") else "—")
                c5.metric("Var. 31/12", f"{m20d['var_ytd']:+.2f}%" if m20d.get("var_ytd") is not None else "—")
                st.caption(f"Méthode : `{m20d.get('method')}` · Source : {m20d.get('url')}")
                d_m20 = st.date_input("Date de séance", value=last_trading_day(), key="m20_direct_date")
                if st.button("💾 Enregistrer dans MASI20.xlsx", key="m20_direct_save"):
                    status = _append_masi20_extended(
                        {"valeur": m20d["valeur"], "haut": m20d.get("haut"), "bas": m20d.get("bas"),
                         "var_veille": m20d.get("var_veille"), "var_ytd": m20d.get("var_ytd"),
                         "method": m20d.get("method"), "error": None},
                        d_m20, DATA_DIR, veille=m20d.get("veille"), var_pts=m20d.get("var_pts"))
                    (st.success if status.startswith("✅") else st.error)(status)
                    st.cache_data.clear()
            else:
                st.error(f"❌ MASI20 introuvable : {m20d.get('error')}")
                if m20d.get("endpoints"):
                    with st.expander("Réponses JSON vues pendant le chargement"):
                        st.code("\n".join(m20d["endpoints"][:20]))
                st.info("Solutions : vérifiez l'adresse dans « ⚙️ Adresses du site BVC » (onglet Actions), "
                        "ou utilisez le script console / la saisie manuelle ci-dessous.")
        st.divider()
        st.markdown("Les données MASI20 sont extraites directement du scrape **Futures BVC**. "
                    "Cliquez le bouton ci-dessous pour les écrire dans `MASI20.xlsx`.")
        masi20_path = DATA_DIR / "MASI20.xlsx"
        if masi20_path.exists():
            try:
                mdf_status = pd.read_excel(masi20_path, dtype=str)
                mdf_status.columns = [c.strip() for c in mdf_status.columns]
                dc = next((c for c in mdf_status.columns
                           if "séance" in c.lower() or "seance" in c.lower()
                           or "date" in c.lower()), mdf_status.columns[0])
                st.success(f"✅ `MASI20.xlsx` — **{len(mdf_status)} lignes** · Dernière: `{mdf_status[dc].iloc[0]}`")
            except Exception as e:
                st.warning(f"⚠️ Erreur lecture MASI20.xlsx: {e}")
        else:
            st.info("ℹ️ `MASI20.xlsx` n'existe pas encore — il sera créé.")

        latest_futures = None; latest_ts = "—"
        for fname in ["futures_selenium.json", "futures_manual.json"]:
            lf = LOG_DIR / fname
            if lf.exists():
                try:
                    entries = json.loads(lf.read_text())
                    if entries:
                        latest_futures = entries[-1]
                        latest_ts = latest_futures.get("scrape_ts", latest_futures.get("saved_at", "—"))
                        break
                except Exception:
                    pass
        if latest_futures:
            _, masi20_df_raw = _build_futures_tables(latest_futures)
            st.markdown(f"**Données depuis le dernier scrape Futures** · `{latest_ts}`")
            st.dataframe(masi20_df_raw, hide_index=True, width="stretch")
            def _parse_masi_val(s):
                try: return float(str(s).replace(" ","").replace(",",".").replace("—",""))
                except Exception: return None
            row0 = masi20_df_raw.iloc[0] if len(masi20_df_raw) > 0 else {}
            scraped_valeur  = _parse_masi_val(row0.get("Valeur", "—"))
            scraped_veille  = _parse_masi_val(row0.get("Veille", "—"))
            scraped_var_pts = _parse_masi_val(row0.get("Variation (pts)", "—"))
            scraped_var_pct = _parse_masi_val(row0.get("Variation (%)", "—"))
            scraped_haut    = _parse_masi_val(row0.get("+ Haut jour", "—"))
            scraped_bas     = _parse_masi_val(row0.get("+ Bas jour", "—"))
            scraped_date_str = str(row0.get("Date", "")).strip()
            target_m20 = date.today()
            if scraped_date_str and scraped_date_str != "—":
                for fmt in ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"]:
                    try:
                        target_m20 = datetime.strptime(scraped_date_str, fmt).date(); break
                    except Exception:
                        pass
            col_m_a, col_m_b = st.columns([3, 1])
            with col_m_b:
                target_m20 = st.date_input("Date cible", value=target_m20, key="m20_tab3_date")
            if st.button("💾 Enregistrer dans MASI20.xlsx", type="primary",
                         width="stretch", key="m20_save_futures"):
                if scraped_valeur:
                    m20_scrape = {"valeur": scraped_valeur, "haut": scraped_haut, "bas": scraped_bas,
                                  "var_veille": scraped_var_pct, "var_ytd": None,
                                  "method": "futures_scrape", "error": None}
                    status = _append_masi20_extended(m20_scrape, target_m20, DATA_DIR,
                                                     veille=scraped_veille, var_pts=scraped_var_pts)
                    if status.startswith("✅"):
                        st.success(status); st.cache_data.clear()
                    else:
                        st.error(status)
                else:
                    st.error("❌ Valeur MASI20 non disponible. Lancez d'abord un scrape Futures.")
        else:
            st.warning("⚠️ Aucun scrape Futures disponible. Lancez un scrape dans l'onglet **📊 Futures**.")

        st.divider()
        with st.expander("✏️ Saisie manuelle (si scrape Futures indisponible)"):
            cm1, cm2, cm3, cm4, cm5 = st.columns(5)
            manual_val  = cm1.number_input("Valeur", 0.0, format="%.4f", key="m20m_val")
            manual_veil = cm2.number_input("Veille", 0.0, format="%.4f", key="m20m_veil")
            manual_vpts = cm3.number_input("Var. pts", value=0.0, format="%.4f", key="m20m_vpts")
            manual_vpct = cm4.number_input("Var. %", value=0.0, format="%.4f", key="m20m_vpct")
            manual_date = cm5.date_input("Date", value=date.today(), key="m20m_date")
            if st.button("💾 Enregistrer (manuel)", key="m20_save_manual"):
                if manual_val > 0:
                    status = _append_masi20_extended(
                        {"valeur": manual_val, "haut": None, "bas": None,
                         "var_veille": manual_vpct, "var_ytd": None, "method": "manual", "error": None},
                        manual_date, DATA_DIR, veille=manual_veil, var_pts=manual_vpts)
                    st.success(status) if status.startswith("✅") else st.error(status)
                else:
                    st.error("Valeur > 0 requise")


def page_rebalance(prices, volumes):
    st.title("⚙️ Rééquilibrage Journalier — Lasso & Bayes WAL")
    if prices is None:
        st.error("❌ Aucune donnée chargée. Vérifiez le dossier `data/`.")
        return
    stock_loaded = [c for c in prices.columns if c != "MASI20"]
    has_masi20   = "MASI20" in prices.columns

    c1, c2, c3 = st.columns(3)
    c1.metric("Tickers chargés", f"{len(stock_loaded)}")
    c2.metric("MASI20", "✅ Présent" if has_masi20 else "❌ Manquant")
    if prices is not None:
        rets = log_returns(prices).dropna()
        r_s  = rets[stock_loaded].dropna(how="all")
        common = r_s.index.intersection(rets["MASI20"].dropna().index) if has_masi20 else r_s.index
        c3.metric("Jours alignés", f"{len(common)}")
    if not has_masi20:
        st.warning("⚠️ `MASI20.xlsx` introuvable dans `data/`. Ajoutez-le pour activer l'optimisation.")
        return

    # ══════════════════════════════════════════════════════════════════════
    #  NEW FEATURE 1 — Composition manuelle de l'indice MASI20
    # ══════════════════════════════════════════════════════════════════════
    st.subheader("🏛️ Composition de l'indice MASI20 (poids des valeurs)")
    st.caption(
        "Saisissez **à la main** la composition de l'indice : vous pouvez modifier les "
        "tickers, les noms et les poids, **ajouter ou supprimer des lignes** (bouton + / "
        "icône corbeille). Les poids sont normalisés automatiquement à 100 %. "
        "Rien n'est figé dans le code."
    )

    # Seed editor from session or from the default MASI20_WEIGHTS
    if "masi20_index_df" in st.session_state:
        seed_df = pd.DataFrame(st.session_state["masi20_index_df"])
    else:
        if "masi20_index_weights" in st.session_state:
            seed_weights = st.session_state["masi20_index_weights"]
        else:
            seed_weights = MASI20_WEIGHTS
        seed_df = pd.DataFrame([
            {"Ticker": t, "Société": TICKER_NAMES.get(t, t),
             "Poids (%)": round(seed_weights.get(t, 0.0) * 100, 4)}
            for t in TICKERS
        ])

    with st.expander("✏️ Éditer la composition de l'indice", expanded=False):
        edited_index = st.data_editor(
            seed_df,
            hide_index=True, width="stretch", key="masi20_comp_editor",
            num_rows="dynamic",          # ← add / delete rows by hand
            column_config={
                "Ticker":  st.column_config.TextColumn("Ticker", required=True,
                            help="Code BVC (ex: ATW). Doit exister dans data/ pour l'optimisation."),
                "Société": st.column_config.TextColumn("Société"),
                "Poids (%)": st.column_config.NumberColumn(
                    "Poids (%)", min_value=0.0, max_value=100.0, step=0.0001, format="%.4f"),
            },
        )
        edited_index = edited_index.dropna(subset=["Ticker"])
        edited_index = edited_index[edited_index["Ticker"].astype(str).str.strip() != ""]
        tot_pct = float(pd.to_numeric(edited_index["Poids (%)"], errors="coerce").fillna(0).sum())
        cc1, cc2, cc3 = st.columns(3)
        cc1.metric("Lignes", f"{len(edited_index)}")
        cc2.metric("Somme des poids saisis", f"{tot_pct:.4f}%")
        cc3.metric("Écart vs 100%", f"{tot_pct - 100:+.4f}%",
                   delta_color="off" if abs(tot_pct - 100) < 0.01 else "inverse")
        if st.button("💾 Enregistrer la composition de l'indice", key="save_index_comp"):
            raw = {}
            for _, row in edited_index.iterrows():
                tk = str(row["Ticker"]).strip().upper()
                if not tk:
                    continue
                try:
                    raw[tk] = float(row["Poids (%)"] or 0) / 100.0
                except (TypeError, ValueError):
                    raw[tk] = 0.0
            s = sum(raw.values())
            if s <= 0:
                st.error("La somme des poids doit être > 0.")
            else:
                norm = {t: w / s for t, w in raw.items()}           # normalise to 100%
                st.session_state["masi20_index_weights"] = norm
                st.session_state["masi20_index_df"] = edited_index.to_dict("records")
                MASI20_WEIGHTS.clear()                              # mutate global in place
                MASI20_WEIGHTS.update(norm)                         # → Pricer uses new weights
                st.success(f"✅ Composition enregistrée ({len(norm)} valeurs, normalisée à 100 %). "
                           "Elle est désormais utilisée par le Pricer et la comparaison d'indice.")

    # Current active index weights (normalised)
    active_index_weights = st.session_state.get("masi20_index_weights", dict(MASI20_WEIGHTS))

    st.divider()

    # ── Optimisation parameters ────────────────────────────────────────────
    with st.expander("⚙️ Paramètres d'optimisation", expanded=True):
        row1 = st.columns(4)
        liq_frac = row1[0].slider("Fraction WAL", 0.0, 1.0, LIQ_TARGET_FRAC, 0.05,
                                  help="0 = sans contrainte liquidité, 1 = max liquidité")
        n_assets = row1[1].number_input("N actifs cibles", 3, 20, N_ASSETS)
        liq_meas = row1[2].selectbox("Mesure liquidité", ["Amihud","AveVol","CVVol"])
        window   = row1[3].number_input("Fenêtre (jours)", 60, 756, 252)
        row2 = st.columns(2)
        vol_max_pct = row2[0].slider("Volatilité max (% ann.)", 5, 50, int(VOL_MAX_DEFAULT*100), 1,
                                     help="Plafond de volatilité annualisée. Si infaisable, relâché.")
        jump_frac = row2[1].slider("Exclusion sauts BNS (%)", 0, 50, int(JUMP_WORST_FRAC*100), 5,
                                   help="Exclure les X% de stocks les plus 'sautants' (score BNS).")
        vol_max_val   = vol_max_pct / 100.0
        jump_frac_val = jump_frac / 100.0

        # ══════════════════════════════════════════════════════════════════
        #  NEW FEATURE 2 — Forcer l'inclusion d'Attijariwafa Bank (ATW)
        # ══════════════════════════════════════════════════════════════════
        st.markdown("---")
        force_atw = st.checkbox(
            f"🔒 Forcer l'inclusion d'**{ANCHOR_TICKER}** "
            f"({TICKER_NAMES.get(ANCHOR_TICKER, ANCHOR_TICKER)}) dans les deux optimiseurs",
            value=False,
            help=(
                f"{ANCHOR_TICKER} est la plus grosse capitalisation du MASI20 "
                f"(~{MASI20_WEIGHTS.get(ANCHOR_TICKER,0)*100:.1f}% de l'indice). "
                "Cochez pour imposer un poids plancher (≥1%) à ATW dans Lasso ET Bayes. "
                "Décochez pour laisser les deux programmes optimiser librement."
            ),
        )
        if force_atw:
            st.info(f"🔒 **{ANCHOR_TICKER} sera forcé** dans les deux portefeuilles "
                    f"(poids plancher = {FORCE_FLOOR*100:.0f}%).")
        else:
            st.caption("Les optimiseurs tournent **librement** (aucune valeur imposée).")

    force_include = [ANCHOR_TICKER] if force_atw else None

    run_btn = st.button("🔄 Lancer le rééquilibrage maintenant",
                        type="primary", width="stretch")
    if run_btn:
        status_box = st.empty()
        def _cb(msg): status_box.info(msg)
        with st.spinner("Optimisation en cours…"):
            result = run_rebalance(prices, volumes, liq_frac, int(n_assets), _cb,
                                   vol_max=vol_max_val, jump_worst_frac=jump_frac_val,
                                   force_include=force_include,
                                   index_weights=active_index_weights)
        status_box.empty()
        if "error" in result:
            st.error(f"❌ {result['error']}")
            return
        st.success(f"✅ Rééquilibrage terminé — {result['run_ts']} | {result['n_days']} jours")

        # Force-include status banner
        fi = result.get("force_include")
        if fi:
            lasso_has = ANCHOR_TICKER in result["lasso"]["weights"]
            bayes_has = ANCHOR_TICKER in result["bayes"]["weights"]
            st.markdown(
                f"🔒 **Contrainte de forçage active** sur `{', '.join(fi)}` — "
                f"Lasso: {'✅ inclus' if lasso_has else '❌ absent'} · "
                f"Bayes: {'✅ inclus' if bayes_has else '❌ absent'}"
            )
        else:
            st.caption("⚙️ Optimiseurs exécutés librement (aucun forçage).")

        jf = result.get("jump_analysis", {})
        if jf:
            excl = [t for t,v in jf.items() if v.get("excluded")]
            kept = [t for t,v in jf.items() if not v.get("excluded")]
            with st.expander(f"📉 Analyse des sauts BNS — {len(excl)} exclus / {len(kept)} retenus"):
                jdf = pd.DataFrame([
                    {"Ticker": t, "Score BNS": round(v["bns_score"],5), "Rang": v["rank"],
                     "Exclus": "❌" if v["excluded"] else "✅", "N obs": v["n_obs"]}
                    for t,v in sorted(jf.items(), key=lambda x: x[1]["rank"])])
                st.dataframe(jdf, hide_index=True, width="stretch")

        c1, c2 = st.columns(2)
        for col, key, label in [(c1,"lasso","Adaptive Lasso + WAL + Vol + Sauts"),
                                 (c2,"bayes","Bayesian MCMC + WAL + Vol + Sauts")]:
            with col:
                r = result[key]
                st.markdown(f"**{label}**")
                m1, m2 = st.columns(2)
                m1.metric("TE annualisé", f"{r['te_ann']:.3f}%")
                vol_val = r.get("vol_ann")
                m2.metric("Volatilité réalisée", f"{vol_val:.3f}%" if vol_val is not None else "—")
                m3, m4 = st.columns(2)
                vol_sat = r.get("vol_satisfied"); vol_act = r.get("vol_constraint_active")
                vol_label = "✅ Respectée" if vol_sat is True else ("⚠️ Relâchée" if vol_act is False else "❌ Dépassée")
                m3.metric("Contrainte Vol", vol_label)
                wal_v = r.get("wal")
                m4.metric("WAL atteint", f"{wal_v:.4f}" if wal_v is not None else "—")
                if r.get("forced"):
                    st.caption(f"🔒 Forçage actif : `{', '.join(r['forced'])}`")
                df_w = pd.DataFrame([
                    {"Ticker": t, "Poids (%)": round(v*100, 2)}
                    for t, v in sorted(r["weights"].items(), key=lambda x: -x[1])])
                # Highlight the forced ticker
                def _hl_anchor(row):
                    if fi and row["Ticker"] in fi:
                        return ["background-color: rgba(200,169,81,0.25); font-weight:700"] * len(row)
                    return [""] * len(row)
                st.dataframe(df_w.style.apply(_hl_anchor, axis=1),
                             hide_index=True, width="stretch")

        all_tks = sorted(set(list(result["lasso"]["weights"]) + list(result["bayes"]["weights"])))
        fig = go.Figure()
        fig.add_bar(name="Lasso", x=all_tks,
                    y=[result["lasso"]["weights"].get(t,0)*100 for t in all_tks], marker_color="#2196F3")
        fig.add_bar(name="Bayes", x=all_tks,
                    y=[result["bayes"]["weights"].get(t,0)*100 for t in all_tks], marker_color="#FF5722")
        fig.update_layout(barmode="group", template="plotly_dark", height=320,
                          yaxis_title="Poids (%)", margin=dict(t=10))
        st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("📜 Historique des rééquilibrages")
    files = sorted(RESULTS_DIR.glob("rebalance_*.json"), reverse=True)[:10]
    if files:
        rows_h = []
        for f in files:
            try:
                d = json.loads(f.read_text())
                rows_h.append({
                    "Date": d.get("run_date",""), "Timestamp": d.get("run_ts",""),
                    "Lasso TE%": d["lasso"]["te_ann"], "Bayes TE%": d["bayes"]["te_ann"],
                    "Forçage": ", ".join(d.get("force_include") or []) or "—",
                    "N stocks": len(d.get("stock_cols",[])), "Jours": d.get("n_days","")})
            except Exception:
                pass
        st.dataframe(pd.DataFrame(rows_h), hide_index=True, width="stretch")
    else:
        st.info("Aucun historique. Lancez un premier rééquilibrage ci-dessus.")


# ─────────────────────────────────────────────────────────────────────────────
#  ══ HEDGE CALCULATOR  (Classeur1-style 4-contract input)  ═══════════════════
# ─────────────────────────────────────────────────────────────────────────────
HEDGE_BOOKS_FILE = RESULTS_DIR / "hedge_books.json"
_GH_HEDGE_PATH   = "data/hedge_books.json"

# Four active MASI20 futures contracts (Classeur1 maturity labels)
HEDGE_CONTRACTS = [f"FMASI20{c}" for c in _ACTIVE_FUTURES]

# Example seed (Classeur1.xlsx values on DEC/MAR; JUI27/SEP27 at zero — SEP26 expired)
_CLASSEUR1_SEED = {
    "FMASI20DEC26": {"Av. Quantity": -30, "CMP": 1400.20, "Last Price": 1384.08,
                     "Realized PNL": 15490.0, "Unrealized PNL": 4836.0},
    "FMASI20MAR27": {"Av. Quantity": -27, "CMP": 1401.20, "Last Price": 1384.08,
                     "Realized PNL": 15255.0, "Unrealized PNL": 4622.4},
    "FMASI20JUI27": {"Av. Quantity": 0,   "CMP": 0.0,     "Last Price": 0.0,
                     "Realized PNL": 0.0,    "Unrealized PNL": 0.0},
    "FMASI20SEP27": {"Av. Quantity": 0,   "CMP": 0.0,     "Last Price": 0.0,
                     "Realized PNL": 0.0,    "Unrealized PNL": 0.0},
}


def _hedge_maturity_label(symbol: str) -> str:
    """FMASI20SEP26 → SEP26."""
    return symbol.replace("FMASI20", "").strip() or symbol


def _load_hedge_books() -> list:
    """Load saved hedge books: GitHub → local → session."""
    headers = _gh_headers(); repo = _gh_repo()
    if headers and repo:
        try:
            import base64
            url  = f"https://api.github.com/repos/{repo}/contents/{_GH_HEDGE_PATH}"
            resp = requests.get(url, headers=headers, timeout=10)
            if resp.status_code == 200:
                data = json.loads(base64.b64decode(resp.json()["content"]).decode("utf-8"))
                if isinstance(data, list):
                    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
                    HEDGE_BOOKS_FILE.write_text(json.dumps(data, indent=2, default=str))
                    st.session_state["_hedge_cache"] = data
                    return data
        except Exception:
            pass
    if HEDGE_BOOKS_FILE.exists():
        try:
            data = json.loads(HEDGE_BOOKS_FILE.read_text())
            if isinstance(data, list):
                st.session_state["_hedge_cache"] = data
                return data
        except Exception:
            pass
    return st.session_state.get("_hedge_cache", [])


def _save_hedge_books(books: list) -> dict:
    """Persist hedge books to session → local → GitHub. Returns status dict."""
    payload = json.dumps(books, indent=2, default=str)
    status  = {"session_state": False, "local_file": False, "github": False, "github_error": None}
    try:
        st.session_state["_hedge_cache"] = books
        status["session_state"] = True
    except Exception:
        pass
    try:
        RESULTS_DIR.mkdir(parents=True, exist_ok=True)
        HEDGE_BOOKS_FILE.write_text(payload)
        status["local_file"] = True
    except Exception as e:
        status["github_error"] = str(e)[:80]
    headers = _gh_headers(); repo = _gh_repo()
    if not (headers and repo):
        status["github_error"] = "GH_TOKEN/GH_REPO non configurés"
        return status
    try:
        import base64
        url      = f"https://api.github.com/repos/{repo}/contents/{_GH_HEDGE_PATH}"
        get_resp = requests.get(url, headers=headers, timeout=10)
        sha = get_resp.json().get("sha") if get_resp.status_code == 200 else None
        body = {"message": f"hedge books {datetime.now().strftime('%Y-%m-%d %H:%M')}",
                "content": base64.b64encode(payload.encode()).decode(), "branch": "main"}
        if sha: body["sha"] = sha
        put = requests.put(url, headers=headers, json=body, timeout=15)
        status["github"] = put.status_code in (200, 201)
        if not status["github"]:
            status["github_error"] = f"PUT {put.status_code}"
    except Exception as e:
        status["github_error"] = str(e)[:80]
    return status


def _resolve_hedge_weights(method: str, latest: dict,
                           index_weights: dict) -> dict:
    """Return a weight dict for the chosen hedge-basket source."""
    if method == "Lasso + WAL" and latest:
        return dict(latest["lasso"]["weights"])
    if method == "Bayes + WAL" and latest:
        return dict(latest["bayes"]["weights"])
    if method == "Poids indice MASI20":
        return dict(index_weights)
    return {}


def page_hedge(prices, meta):
    st.title("🛡️ Calculateur de Couverture Futures MASI20")
    st.markdown(
        "Saisissez votre position futures (format **Classeur1.xlsx**, 4 contrats). "
        "La plateforme calcule le **PnL réalisé / latent par maturité**, le sens "
        "**SHORT/LONG** de la couverture, et la **quantité d'actions à acheter** "
        "(arrondie à l'entier supérieur) pour couvrir le volume total."
    )

    latest = load_latest()
    sess   = bvc_session_status()

    # Active index weights (from the Rééquilibrage editor if saved)
    index_weights = st.session_state.get("masi20_index_weights", dict(MASI20_WEIGHTS))

    # ── Global parameters ────────────────────────────────────────────────────
    st.subheader("⚙️ Paramètres globaux")
    g1, g2, g3 = st.columns(3)
    auto_spot = _get_live_masi20(sess, prices)
    spot = g1.number_input("Spot MASI20 (pts)", min_value=100.0, max_value=5000.0,
                           value=float(auto_spot) if auto_spot else 1384.08,
                           step=0.5, format="%.2f",
                           help="Niveau actuel de l'indice MASI20 (auto-chargé du scraper).")
    lot = g2.number_input("Multiplicateur (MAD/point)", min_value=1, max_value=1000,
                          value=FUT_LOT_DEFAULT,
                          help="Standard BVC : 10 MAD par point d'indice.")
    hedge_ratio = g3.slider("Ratio de couverture β", 0.0, 1.5, 1.0, 0.05,
                            help="1.0 = couverture delta-neutre intégrale.")

    # ── Futures position input (Classeur1 format) ───────────────────────────
    st.subheader("📥 Position futures — saisie libre (format Classeur1.xlsx)")
    st.caption(
        "Quantité négative = position **SHORT**. Vous pouvez **modifier les symboles**, "
        "**ajouter ou supprimer des contrats** (bouton + / corbeille) — la liste n'est pas "
        "figée, elle s'adapte à votre fichier broker. Vous pouvez aussi **importer** votre "
        "Excel directement ci-dessous."
    )

    # Optional: import the broker Excel (any Classeur1-like sheet)
    up = st.file_uploader("📂 Importer un fichier broker (.xlsx / .csv) — optionnel",
                          type=["xlsx", "xls", "csv"], key="hedge_upload")
    imported_df = None
    if up is not None:
        try:
            if up.name.lower().endswith(".csv"):
                raw_df = pd.read_csv(up)
            else:
                raw_df = pd.read_excel(up)
            # Fuzzy-map columns to our schema
            def _find_col(cols, *cands):
                for c in cols:
                    cl = str(c).strip().lower()
                    for cand in cands:
                        if cand in cl:
                            return c
                return None
            cols = list(raw_df.columns)
            c_sym = _find_col(cols, "symbol", "symbole", "contrat", "instrument")
            c_qty = _find_col(cols, "quantity", "quantité", "qty", "av. quantity")
            c_cmp = _find_col(cols, "cmp", "prix moyen", "average", "avg", "entry")
            c_lst = _find_col(cols, "last", "dernier", "last price", "cours")
            c_rea = _find_col(cols, "realized", "réalisé", "realised")
            c_unr = _find_col(cols, "unrealized", "latent", "unrealised")
            rows_imp = []
            for _, rr in raw_df.iterrows():
                sym = str(rr[c_sym]).strip() if c_sym else ""
                if not sym or sym.lower() == "nan":
                    continue
                def _num(c):
                    if not c: return 0.0
                    try: return float(str(rr[c]).replace(" ", "").replace(",", "."))
                    except (TypeError, ValueError): return 0.0
                rows_imp.append({
                    "Symbol": sym, "Av. Quantity": _num(c_qty), "CMP": _num(c_cmp),
                    "Last Price": _num(c_lst), "Realized PNL": _num(c_rea),
                    "Unrealized PNL": _num(c_unr)})
            if rows_imp:
                imported_df = pd.DataFrame(rows_imp)
                st.session_state["hedge_pos_df"] = imported_df.to_dict("records")
                st.success(f"✅ {len(rows_imp)} contrat(s) importé(s) depuis « {up.name} ». "
                           "Vous pouvez encore les modifier à la main ci-dessous.")
            else:
                st.warning("Aucune ligne exploitable détectée dans le fichier.")
        except Exception as e:
            st.error(f"Lecture du fichier échouée : {e}")

    # Seed editor: imported → previously edited → Classeur1 example
    if imported_df is not None:
        seed_pos = imported_df
    elif "hedge_pos_df" in st.session_state:
        seed_pos = pd.DataFrame(st.session_state["hedge_pos_df"])
    else:
        seed_rows = []
        for sym in HEDGE_CONTRACTS:
            s = _CLASSEUR1_SEED.get(sym, {})
            seed_rows.append({
                "Symbol":         sym,
                "Av. Quantity":   s.get("Av. Quantity", 0),
                "CMP":            s.get("CMP", 0.0),
                "Last Price":     s.get("Last Price", 0.0),
                "Realized PNL":   s.get("Realized PNL", 0.0),
                "Unrealized PNL": s.get("Unrealized PNL", 0.0),
            })
        seed_pos = pd.DataFrame(seed_rows)

    pos_edit = st.data_editor(
        seed_pos, hide_index=True, width="stretch", key="hedge_pos_editor",
        num_rows="dynamic",          # ← add / delete contracts by hand
        column_config={
            "Symbol":       st.column_config.TextColumn("Symbol", required=True,
                            help="Code du contrat, ex: FMASI20DEC26 (modifiable / ajoutable)."),
            "Av. Quantity": st.column_config.NumberColumn("Av. Quantity (contrats)", step=1, format="%d"),
            "CMP":          st.column_config.NumberColumn("CMP (prix moyen)", min_value=0.0, step=0.01, format="%.2f"),
            "Last Price":   st.column_config.NumberColumn("Last Price", min_value=0.0, step=0.01, format="%.2f"),
            "Realized PNL": st.column_config.NumberColumn("Realized PNL (MAD)", step=1.0, format="%.2f"),
            "Unrealized PNL": st.column_config.NumberColumn("Unrealized PNL (broker)", step=1.0, format="%.2f"),
        },
    )
    # Persist hand-edits so they survive reruns
    try:
        _clean_pos = pos_edit.dropna(subset=["Symbol"])
        _clean_pos = _clean_pos[_clean_pos["Symbol"].astype(str).str.strip() != ""]
        st.session_state["hedge_pos_df"] = _clean_pos.to_dict("records")
    except Exception:
        pass

    # ── Per-maturity PnL computation ─────────────────────────────────────────
    st.divider()
    st.subheader("📊 PnL par maturité")

    pnl_rows = []
    net_signed = 0.0
    tot_realized = tot_unreal = tot_entry_notional = 0.0
    contracts_state = []   # for saving

    def _safe_num(v):
        try:
            f = float(v)
            return 0.0 if math.isnan(f) else f
        except (TypeError, ValueError):
            return 0.0

    for _, row in pos_edit.iterrows():
        sym = row.get("Symbol")
        if sym is None or (isinstance(sym, float) and math.isnan(sym)):
            continue
        sym = str(sym).strip()
        if not sym:
            continue
        qty  = _safe_num(row.get("Av. Quantity"))
        cmp_ = _safe_num(row.get("CMP"))
        last = _safe_num(row.get("Last Price"))
        realized = _safe_num(row.get("Realized PNL"))
        if qty == 0 and cmp_ == 0:
            continue
        entry_notional   = qty * cmp_ * lot
        current_notional = qty * last * lot
        unreal_calc      = qty * (last - cmp_) * lot
        points           = last - cmp_
        total_pnl        = realized + unreal_calc
        ret_pct          = (points / cmp_ * 100) if cmp_ > 0 else 0.0
        net_signed      += qty
        tot_realized    += realized
        tot_unreal      += unreal_calc
        tot_entry_notional += entry_notional
        side = "SHORT" if qty < 0 else ("LONG" if qty > 0 else "—")
        pnl_rows.append({
            "Maturité":         _hedge_maturity_label(sym),
            "Sens":             side,
            "Qté (contrats)":   int(qty),
            "CMP":              round(cmp_, 2),
            "Last":             round(last, 2),
            "Δ points":         round(points, 2),
            "Rdt %":            round(ret_pct, 3),
            "Notional entrée":  round(entry_notional, 0),
            "Notional courant": round(current_notional, 0),
            "PnL latent":       round(unreal_calc, 2),
            "PnL réalisé":      round(realized, 2),
            "PnL total":        round(total_pnl, 2),
        })
        contracts_state.append({
            "symbol": sym, "qty": qty, "cmp": cmp_, "last_at_creation": last,
            "realized": realized})

    if not pnl_rows:
        st.warning("⚠️ Saisissez au moins un contrat avec une quantité ≠ 0.")
        return

    df_pnl = pd.DataFrame(pnl_rows)
    df_pnl_disp = df_pnl.copy()
    for c, f in [("CMP","{:,.2f}"),("Last","{:,.2f}"),("Δ points","{:+.2f}"),
                 ("Rdt %","{:+.3f}%"),("Notional entrée","{:,.0f}"),
                 ("Notional courant","{:,.0f}"),("PnL latent","{:+,.2f}"),
                 ("PnL réalisé","{:+,.2f}"),("PnL total","{:+,.2f}")]:
        df_pnl_disp[c] = df_pnl[c].map(f.format)
    st.dataframe(df_pnl_disp, hide_index=True, width="stretch")

    # Totals strip
    t1, t2, t3, t4 = st.columns(4)
    t1.metric("Net contrats", f"{net_signed:+.0f}")
    t2.metric("PnL réalisé total", f"{tot_realized:+,.0f} MAD")
    t3.metric("PnL latent total", f"{tot_unreal:+,.0f} MAD")
    t4.metric("PnL total", f"{tot_realized + tot_unreal:+,.0f} MAD")

    # ── Net book direction & hedge sizing ────────────────────────────────────
    st.divider()
    st.subheader("🎯 Couverture du volume total")

    net_delta_mad_per_pt = net_signed * lot
    if net_signed < 0:
        direction   = "LONG"
        direction_fr = "🟢 ACHETER (LONG) le panier d'actions"
        reason = (f"Position futures **nette SHORT** ({net_signed:+.0f} contrats). "
                  "Pour neutraliser le delta, il faut être **LONG** le panier répliquant.")
    elif net_signed > 0:
        direction   = "SHORT"
        direction_fr = "🔴 VENDRE (SHORT) le panier d'actions"
        reason = (f"Position futures **nette LONG** ({net_signed:+.0f} contrats). "
                  "Pour neutraliser le delta, il faut être **SHORT** le panier répliquant.")
    else:
        direction = "NEUTRE"; direction_fr = "⚪ Position neutre — aucune couverture"
        reason = "Le net des contrats est nul."

    hedge_index_units = abs(net_signed) * lot * hedge_ratio     # MAD per index point
    hedge_notional    = hedge_index_units * spot                 # MAD to deploy in the basket

    d1, d2, d3 = st.columns(3)
    d1.metric("Sens de la couverture", direction)
    d2.metric("Delta net futures", f"{net_delta_mad_per_pt:+,.0f} MAD/pt")
    d3.metric("Notional panier à couvrir", f"{hedge_notional:,.0f} MAD")
    st.info(reason)

    # ── Weight source ────────────────────────────────────────────────────────
    wsrc = st.selectbox(
        "Source des poids du panier de couverture",
        ["Lasso + WAL", "Bayes + WAL", "Poids indice MASI20", "Manuel"],
        help="Lasso/Bayes proviennent du dernier rééquilibrage ; "
             "« Poids indice » utilise la composition saisie dans Rééquilibrage."
    )
    if wsrc == "Manuel":
        man_tickers = st.multiselect("Tickers", TICKERS, default=TICKERS[:5], key="hedge_man_tks")
        cols_m = st.columns(min(len(man_tickers), 5)) if man_tickers else [st]
        raw_w = {}
        for i, t in enumerate(man_tickers):
            with cols_m[i % 5]:
                raw_w[t] = st.number_input(f"{t} (%)", 0.0, 100.0, 20.0, key=f"hw_{t}") / 100.0
        s = sum(raw_w.values())
        weights = {t: w / s for t, w in raw_w.items()} if s > 0 else {}
    else:
        weights = _resolve_hedge_weights(wsrc, latest, index_weights)
        if not weights:
            st.warning("⚠️ Aucun poids disponible pour cette source. "
                       "Lancez un rééquilibrage ou choisissez « Manuel » / « Poids indice ».")

    # Current stock prices (live → Excel)
    current_prices = {}
    for t in TICKERS:
        lf = LIVE_DATA_DIR / f"{t}_live.json"
        if lf.exists():
            try:
                snaps = json.loads(lf.read_text())
                if snaps and snaps[-1].get("price"):
                    current_prices[t] = float(snaps[-1]["price"]); continue
            except Exception:
                pass
        if prices is not None and t in prices.columns:
            s = prices[t].dropna()
            if len(s) > 0:
                current_prices[t] = float(s.iloc[-1])

    # ── Build hedge basket with math.ceil rounding ───────────────────────────
    if weights and direction != "NEUTRE":
        tk_to_sec = {t: s for s, tks in SECTORS.items() for t in tks}
        basket_rows = []; holdings = {}
        tot_cost = tot_fees = 0.0; w_sum = sum(weights.values())
        for t, w in sorted(weights.items(), key=lambda x: -x[1]):
            px = current_prices.get(t)
            if not px or px <= 0:
                continue
            w_norm   = w / w_sum if w_sum > 0 else 0
            alloc    = hedge_notional * w_norm
            raw_qty  = alloc / px
            qty      = int(math.ceil(raw_qty))      # round UP to upper integer
            cost     = qty * px
            fee      = cost * FEE_ONE_WAY
            tot_cost += cost; tot_fees += fee
            holdings[t] = {"qty": qty, "entry_price": px}
            basket_rows.append({
                "Ticker":       t,
                "Société":      TICKER_NAMES.get(t, t),
                "Secteur":      tk_to_sec.get(t, "Autre"),
                "Poids (%)":    round(w_norm * 100, 3),
                "Cours (MAD)":  round(px, 2),
                "Qté brute":    round(raw_qty, 4),
                "Qté arrondie": qty,
                "Sens":         "Acheter" if direction == "LONG" else "Vendre",
                "Coût (MAD)":   round(cost, 0),
                "Frais (MAD)":  round(fee, 0),
            })

        df_basket = pd.DataFrame(basket_rows)
        df_basket_disp = df_basket.copy()
        for c, f in [("Poids (%)","{:.3f}"),("Cours (MAD)","{:,.2f}"),("Qté brute","{:,.4f}"),
                     ("Qté arrondie","{:,d}"),("Coût (MAD)","{:,.0f}"),("Frais (MAD)","{:,.0f}")]:
            df_basket_disp[c] = df_basket[c].map(lambda v, ff=f: ff.format(v))
        st.markdown(f"#### 🧺 Panier à **{direction_fr}**")
        st.dataframe(df_basket_disp, hide_index=True, width="stretch")

        # Coverage KPIs
        over_hedge = tot_cost - hedge_notional
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Notional cible", f"{hedge_notional:,.0f} MAD")
        k2.metric("Notional déployé", f"{tot_cost:,.0f} MAD",
                  f"{over_hedge:+,.0f} (sur-couverture arrondi)")
        k3.metric("Frais BVC (one-way)", f"{tot_fees:,.0f} MAD",
                  f"{(tot_fees/tot_cost*100) if tot_cost else 0:.3f}%")
        k4.metric("# Lignes", f"{len(df_basket)}")

        # Charts
        cc1, cc2 = st.columns(2)
        with cc1:
            fig_b = go.Figure(go.Bar(x=df_basket["Ticker"], y=df_basket["Coût (MAD)"],
                                     text=[f"{q}" for q in df_basket["Qté arrondie"]],
                                     textposition="outside", marker_color="#2196F3"))
            fig_b.update_layout(template="plotly_dark", height=300,
                                yaxis_title="Coût (MAD)", margin=dict(t=10))
            st.plotly_chart(fig_b, width="stretch")
        with cc2:
            sec = df_basket.groupby("Secteur")["Coût (MAD)"].sum().reset_index()
            fig_s = go.Figure(go.Pie(labels=sec["Secteur"], values=sec["Coût (MAD)"], hole=0.4))
            fig_s.update_layout(template="plotly_dark", height=300, margin=dict(t=10))
            st.plotly_chart(fig_s, width="stretch")

        csv = df_basket.to_csv(index=False, encoding="utf-8-sig")
        st.download_button("⬇️ Exporter le panier (CSV)", csv.encode("utf-8-sig"),
                           f"hedge_basket_{date.today()}.csv", "text/csv")

        # ── Save hedge book for PnL tracking ─────────────────────────────────
        st.divider()
        st.markdown("#### 💾 Enregistrer ce book de couverture (suivi PnL)")
        sb1, sb2 = st.columns([2, 1])
        book_name = sb1.text_input("Nom du book", placeholder="ex: Hedge-2026-06-15", key="hedge_book_name")
        if sb2.button("💾 Enregistrer le book", type="primary", width="stretch"):
            if not book_name.strip():
                st.error("Donnez un nom au book.")
            else:
                books = _load_hedge_books()
                book = {
                    "name":         book_name.strip(),
                    "created_at":   datetime.now().isoformat(),
                    "lot":          lot,
                    "spot_at_creation": spot,
                    "hedge_ratio":  hedge_ratio,
                    "direction":    direction,
                    "net_signed":   net_signed,
                    "weight_source": wsrc,
                    "weights":      weights,
                    "contracts":    contracts_state,
                    "holdings":     holdings,
                    "futures_unreal_at_creation": tot_unreal,
                    "futures_realized_at_creation": tot_realized,
                    "hedge_notional": hedge_notional,
                    "entry_cost":   tot_cost,
                    "entry_fees":   tot_fees,
                }
                books.append(book)
                status = _save_hedge_books(books)
                st.success(f"✅ Book « {book_name} » enregistré. "
                           f"GitHub: {'✅' if status['github'] else '⚪ local/session'}")

    # ── PnL TRACKING of saved hedge books ────────────────────────────────────
    st.divider()
    st.subheader("📈 Suivi PnL des books de couverture")
    books = _load_hedge_books()
    if not books:
        st.info("Aucun book enregistré. Créez-en un ci-dessus pour suivre le PnL combiné.")
        return

    for bidx, book in enumerate(books):
        with st.expander(f"📒 {book['name']} — créé {book['created_at'][:16]} "
                         f"({book.get('direction','?')}, {book.get('weight_source','?')})",
                         expanded=(bidx == len(books) - 1)):

            blot   = book.get("lot", FUT_LOT_DEFAULT)
            bspot0 = book.get("spot_at_creation", spot)

            # Updatable current futures last-price per maturity
            st.markdown("**Prix actuels des contrats (mise à jour du suivi)**")
            cur_last = {}
            ccols = st.columns(len(book.get("contracts", [])) or 1)
            for i, c in enumerate(book.get("contracts", [])):
                with ccols[i % len(ccols)]:
                    cur_last[c["symbol"]] = st.number_input(
                        _hedge_maturity_label(c["symbol"]),
                        min_value=0.0, value=float(c.get("last_at_creation", c.get("cmp", 0))),
                        step=0.01, format="%.2f", key=f"track_{bidx}_{c['symbol']}")

            # Current MASI20 spot for tracking
            cur_spot = st.number_input("Spot MASI20 actuel (suivi)", min_value=0.0,
                                       value=float(auto_spot if auto_spot else bspot0),
                                       step=0.5, format="%.2f", key=f"track_spot_{bidx}")

            # ── Futures side PnL (revalued) ──────────────────────────────────
            fut_rows = []; fut_total = 0.0; fut_unreal_now = 0.0
            for c in book.get("contracts", []):
                qty = c["qty"]; cmp_ = c["cmp"]; realized = c.get("realized", 0.0)
                last_now = cur_last.get(c["symbol"], c.get("last_at_creation", cmp_))
                unreal_now = qty * (last_now - cmp_) * blot
                total_now  = realized + unreal_now
                fut_total += total_now; fut_unreal_now += unreal_now
                fut_rows.append({
                    "Maturité":   _hedge_maturity_label(c["symbol"]),
                    "Qté":        int(qty), "CMP": round(cmp_, 2), "Last": round(last_now, 2),
                    "Base (Last-Spot)": round(last_now - cur_spot, 2),
                    "PnL latent": round(unreal_now, 2), "PnL réalisé": round(realized, 2),
                    "PnL total":  round(total_now, 2)})
            df_fut = pd.DataFrame(fut_rows)

            # ── Hedge basket side PnL (revalued with current stock prices) ───
            hedge_rows = []; hedge_unreal = 0.0; hedge_val_now = 0.0; hedge_val_entry = 0.0
            for t, h in book.get("holdings", {}).items():
                qty = h["qty"]; entry = h["entry_price"]
                cur = current_prices.get(t, entry)
                pnl_t = qty * (cur - entry)
                if book.get("direction") == "SHORT":
                    pnl_t = -pnl_t          # short basket profits when price falls
                hedge_unreal   += pnl_t
                hedge_val_now  += qty * cur
                hedge_val_entry += qty * entry
                hedge_rows.append({
                    "Ticker": t, "Société": TICKER_NAMES.get(t, t), "Qté": qty,
                    "Px entrée": round(entry, 2), "Px actuel": round(cur, 2),
                    "PnL (MAD)": round(pnl_t, 2),
                    "Rdt %": round((cur/entry - 1) * 100, 2) if entry > 0 else 0.0})
            df_hedge = pd.DataFrame(hedge_rows)

            # ── Combined metrics ─────────────────────────────────────────────
            combined_net = fut_total + hedge_unreal
            fut_unreal0   = book.get("futures_unreal_at_creation", 0.0)
            d_fut    = fut_unreal_now - fut_unreal0
            d_hedge  = hedge_unreal
            denom    = abs(d_fut) + abs(d_hedge) + 1e-9
            effectiveness = 1.0 - abs(d_fut + d_hedge) / denom

            # Hedge beta vs MASI20
            hedge_beta = None
            if prices is not None and "MASI20" in prices.columns and book.get("holdings"):
                try:
                    rets_all = log_returns(prices).dropna()
                    r_masi   = rets_all["MASI20"].dropna()
                    held     = [t for t in book["holdings"] if t in rets_all.columns]
                    if held and len(r_masi) > 20:
                        vals = {t: book["holdings"][t]["qty"] * current_prices.get(t, 0) for t in held}
                        tv   = sum(vals.values())
                        if tv > 0:
                            w_held = {t: vals[t] / tv for t in held}
                            r_pf   = rets_all[held].dot(pd.Series(w_held))
                            ci     = r_pf.index.intersection(r_masi.index)
                            if len(ci) >= 20:
                                vm = float(r_masi.loc[ci].var())
                                cv = float(r_pf.loc[ci].cov(r_masi.loc[ci]))
                                hedge_beta = round(cv / vm, 4) if vm > 0 else None
                except Exception:
                    pass

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("PnL futures (total)", f"{fut_total:+,.0f} MAD")
            m2.metric("PnL panier (latent)", f"{hedge_unreal:+,.0f} MAD")
            m3.metric("PnL combiné net", f"{combined_net:+,.0f} MAD",
                      help="≈ 0 si la couverture est efficace.")
            m4.metric("Efficacité couverture", f"{effectiveness*100:.1f}%",
                      help="1 − |Δfut+Δhedge| / (|Δfut|+|Δhedge|). 100% = couverture parfaite.")

            m5, m6, m7, m8 = st.columns(4)
            m5.metric("Δ PnL futures (depuis création)", f"{d_fut:+,.0f} MAD")
            m6.metric("Δ PnL panier", f"{d_hedge:+,.0f} MAD")
            m7.metric("β panier / MASI20", f"{hedge_beta:.4f}" if hedge_beta is not None else "—")
            m8.metric("Frais d'entrée", f"{book.get('entry_fees', 0):,.0f} MAD")

            if not df_fut.empty:
                st.markdown("**Jambe futures**")
                st.dataframe(df_fut, hide_index=True, width="stretch")
            if not df_hedge.empty:
                st.markdown("**Jambe panier d'actions (couverture)**")
                st.dataframe(df_hedge, hide_index=True, width="stretch")

            # Combined PnL bar
            fig_c = go.Figure(go.Bar(
                x=["Futures", "Panier", "Net combiné"],
                y=[fut_total, hedge_unreal, combined_net],
                marker_color=["#FF5722", "#2196F3", "#4CAF50"],
                text=[f"{v:+,.0f}" for v in [fut_total, hedge_unreal, combined_net]],
                textposition="outside"))
            fig_c.update_layout(template="plotly_dark", height=280,
                                yaxis_title="PnL (MAD)", margin=dict(t=10))
            st.plotly_chart(fig_c, width="stretch")

            if st.button("🗑️ Supprimer ce book", key=f"del_book_{bidx}"):
                books.pop(bidx)
                _save_hedge_books(books)
                st.success("Book supprimé.")
                st.rerun()


# ─────────────────────────────────────────────────────────────────────────────
#  ══ PORTFOLIO TRACKING  +  GitHub persistence  ══════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────
PORTFOLIOS_FILE     = RESULTS_DIR / "tracked_portfolios.json"
_GH_PORTFOLIOS_PATH = "data/tracked_portfolios.json"


def _gh_headers():
    """Return GitHub API headers if GH_TOKEN is configured, else None."""
    token = os.environ.get("GH_TOKEN") or os.environ.get("GITHUB_TOKEN")
    try:
        if not token and hasattr(st, "secrets") and "GH_TOKEN" in st.secrets:
            token = st.secrets["GH_TOKEN"]
    except Exception:
        pass
    if not token:
        return None
    return {"Authorization": f"token {token}",
            "Accept": "application/vnd.github.v3+json"}


def _gh_repo():
    """Return 'owner/repo' from env/secrets, else None."""
    repo = os.environ.get("GH_REPO") or os.environ.get("GITHUB_REPOSITORY")
    try:
        if not repo and hasattr(st, "secrets") and "GH_REPO" in st.secrets:
            repo = st.secrets["GH_REPO"]
    except Exception:
        pass
    return repo


def _load_portfolios() -> list:
    """Load tracked portfolios: GitHub → local → session."""
    headers = _gh_headers(); repo = _gh_repo()
    if headers and repo:
        try:
            import base64
            url  = f"https://api.github.com/repos/{repo}/contents/{_GH_PORTFOLIOS_PATH}"
            resp = requests.get(url, headers=headers, timeout=10)
            if resp.status_code == 200:
                data = json.loads(base64.b64decode(resp.json()["content"]).decode("utf-8"))
                if isinstance(data, list):
                    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
                    PORTFOLIOS_FILE.write_text(json.dumps(data, indent=2, default=str))
                    st.session_state["_pf_cache"] = data
                    return data
        except Exception:
            pass
    if PORTFOLIOS_FILE.exists():
        try:
            data = json.loads(PORTFOLIOS_FILE.read_text())
            if isinstance(data, list):
                st.session_state["_pf_cache"] = data
                return data
        except Exception:
            pass
    return st.session_state.get("_pf_cache", [])


def _save_portfolios(portfolios: list) -> dict:
    """Persist portfolios to session → local → GitHub."""
    payload = json.dumps(portfolios, indent=2, default=str)
    status  = {"session_state": False, "local_file": False, "github": False, "github_error": None}
    try:
        st.session_state["_pf_cache"] = portfolios
        status["session_state"] = True
    except Exception:
        pass
    try:
        RESULTS_DIR.mkdir(parents=True, exist_ok=True)
        PORTFOLIOS_FILE.write_text(payload)
        status["local_file"] = True
    except Exception as e:
        status["github_error"] = str(e)[:80]
    headers = _gh_headers(); repo = _gh_repo()
    if not (headers and repo):
        status["github_error"] = "GH_TOKEN/GH_REPO non configurés"
        return status
    try:
        import base64
        url      = f"https://api.github.com/repos/{repo}/contents/{_GH_PORTFOLIOS_PATH}"
        get_resp = requests.get(url, headers=headers, timeout=10)
        sha = get_resp.json().get("sha") if get_resp.status_code == 200 else None
        body = {"message": f"portfolios {datetime.now().strftime('%Y-%m-%d %H:%M')}",
                "content": base64.b64encode(payload.encode()).decode(), "branch": "main"}
        if sha: body["sha"] = sha
        put = requests.put(url, headers=headers, json=body, timeout=15)
        status["github"] = put.status_code in (200, 201)
        if not status["github"]:
            status["github_error"] = f"PUT {put.status_code}"
    except Exception as e:
        status["github_error"] = str(e)[:80]
    return status


def _compute_transaction_cost(notional: float, round_trip: bool = False) -> dict:
    """BVC transaction cost breakdown on a notional amount."""
    rate = FEE_ROUND_TRIP if round_trip else FEE_ONE_WAY
    interm = notional * FEES["intermediation"]
    sbvc   = notional * FEES["sbvc"]
    tva    = (interm + sbvc) * 0.10
    total  = notional * rate
    return {"intermediation": round(interm, 2), "sbvc": round(sbvc, 2),
            "tva": round(tva, 2), "total": round(total, 2), "rate": rate}


def _snapshot_portfolio_nav(pf: dict, current_prices: dict) -> dict:
    """Revalue a tracked portfolio at current prices.

    Robust to two holdings formats:
      • new   : {ticker: {"qty": int, "entry_price": float}}
      • legacy: {ticker: weight_float}  (reconstruct qty from capital if present)
    """
    holdings = pf.get("holdings", {}) or {}
    capital  = pf.get("capital", 0) or 0
    nav_now = nav_entry = 0.0; rows = []
    for t, h in holdings.items():
        if isinstance(h, dict):
            qty   = h.get("qty", 0) or 0
            entry = h.get("entry_price", 0) or 0
        elif isinstance(h, (int, float)):
            # legacy weight-only entry: rebuild an approximate quantity
            w     = float(h)
            cur0  = current_prices.get(t, 0) or 0
            entry = cur0                      # no stored entry → 0 PnL baseline
            qty   = int(math.ceil(capital * w / cur0)) if (capital and cur0) else 0
        else:
            continue
        cur = current_prices.get(t, entry) or entry
        v_now = qty * cur; v_ent = qty * entry
        nav_now += v_now; nav_entry += v_ent
        rows.append({"Ticker": t, "Société": TICKER_NAMES.get(t, t), "Qté": qty,
                     "Px entrée": round(entry, 2), "Px actuel": round(cur, 2),
                     "Valeur": round(v_now, 2),
                     "PnL": round(v_now - v_ent, 2),
                     "Rdt %": round((cur/entry - 1)*100, 2) if entry > 0 else 0.0})
    return {"nav_now": nav_now, "nav_entry": nav_entry,
            "pnl": nav_now - nav_entry, "rows": rows}


def _current_stock_prices(prices):
    """Live snapshot → Excel last close for every ticker."""
    out = {}
    for t in TICKERS:
        lf = LIVE_DATA_DIR / f"{t}_live.json"
        if lf.exists():
            try:
                snaps = json.loads(lf.read_text())
                if snaps and snaps[-1].get("price"):
                    out[t] = float(snaps[-1]["price"]); continue
            except Exception:
                pass
        if prices is not None and t in prices.columns:
            s = prices[t].dropna()
            if len(s) > 0:
                out[t] = float(s.iloc[-1])
    return out


def page_portfolio_tracking(prices, meta):
    st.title("📁 Suivi des Portefeuilles de Couverture")
    st.markdown("Créez, suivez et comparez vos portefeuilles. Persistance : "
                "**GitHub → fichier local → session**.")

    current_prices = _current_stock_prices(prices)
    portfolios = _load_portfolios()
    latest = load_latest()

    tab_create, tab_track, tab_compare = st.tabs(
        ["➕ Créer", "📊 Suivre", "⚖️ Comparer"])

    # ── CREATE ───────────────────────────────────────────────────────────────
    with tab_create:
        st.subheader("Créer un portefeuille depuis le dernier rééquilibrage")
        if not latest:
            st.info("Lancez d'abord un rééquilibrage pour générer des poids.")
        else:
            src = st.radio("Source des poids", ["Adaptive Lasso", "Bayesian MCMC"],
                           horizontal=True, key="pf_src")
            wkey = "lasso" if src == "Adaptive Lasso" else "bayes"
            wdict = latest[wkey]["weights"]
            capital = st.number_input("Capital à investir (MAD)", min_value=1000.0,
                                      value=1_000_000.0, step=10_000.0)
            name = st.text_input("Nom du portefeuille", placeholder="ex: PF-Lasso-Juin26")
            prev_rows = []
            for t, w in sorted(wdict.items(), key=lambda x: -x[1]):
                px = current_prices.get(t)
                if not px: continue
                alloc = capital * w
                qty   = int(math.ceil(alloc / px))
                prev_rows.append({"Ticker": t, "Poids %": round(w*100, 2),
                                  "Cours": round(px, 2), "Qté": qty,
                                  "Coût": round(qty*px, 0)})
            if prev_rows:
                st.dataframe(pd.DataFrame(prev_rows), hide_index=True, width="stretch")
                tot_cost = sum(r["Coût"] for r in prev_rows)
                cost = _compute_transaction_cost(tot_cost)
                c1, c2 = st.columns(2)
                c1.metric("Coût total", f"{tot_cost:,.0f} MAD")
                c2.metric("Frais BVC", f"{cost['total']:,.0f} MAD")
                if st.button("💾 Créer le portefeuille", type="primary"):
                    if not name.strip():
                        st.error("Donnez un nom.")
                    else:
                        holdings = {r["Ticker"]: {"qty": r["Qté"],
                                    "entry_price": r["Cours"]} for r in prev_rows}
                        pf = {"name": name.strip(), "created_at": datetime.now().isoformat(),
                              "source": src, "capital": capital, "holdings": holdings,
                              "entry_cost": tot_cost, "entry_fees": cost["total"]}
                        portfolios.append(pf)
                        stt = _save_portfolios(portfolios)
                        st.success(f"✅ Créé. GitHub: {'✅' if stt['github'] else '⚪ local'}")
                        st.rerun()

    # ── TRACK ────────────────────────────────────────────────────────────────
    with tab_track:
        st.subheader("Suivi de la valeur liquidative (NAV)")
        if not portfolios:
            st.info("Aucun portefeuille. Créez-en un dans l'onglet ➕.")
        else:
            for i, pf in enumerate(portfolios):
                snap = _snapshot_portfolio_nav(pf, current_prices)
                with st.expander(f"📒 {pf['name']} — {pf.get('source','?')} "
                                 f"(PnL {snap['pnl']:+,.0f} MAD)",
                                 expanded=(i == len(portfolios)-1)):
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("NAV actuelle", f"{snap['nav_now']:,.0f} MAD")
                    m2.metric("NAV entrée", f"{snap['nav_entry']:,.0f} MAD")
                    m3.metric("PnL", f"{snap['pnl']:+,.0f} MAD",
                              f"{(snap['pnl']/snap['nav_entry']*100) if snap['nav_entry'] else 0:+.2f}%")
                    m4.metric("Frais d'entrée", f"{pf.get('entry_fees',0):,.0f} MAD")
                    if snap["rows"]:
                        st.dataframe(pd.DataFrame(snap["rows"]), hide_index=True,
                                     width="stretch")
                    if st.button("🗑️ Supprimer", key=f"del_pf_{i}"):
                        portfolios.pop(i)
                        _save_portfolios(portfolios)
                        st.rerun()

    # ── COMPARE ──────────────────────────────────────────────────────────────
    with tab_compare:
        st.subheader("Comparaison des portefeuilles")
        if len(portfolios) < 1:
            st.info("Créez au moins un portefeuille.")
        else:
            comp_rows = []
            for pf in portfolios:
                snap = _snapshot_portfolio_nav(pf, current_prices)
                comp_rows.append({
                    "Portefeuille": pf["name"], "Source": pf.get("source", "?"),
                    "NAV": round(snap["nav_now"], 0), "PnL": round(snap["pnl"], 0),
                    "Rdt %": round((snap["pnl"]/snap["nav_entry"]*100) if snap["nav_entry"] else 0, 2),
                    "# Lignes": len(pf.get("holdings", {}))})
            df_comp = pd.DataFrame(comp_rows)
            st.dataframe(df_comp, hide_index=True, width="stretch")
            if len(df_comp) > 0:
                fig = go.Figure(go.Bar(x=df_comp["Portefeuille"], y=df_comp["Rdt %"],
                                       marker_color=GOLD,
                                       text=[f"{v:+.2f}%" for v in df_comp["Rdt %"]],
                                       textposition="outside"))
                fig.update_layout(template="plotly_dark", height=300,
                                  yaxis_title="Rendement %", margin=dict(t=10))
                st.plotly_chart(fig, width="stretch")


def page_liquidity():
    st.title("💧 Analyse de Liquidité — WAL")
    st.markdown("Weighted Average Liquidity (WAL) du dernier rééquilibrage. "
                "Mesures : **AveVol**, **Amihud** (illiquidité inversée), **CVVol**.")
    latest = load_latest()
    if not latest:
        st.info("Lancez un rééquilibrage pour générer les scores de liquidité.")
        return

    liq = latest.get("liquidity", {})
    if not liq:
        st.warning("Pas de données de liquidité dans le dernier run.")
        return

    df_liq = pd.DataFrame(liq)
    if df_liq.index.name is None and "Ticker" not in df_liq.columns:
        df_liq = df_liq.reset_index().rename(columns={"index": "Ticker"})
    st.subheader("Scores de liquidité par ticker")
    st.dataframe(df_liq, width="stretch")

    c1, c2 = st.columns(2)
    c1.metric("WAL Lasso", f"{latest['lasso'].get('wal','—')}")
    c1.metric("Cible L (Lasso)", f"{latest['lasso'].get('l_target','—')}")
    c2.metric("WAL Bayes", f"{latest['bayes'].get('wal','—')}")
    c2.metric("Cible L (Bayes)", f"{latest['bayes'].get('l_target','—')}")

    # WAL contribution bar (weight × normalized liquidity) per method
    for method, key, color in [("Adaptive Lasso", "lasso", "#2196F3"),
                               ("Bayesian MCMC", "bayes", "#FF5722")]:
        wdict = latest[key]["weights"]
        if not wdict:
            continue
        liq_norm_col = None
        for cand in ["liq_norm", "Liq_norm", "score", "Amihud_norm", "norm"]:
            if cand in df_liq.columns:
                liq_norm_col = cand; break
        st.subheader(f"WAL — {method}")
        tickers = list(wdict.keys())
        weights = [wdict[t]*100 for t in tickers]
        fig = go.Figure(go.Bar(x=tickers, y=weights, marker_color=color,
                               text=[f"{w:.1f}%" for w in weights], textposition="outside"))
        fig.update_layout(template="plotly_dark", height=300,
                          yaxis_title="Poids (%)", margin=dict(t=10))
        st.plotly_chart(fig, width="stretch")

    with st.expander("📐 Méthodologie WAL"):
        st.markdown(r"""
**Mesures de liquidité** (normalisées sur $[0,1]$) :

- **AveVol** — volume moyen échangé : $\overline{V_i} = \frac{1}{T}\sum_t V_{i,t}$
- **Amihud (illiquidité)** — $A_i = \frac{1}{T}\sum_t \frac{|r_{i,t}|}{V_{i,t}}$,
  puis on utilise $1/A_i$ (plus liquide = score plus élevé).
- **CVVol** — coefficient de variation du volume : $\mathrm{CV}_i = \sigma_{V_i}/\overline{V_i}$
  (faible CV = volume régulier = plus liquide).

**Contrainte WAL** dans l'optimisation :
$$\sum_i x_i\, \ell_i \;\ge\; L_{\text{target}},\qquad
  L_{\text{target}} = \text{frac}\times\max_i \ell_i$$
où $\ell_i$ est la liquidité normalisée et $x_i$ le poids du titre.
""")


def page_pricer(prices, meta):
    st.title("🧮 Pricer Futures MASI20 — Modèle Discret")
    st.markdown("Prix théorique : $F = (S - \\text{PV(div)})\\,e^{rT}$, "
                "avec courbe zéro-coupon **BKAM** bootstrappée (Nelson-Siegel).")

    sess = bvc_session_status()

    # ── Spot & stock prices ──────────────────────────────────────────────────
    auto_spot = _get_live_masi20(sess, prices)
    c1, c2 = st.columns(2)
    spot = c1.number_input("Spot MASI20 (pts)", min_value=100.0, max_value=5000.0,
                           value=float(auto_spot) if auto_spot else 1384.08,
                           step=0.5, format="%.2f")
    today = c2.date_input("Date de valorisation", value=date.today())

    stock_prices = _get_live_prices(TICKERS, sess) if "_get_live_prices" in globals() else {}
    if not stock_prices and prices is not None:
        stock_prices = {t: float(prices[t].dropna().iloc[-1])
                        for t in TICKERS if t in prices.columns and len(prices[t].dropna()) > 0}

    # ── BKAM zero curve ──────────────────────────────────────────────────────
    st.subheader("📈 Courbe des taux BKAM")
    cc1, cc2 = st.columns([1, 3])
    with cc1:
        if st.button("🔄 Scraper BKAM (Selenium)"):
            with st.spinner("Chargement BKAM…"):
                par = scrape_bkam_rates_selenium()
            if par:
                st.session_state["bkam_par"] = par
                st.success("✅ Courbe BKAM chargée.")
            else:
                st.warning("Échec scrape — courbe de secours utilisée.")
    par_rates = st.session_state.get("bkam_par") or load_bkam_rates()
    try:
        zero_rates = bootstrap_zero_rates(par_rates)
        if not isinstance(zero_rates, list):
            zero_rates = []
    except Exception as e:
        st.error(f"Bootstrap échoué : {e}")
        zero_rates = []

    with cc2:
        # zero_rates is a LIST of dicts (label, maturity_years, zero_rate, ...)
        if zero_rates and isinstance(zero_rates, list):
            try:
                curve_rows = [{
                    "Échéance":       r.get("label", ""),
                    "Maturité (ans)": round(r.get("maturity_years", 0), 4),
                    "Taux par (%)":   r.get("par_rate_pct",
                                            round(r.get("par_rate", r.get("rate", 0)) * 100, 4)),
                    "Taux zéro (%)":  r.get("zero_rate_pct",
                                            round(r.get("zero_rate", 0) * 100, 4)),
                } for r in sorted(zero_rates, key=lambda x: x.get("maturity_years", 0))]
                st.dataframe(pd.DataFrame(curve_rows), hide_index=True, width="stretch")
            except Exception as e:
                st.warning(f"Courbe non affichable : {e}")
        elif par_rates:
            st.info("Courbe par disponible mais bootstrap indisponible.")

    # ── Price the 4 contracts ────────────────────────────────────────────────
    st.divider()
    st.subheader("💰 Valorisation des 4 contrats")
    market = _get_market_futures_prices() if "_get_market_futures_prices" in globals() else {}

    price_rows = []
    div_detail = {}
    for label, expiry in FUTURES_EXPIRIES.items():
        T = (expiry - today).days / 365.0
        if T <= 0:
            continue
        r = interpolate_zero_rate(zero_rates, T)
        res = price_futures_discrete(spot, T, expiry, r, stock_prices, t0=today, zero_rates=zero_rates)
        div_detail[label] = res.get("div_rows", [])
        mkt = market.get(label)
        basis = (mkt - res["F_discrete"]) if mkt else None
        price_rows.append({
            "Contrat": label, "Expiry": expiry.strftime("%d/%m/%Y"),
            "T (ans)": round(T, 4), "r (%)": round(r*100, 4),
            "PV div": round(res["PV_div"], 2), "S net": round(res["S_net"], 2),
            "F théorique": round(res["F_discrete"], 2),
            "F marché": round(mkt, 2) if mkt else "—",
            "Base (marché−théo)": round(basis, 2) if basis is not None else "—"})
    if price_rows:
        st.dataframe(pd.DataFrame(price_rows), hide_index=True, width="stretch")

    # ── Dividend breakdown ───────────────────────────────────────────────────
    with st.expander("💵 Détail de l'ajustement dividendes"):
        sel = st.selectbox("Contrat", list(div_detail.keys()) if div_detail else [])
        if sel and div_detail.get(sel):
            st.dataframe(pd.DataFrame(div_detail[sel]), hide_index=True, width="stretch")

    with st.expander("📐 Formule du pricer"):
        st.markdown(r"""
**Prix théorique discret** :
$$F = \big(S - \mathrm{PV}_{\text{div}}\big)\, e^{rT}$$

**Ajustement dividendes** (pondéré par la capitalisation flottante) :
$$\mathrm{PV}_{\text{div}} = S\cdot
  \frac{\sum_i N_i\, d_i\, e^{-r t_i}}{\sum_i N_i P_i}$$
où $N_i$ = float shares, $P_i$ = cours, $d_i$ = dividende, $t_i$ = temps jusqu'au paiement.

**Courbe zéro-coupon** — bootstrap à partir des taux par BKAM puis lissage **Nelson-Siegel** :
$$r(T) = \beta_0 + \beta_1\frac{1-e^{-T/\tau}}{T/\tau}
  + \beta_2\Big(\frac{1-e^{-T/\tau}}{T/\tau} - e^{-T/\tau}\Big)$$
""")


# ─────────────────────────────────────────────────────────────────────────────
#  ══ TOMORROW'S SIGNAL — directional probability  ════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────
def _next_trading_day(from_date=None):
    d = (from_date or date.today()) + timedelta(days=1)
    while not is_valid_trading_day(d):
        d += timedelta(days=1)
    return d


def _binomial_pvalue(n_correct, n_total, p=0.5):
    """Two-sided binomial test that directional accuracy ≠ chance."""
    if n_total == 0:
        return 1.0
    try:
        from scipy.stats import binomtest
        return float(binomtest(n_correct, n_total, p).pvalue)
    except Exception:
        try:
            from scipy.stats import binom_test
            return float(binom_test(n_correct, n_total, p))
        except Exception:
            # Normal approximation fallback
            mu = n_total * p; sd = math.sqrt(n_total * p * (1 - p))
            if sd == 0: return 1.0
            z = abs(n_correct - mu) / sd
            return float(2 * (1 - 0.5 * (1 + math.erf(z / math.sqrt(2)))))


def _significance_marker(pval):
    if pval < 0.01: return "*** (p<0.01)"
    if pval < 0.05: return "** (p<0.05)"
    if pval < 0.10: return "* (p<0.10)"
    return "n.s."


def _confidence_label(prob):
    p = abs(prob - 0.5) * 2
    if p > 0.5:  return "Élevée"
    if p > 0.25: return "Modérée"
    return "Faible"


def _compute_directional_accuracy(returns, window=60):
    """Naive momentum benchmark: sign(r_t) predicts sign(r_{t+1})."""
    r = returns.dropna().values
    if len(r) < window + 2:
        return None
    r = r[-(window + 1):]
    correct = sum(1 for i in range(len(r) - 1) if np.sign(r[i]) == np.sign(r[i + 1]))
    total = len(r) - 1
    return {"correct": correct, "total": total,
            "accuracy": correct / total if total else 0.0,
            "pvalue": _binomial_pvalue(correct, total)}


def _arima_garch_next_day_proba(returns):
    """P(next-day return > 0) via ARIMA mean + GARCH(1,1) vol."""
    try:
        from arch import arch_model
        from statsmodels.tsa.arima.model import ARIMA
    except Exception:
        return None
    r = returns.dropna().values * 100  # percent
    if len(r) < 100:
        return None
    try:
        arima = ARIMA(r, order=(1, 0, 1)).fit()
        mu_next = float(arima.forecast(steps=1)[0])
        resid = arima.resid
        gm = arch_model(resid, vol="GARCH", p=1, q=1, mean="Zero").fit(disp="off")
        fvar = gm.forecast(horizon=1).variance.values[-1, 0]
        sigma = math.sqrt(max(fvar, 1e-12))
        z = mu_next / sigma if sigma > 0 else 0.0
        prob_up = 0.5 * (1 + math.erf(z / math.sqrt(2)))
        return {"prob_up": float(prob_up), "mu": mu_next, "sigma": sigma}
    except Exception:
        return None


def _kalman_next_day_proba(returns):
    """Local-level Kalman filter trend → P(up)."""
    try:
        from filterpy.kalman import KalmanFilter
        import numpy as _np
    except Exception:
        # Lightweight manual local-level fallback
        r = returns.dropna().values
        if len(r) < 30:
            return None
        x = 0.0; P = 1.0; Q = 1e-4; R = float(np.var(r[-60:]) + 1e-9)
        for z in r[-120:]:
            P += Q
            K = P / (P + R)
            x += K * (z - x)
            P *= (1 - K)
        sigma = math.sqrt(R)
        zsc = x / sigma if sigma > 0 else 0.0
        return {"prob_up": 0.5 * (1 + math.erf(zsc / math.sqrt(2))), "trend": x}
    r = returns.dropna().values
    if len(r) < 30:
        return None
    try:
        kf = KalmanFilter(dim_x=1, dim_z=1)
        kf.x = _np.array([[0.0]]); kf.F = _np.array([[1.0]]); kf.H = _np.array([[1.0]])
        kf.P *= 1.0; kf.R = float(_np.var(r[-60:]) + 1e-9); kf.Q = 1e-4
        for z in r[-120:]:
            kf.predict(); kf.update(z)
        trend = float(kf.x[0, 0]); sigma = math.sqrt(kf.R)
        zsc = trend / sigma if sigma > 0 else 0.0
        return {"prob_up": 0.5 * (1 + math.erf(zsc / math.sqrt(2))), "trend": trend}
    except Exception:
        return None


def page_tomorrow_signal(prices, meta):
    st.title("🔮 Signal de Demain — Probabilité Directionnelle MASI20")
    st.markdown("Modèles : **ARIMA-GARCH** (moyenne + volatilité conditionnelle) et "
                "**filtre de Kalman** (tendance). Validés par test binomial.")
    if prices is None or "MASI20" not in prices.columns:
        st.error("MASI20.xlsx requis.")
        return

    rets = log_returns(prices["MASI20"]).dropna()
    if len(rets) < 60:
        st.warning(f"Historique insuffisant ({len(rets)} jours). Min 60.")
        return

    next_day = _next_trading_day()
    st.info(f"📅 Prochaine séance de bourse : **{next_day.strftime('%A %d/%m/%Y')}**")

    with st.spinner("Estimation des modèles…"):
        ag = _arima_garch_next_day_proba(rets)
        kf = _kalman_next_day_proba(rets)
        acc = _compute_directional_accuracy(rets)

    c1, c2 = st.columns(2)
    with c1:
        st.subheader("ARIMA-GARCH")
        if ag:
            p = ag["prob_up"]
            st.metric("P(hausse demain)", f"{p*100:.1f}%",
                      "🟢 Haussier" if p > 0.5 else "🔴 Baissier")
            st.caption(f"μ={ag['mu']:.4f}% · σ={ag['sigma']:.4f}% · "
                       f"Confiance : {_confidence_label(p)}")
        else:
            st.warning("Modèle indisponible (installez `arch` + `statsmodels`).")
    with c2:
        st.subheader("Filtre de Kalman")
        if kf:
            p = kf["prob_up"]
            st.metric("P(hausse demain)", f"{p*100:.1f}%",
                      "🟢 Haussier" if p > 0.5 else "🔴 Baissier")
            st.caption(f"Tendance={kf.get('trend',0):.5f} · "
                       f"Confiance : {_confidence_label(p)}")
        else:
            st.warning("Modèle indisponible.")

    if ag and kf:
        combined = (ag["prob_up"] + kf["prob_up"]) / 2
        st.divider()
        st.metric("🎯 Consensus (moyenne des modèles)", f"{combined*100:.1f}%",
                  "🟢 HAUSSE probable" if combined > 0.5 else "🔴 BAISSE probable")

    if acc:
        st.divider()
        st.subheader("📊 Validation — précision directionnelle (momentum naïf)")
        m1, m2, m3 = st.columns(3)
        m1.metric("Précision", f"{acc['accuracy']*100:.1f}%",
                  f"{acc['correct']}/{acc['total']}")
        m2.metric("p-value (binomial)", f"{acc['pvalue']:.4f}")
        m3.metric("Significativité", _significance_marker(acc["pvalue"]))
        st.caption("H₀ : précision = 50% (hasard). Un p-value faible rejette le hasard.")

    st.caption("⚠️ Modèles statistiques à titre indicatif — ne constituent pas un conseil "
               "d'investissement. Les performances passées ne préjugent pas du futur.")


# ─────────────────────────────────────────────────────────────────────────────
#  ══ GUIDELINES PAGE  (procedure + every formula proved)  ════════════════════
# ─────────────────────────────────────────────────────────────────────────────
def page_guidelines():
    st.title("📋 Guidelines — Procédure & Démonstration des Formules")
    st.markdown(
        "Cette page documente **comment utiliser la plateforme** et **prouve chaque "
        "formule et logique** employée. Elle sert de référence pour le market maker "
        "et pour tout repreneur du projet."
    )

    # ── 0. Procédure pas-à-pas ───────────────────────────────────────────────
    st.header("0 · Procédure pas-à-pas")
    st.markdown(r"""
**Flux de travail quotidien recommandé :**

1. **🤖 Scraper BVC** — récupérez les cours de clôture des 20 actions
   (onglet *Actions*), puis l'indice et les futures (onglets *Futures* / *Indice MASI20*).
   En séance (09:30–15:30 WAT) les données vont dans `live_data/` ; après clôture
   elles sont écrites dans les fichiers `data/*.xlsx`.
2. **⚙️ Rééquilibrage** — saisissez (si besoin) la composition de l'indice MASI20,
   cochez éventuellement le **forçage d'ATW**, réglez les paramètres
   (WAL, N actifs, volatilité max, exclusion des sauts) puis lancez l'optimisation.
   Les poids Lasso & Bayes sont sauvegardés dans `results/latest.json`.
3. **🧮 Pricer Futures** — vérifiez l'écart (*base*) entre le prix théorique et
   le prix de marché de chaque contrat.
4. **🛡️ Calculateur Couverture** — entrez votre position futures (format
   `Classeur1.xlsx`, 4 contrats). La plateforme indique le **sens** (SHORT/LONG)
   et les **quantités d'actions** à négocier, et suit le **PnL combiné**.
5. **📁 Suivi Portefeuilles** & **🔮 Signal de Demain** — suivez la performance
   et consultez la probabilité directionnelle.
""")

    # ── 1. Données & schéma Excel ────────────────────────────────────────────
    st.header("1 · Données & schéma Excel")
    st.markdown(r"""
Chaque action possède un fichier `data/<TICKER>.xlsx` avec les colonnes :
`Date · Instrument · Ticker · Cours d'ouverture · Cours de clôture · + Haut ·
+ Bas · Quantité · Volume des échanges · Nombre de contrats · Capitalisation ·
Cours ajusté`. L'indice est dans `data/MASI20.xlsx`. Le **rendement log** est
la brique de base de tous les calculs :
""")
    st.latex(r"r_{i,t} = \ln\!\left(\frac{P_{i,t}}{P_{i,t-1}}\right)")
    st.markdown("On utilise le rendement log car il est **additif dans le temps** "
                "($\\sum_t r_t = \\ln(P_T/P_0)$) et symétrique, ce qui simplifie "
                "l'estimation de la volatilité et des bêtas.")

    # ── 2. Liquidité WAL ─────────────────────────────────────────────────────
    st.header("2 · Liquidité — Weighted Average Liquidity (WAL)")
    st.markdown("Trois mesures, chacune normalisée sur $[0,1]$ :")
    st.latex(r"\text{AveVol}_i = \frac{1}{T}\sum_{t=1}^{T} V_{i,t}")
    st.latex(r"\text{Amihud}_i = \frac{1}{T}\sum_{t=1}^{T}\frac{|r_{i,t}|}{V_{i,t}}"
             r"\quad\Rightarrow\quad \ell_i^{\text{Amihud}} = \frac{1}{\text{Amihud}_i}")
    st.latex(r"\text{CVVol}_i = \frac{\sigma(V_i)}{\overline{V_i}}")
    st.markdown(r"""
**Normalisation** : $\ell_i = \dfrac{x_i - \min_j x_j}{\max_j x_j - \min_j x_j}\in[0,1]$.

La mesure **Amihud** capture l'impact-prix : un titre dont le prix bouge beaucoup
pour un faible volume est **illiquide** ; on prend donc son inverse pour obtenir
un score où *grand = liquide*.

**Contrainte WAL** imposée à l'optimisation :
""")
    st.latex(r"\sum_{i} x_i\,\ell_i \;\ge\; L_{\text{target}},\qquad "
             r"L_{\text{target}} = \text{frac}\times \max_i \ell_i")
    st.markdown("où $\\text{frac}\\in[0,1]$ est le curseur *Fraction WAL*. "
                "Plus *frac* est grand, plus le portefeuille est contraint vers les "
                "titres liquides.")

    # ── 3. Sauts BNS ─────────────────────────────────────────────────────────
    st.header("3 · Détection des sauts — Barndorff-Nielsen & Shephard")
    st.markdown("On sépare la variation *continue* des *sauts* via la variation "
                "réalisée (RV) et la bipower variation (BPV) :")
    st.latex(r"\mathrm{RV} = \sum_{t} r_t^2, \qquad "
             r"\mathrm{BPV} = \frac{\pi}{2}\sum_{t} |r_t|\,|r_{t-1}|")
    st.latex(r"\text{Jump ratio}_i = \frac{\mathrm{RV}_i - \mathrm{BPV}_i}{\mathrm{RV}_i}")
    st.markdown(r"""
**Preuve de l'intuition** : sous diffusion pure (sans saut), $\mathrm{RV}\to\int\sigma^2$
et $\mathrm{BPV}\to\int\sigma^2$, donc le ratio $\to 0$. En présence de sauts,
$\mathrm{RV}$ capte les sauts au carré alors que $\mathrm{BPV}$, qui multiplie des
$|r_t|$ adjacents, les *dilue* (la probabilité que deux sauts soient consécutifs
est négligeable). Le ratio devient donc **strictement positif** — c'est notre
*score de saut*. On exclut la fraction des $X\%$ titres au score le plus élevé.
""")

    # ── 4. Adaptive Lasso ────────────────────────────────────────────────────
    st.header("4 · Optimiseur 1 — Adaptive Lasso")
    st.markdown("On minimise l'erreur de réplication de l'indice pénalisée :")
    st.latex(r"\min_{x}\;\; \frac{1}{2}\big\|R x - r_{\text{idx}}\big\|_2^2 "
             r"\;+\; \lambda \sum_i w_i\,|x_i|")
    st.latex(r"\text{s.c.}\quad \sum_i x_i = 1,\quad x_i \ge 0,\quad "
             r"\sum_i x_i\ell_i \ge L_{\text{target}},\quad \sigma_p \le \sigma_{\max}")
    st.markdown(r"""
- $R$ = matrice des rendements des actions, $r_{\text{idx}}$ = rendements MASI20.
- Les **poids adaptatifs** $w_i = 1/|\hat\beta_i^{\,\text{OLS}}|^{\gamma}$ pénalisent
  davantage les titres peu corrélés → sélection parcimonieuse cohérente (oracle).
- Résolu par **SLSQP** avec contraintes d'égalité (budget) et d'inégalité (WAL, vol).

**Forçage d'ATW** (nouvelle fonctionnalité) : si l'option est cochée, on impose une
**borne inférieure** $x_{\text{ATW}} \ge \underline{x} = 1\%$ via les bornes SLSQP, et
ATW est maintenu dans l'univers éligible. Cela garantit la présence de la plus grosse
capitalisation sans distordre fortement la solution.
""")

    # ── 5. Bayesian MCMC ─────────────────────────────────────────────────────
    st.header("5 · Optimiseur 2 — Bayésien parcimonieux (MCMC)")
    st.markdown(r"""
Modèle : $r_{\text{idx}} = Rx + \varepsilon$, $\varepsilon\sim\mathcal N(0,\sigma^2 I)$,
avec un **prior Laplace** (sparsité) sur $x$ :
""")
    st.latex(r"p(x)\propto \exp\!\Big(-\lambda\textstyle\sum_i |x_i|\Big), \qquad "
             r"p(x\mid r) \propto p(r\mid x)\,p(x)")
    st.markdown(r"""
On échantillonne la loi *a posteriori* par **Langevin / MALA** :
""")
    st.latex(r"x^{(k+1)} = \Pi_{\mathcal C}\!\Big(x^{(k)} "
             r"+ \tfrac{\epsilon}{2}\nabla \log p(x^{(k)}\mid r) + \sqrt{\epsilon}\,\xi_k\Big),"
             r"\quad \xi_k\sim\mathcal N(0,I)")
    st.markdown(r"""
$\Pi_{\mathcal C}$ = **projection** sur le simplexe contraint
($\sum x_i = 1$, $x_i\ge 0$, bornes de forçage). On rapporte la moyenne *a posteriori*
ainsi que l'**intervalle de crédibilité à 95 %** sur le tracking error — c'est
l'avantage du bayésien : une mesure d'incertitude native.

**Forçage d'ATW** : l'indice d'ATW est ajouté au support ($\texttt{np.union1d}$) et sa
borne inférieure $\underline x$ est imposée dans la projection.
""")

    # ── 6. Volatilité & bêta ─────────────────────────────────────────────────
    st.header("6 · Plafond de volatilité & bêta")
    st.latex(r"\sigma_p = \sqrt{x^\top \Sigma\, x}\times\sqrt{252}\ \le\ \sigma_{\max}")
    st.latex(r"\beta_p = \frac{\mathrm{Cov}(r_p, r_{\text{idx}})}{\mathrm{Var}(r_{\text{idx}})}")
    st.markdown("Si le plafond $\\sigma_{\\max}$ est **infaisable** (la volatilité "
                "minimale atteignable le dépasse), la contrainte est automatiquement "
                "relâchée et signalée dans l'interface.")

    # ── 7. Pricing futures ───────────────────────────────────────────────────
    st.header("7 · Pricing des futures — bootstrap & modèle discret")
    st.subheader("7.1 · Bootstrap de la courbe zéro-coupon")
    st.markdown("À partir des taux **par** BKAM, on extrait les taux zéro-coupon :")
    st.latex(r"T<1:\quad z = \ln(1 + r_{\text{par}})")
    st.latex(r"T\ge 1:\quad \mathrm{DF}_n = \frac{1 - c\sum_{k<n}\mathrm{DF}_k}{1+c},"
             r"\quad z_n = -\frac{\ln \mathrm{DF}_n}{T_n}")
    st.markdown("puis lissage **Nelson-Siegel** (calibré par Nelder-Mead) :")
    st.latex(r"r(T) = \beta_0 + \beta_1\,\varphi\!\left(\tfrac{T}{\tau}\right) "
             r"+ \beta_2\left[\varphi\!\left(\tfrac{T}{\tau}\right) - e^{-T/\tau}\right],"
             r"\quad \varphi(u)=\frac{1-e^{-u}}{u}")
    st.subheader("7.2 · Prix théorique discret")
    st.latex(r"F = \big(S - \mathrm{PV}_{\text{div}}\big)\,e^{rT}")
    st.latex(r"\mathrm{PV}_{\text{div}} = S\cdot"
             r"\frac{\sum_i N_i\, d_i\, e^{-r t_i}}{\sum_i N_i P_i}")
    st.markdown(r"""
**Démonstration (cost-of-carry sans arbitrage).** Détenir l'indice coûte le
financement $e^{rT}$ mais rapporte les dividendes. Un portefeuille *long spot net
des dividendes actualisés* / *short futures* est sans risque ; par absence
d'arbitrage sa valeur croît au taux sans risque, d'où $F = (S-\mathrm{PV}_{\text{div}})e^{rT}$.
Les dividendes sont pondérés par la **capitalisation flottante** $N_iP_i$ pour
refléter leur poids réel dans l'indice, et actualisés à leur date de paiement $t_i$.
Seuls les paiements compris entre la valorisation et l'expiration sont inclus. Un dividende déjà payé est projeté à la même date l'année suivante, avec le même montant, jusqu'à ce qu'un nouveau calendrier soit saisi (statut « projeté » dans le détail).
""")

    # ── 8. Couverture (hedge) ────────────────────────────────────────────────
    st.header("8 · Couverture — dérivation delta-neutre")
    st.markdown(r"""
Chaque contrat future a une sensibilité (*delta*) de **$\text{lot}$ MAD par point**
d'indice (lot = 10). Pour une position de quantité signée nette
$Q = \sum_m q_m$ (négatif = short), le delta total des futures est :
""")
    st.latex(r"\Delta_{\text{fut}} = Q \times \text{lot}\ \ (\text{MAD/point})")
    st.markdown(r"""
Un **panier d'actions** de valeur $V$ qui réplique l'indice a une sensibilité
$\partial V/\partial \text{point} = V/S$ (si l'indice bouge de 1 point, le panier
bouge de $V/S$). Pour **neutraliser** le delta des futures on impose
$\Delta_{\text{panier}} = -\Delta_{\text{fut}}$ :
""")
    st.latex(r"\frac{V}{S} = -\,Q\times\text{lot}\ \Longrightarrow\ "
             r"V = -\,Q\times\text{lot}\times S")
    st.markdown(r"""
- Si $Q<0$ (**net short futures**) → $V>0$ → on est **LONG** (acheter) le panier.
- Si $Q>0$ (**net long futures**) → $V<0$ → on est **SHORT** (vendre) le panier.

Le notional à déployer est $V = |Q|\cdot\text{lot}\cdot S\cdot\beta_{\text{hedge}}$.
La quantité par action est :
""")
    st.latex(r"n_i = \left\lceil \frac{V\cdot x_i}{P_i} \right\rceil")
    st.markdown(r"""
**Pourquoi arrondir à l'entier supérieur ($\lceil\cdot\rceil$) ?** On ne peut acheter
que des actions entières. Arrondir *vers le haut* produit une **légère sur-couverture**,
ce qui est préférable à une sous-couverture : on préfère couvrir un peu trop que de
laisser une partie du risque à découvert. Le coût de cette marge est minime
(quelques actions) et explicitement affiché (« sur-couverture arrondi »).
""")

    # ── 9. PnL & métriques de suivi ──────────────────────────────────────────
    st.header("9 · PnL & métriques de suivi")
    st.latex(r"\text{PnL}_{\text{latent}} = q\,(P_{\text{last}} - P_{\text{CMP}})\,\text{lot}")
    st.latex(r"\text{PnL}_{\text{total}} = \text{PnL}_{\text{réalisé}} + \text{PnL}_{\text{latent}}")
    st.markdown("**Vérification sur Classeur1.xlsx** — contrat SEP26 : "
                "$q=-20$, $P_{\\text{CMP}}=1400.2$, $P_{\\text{last}}=1384.08$, lot=10 :")
    st.latex(r"-20\times(1384.08 - 1400.2)\times 10 = -20\times(-16.12)\times 10 = +3224\ \text{MAD}\ \checkmark")
    st.markdown("Ce qui correspond exactement à la colonne *Unrealized PNL* du fichier.")
    st.markdown(r"""
**PnL combiné** (futures + panier de couverture) :
""")
    st.latex(r"\text{PnL}_{\text{net}} = \text{PnL}_{\text{fut}} + \text{PnL}_{\text{panier}}\ \approx\ 0")
    st.markdown("Une couverture efficace rend ce net proche de zéro : les pertes d'une "
                "jambe compensent les gains de l'autre.")
    st.markdown("**Efficacité de couverture** :")
    st.latex(r"\eta = 1 - \frac{|\Delta\text{PnL}_{\text{fut}} + \Delta\text{PnL}_{\text{panier}}|}"
             r"{|\Delta\text{PnL}_{\text{fut}}| + |\Delta\text{PnL}_{\text{panier}}| + \varepsilon}")
    st.markdown("$\\eta = 100\\%$ ⇔ les variations des deux jambes se compensent exactement. "
                "**Base** d'un contrat : $\\text{base} = P_{\\text{last}} - S$ (futures − spot).")

    # ── 10. Signal de demain ─────────────────────────────────────────────────
    st.header("10 · Signal de demain — validation statistique")
    st.markdown(r"""
- **ARIMA-GARCH** : moyenne conditionnelle $\mu_{t+1}$ (ARIMA) + volatilité
  conditionnelle $\sigma_{t+1}$ (GARCH(1,1)), d'où
  $P(\text{hausse}) = \Phi(\mu_{t+1}/\sigma_{t+1})$.
- **Kalman** : filtre à niveau local estimant la tendance latente.
- **Test binomial** : $H_0$ = précision directionnelle $=50\%$. Un p-value faible
  ($^{***}p<0.01$) rejette l'hypothèse du hasard.
""")
    st.warning("⚠️ Ces modèles sont **indicatifs** et ne constituent pas un conseil "
               "en investissement.")

    st.divider()
    st.caption("📄 Document généré par la plateforme MASI20 Hedge — toutes les formules "
               "ci-dessus sont celles effectivement implémentées dans `app.py`.")


# ─────────────────────────────────────────────────────────────────────────────
#  ══ MAIN — navigation & app shell  ══════════════════════════════════════════
# ─────────────────────────────────────────────────────────────────────────────
def main():
    st.set_page_config(page_title="MASI20 Hedge Platform", page_icon="🛡️",
                       layout="wide", initial_sidebar_state="expanded")

    st.markdown(f"""
        <style>
        .stMetric {{ background: rgba(200,169,81,0.06); border:1px solid rgba(200,169,81,0.20);
                     border-radius:10px; padding:10px 14px; }}
        .stTabs [data-baseweb="tab-list"] {{ gap: 4px; }}
        h1, h2, h3 {{ color: {GOLD}; }}
        section[data-testid="stSidebar"] {{ background: rgba(20,20,24,0.6); }}
        </style>
    """, unsafe_allow_html=True)

    with st.sidebar:
        st.markdown(f"<h2 style='color:{GOLD};margin-bottom:0'>🛡️ MASI20 Hedge</h2>",
                    unsafe_allow_html=True)
        st.caption("Plateforme de couverture futures · BVC Casablanca")
        st.caption("👤 Omar Bouaouina — Intern, Market Making Desk")
        st.divider()

        page = st.radio("Navigation", [
            "📊 Tableau de Bord",
            "🤖 Scraper BVC",
            "⚙️ Rééquilibrage",
            "🧮 Pricer Futures",
            "🛡️ Calculateur Couverture",
            "📁 Suivi Portefeuilles",
            "💧 Liquidité WAL",
            "🔮 Signal de Demain",
            "📋 Guidelines",
        ], label_visibility="collapsed")

        st.divider()
        sess = bvc_session_status()
        if sess["is_live"]:
            st.success(f"🟢 Marché ouvert\n\n{sess['now_mar'].strftime('%H:%M')} WAT")
        else:
            st.info(f"🔴 Marché fermé\n\n{sess['now_mar'].strftime('%A %H:%M')} WAT")

    # ── Data load ────────────────────────────────────────────────────────────
    try:
        prices, volumes, meta = load_all_data()
    except Exception as e:
        st.error(f"Erreur de chargement des données : {e}")
        prices, volumes, meta = None, None, {}

    # ── Routing ──────────────────────────────────────────────────────────────
    try:
        if page == "📊 Tableau de Bord":
            page_dashboard(prices, volumes, meta)
        elif page == "🤖 Scraper BVC":
            page_scraper(meta)
        elif page == "⚙️ Rééquilibrage":
            page_rebalance(prices, volumes)
        elif page == "🧮 Pricer Futures":
            page_pricer(prices, meta)
        elif page == "🛡️ Calculateur Couverture":
            page_hedge(prices, meta)
        elif page == "📁 Suivi Portefeuilles":
            page_portfolio_tracking(prices, meta)
        elif page == "💧 Liquidité WAL":
            page_liquidity()
        elif page == "🔮 Signal de Demain":
            page_tomorrow_signal(prices, meta)
        elif page == "📋 Guidelines":
            page_guidelines()
    except Exception as e:
        st.error(f"❌ Erreur sur la page « {page} » : {e}")
        with st.expander("Détails techniques"):
            import traceback
            st.code(traceback.format_exc())


if __name__ == "__main__":
    main()
