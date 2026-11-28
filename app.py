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
  v3.1 changes (scraper robustness + SEP26 → SEP27 rollover):
    - Table-label based scraper (row → key/value mapping, multi-URL fallback)
    - MASI20 index scraper tolerant to site structure changes
    - SEP26 contract rolled to SEP27, expiry 17/09/2027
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

# ──────────────────────────────────────────────────────────────────[...]
#  BVC SESSION LOGIC  (Morocco = Africa/Casablanca  UTC+1)
# ──────────────────────────────────────────────────────────────────[...]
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

# ──────────────────────────────────────────────────────────────────[...]
#  PATHS
# ──────────────────────────────────────────────────────────────────[...]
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

# ──────────────────────────────────────────────────────────────────[...]
#  EXCEL COLUMNS  (unified single format — same as ATW.xlsx)
# ──────────────────────────────────────────────────────────────────[...]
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

# ──────────────────────────────────────────────────────────────────[...]
#  ══ 1.  DATA LOADING  ══════════════════════════════════════════════════════
# ──────────────────────────────────────────────────────────────────[...]

# ... [rest of app.py unchanged]
