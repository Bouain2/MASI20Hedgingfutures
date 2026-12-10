"""
scraper_job.py — GitHub Actions daily scraper
=============================================
Exact column schema matching original xlsx files (from LBV.xlsx reference):
  Séance | Instrument | Ticker | Ouverture | Dernier Cours |
  +haut du jour | +bas du jour | Nombre de titres échangés |
  Volume des échanges | Nombre de contrats | Capitalisation | Cours ajusté

v3 (Dec 2026 BVC site redesign):
  • New BVC addresses:  /live-market/actions/cours?symbol=ATW
                        /live-market/indices/cours?symbol=MSI20
  • Layout-independent extraction, tried in order:
      1. JSON endpoints remembered from a previous run   (data/bvc_endpoints.json)
      2. plain HTTP on the page → embedded JSON + label/value tables
      3. headless Chrome (if selenium is installed): capture every JSON response
         the page loads and find the record by symbol + field name
  • MASI20 row now also stores plus haut / plus bas / variations
  • Skips Moroccan public holidays as well as weekends
"""
from __future__ import annotations

import json
import logging
import re
import sys
import time
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
from pathlib import Path

import pandas as pd
import requests
import urllib3
from bs4 import BeautifulSoup

urllib3.disable_warnings()

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s  %(message)s", datefmt="%H:%M:%S")
log = logging.getLogger(__name__)

REPO_ROOT = Path(__file__).resolve().parent
DATA_DIR  = REPO_ROOT / "data"
DATA_DIR.mkdir(exist_ok=True)

# ── EXACT column names matching original xlsx files (LBV.xlsx reference) ─────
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

ALL_COLS = [COL_DATE, COL_INST, COL_TICK, COL_OPEN, COL_CLOSE,
            COL_HIGH, COL_LOW, COL_QTY, COL_VOL, COL_NTRANS, COL_CAP, COL_ADJ]

MASI20_COLS = ["séance", "code indice", "libellé indice", "valeur indice",
               "plus haut", "plus bas", "Variation veille", "Variation 31/12"]

# ── CORRECT ticker list — matches actual xlsx files in data/ ─────────────────
# Verified against: ADH ADI AKT ATW BCP BOA CDM CFG CMA CMG CSR IAM JET LBV LHM MSA RDS SID TGC TQM
TICKERS = ["ADH","ADI","AKT","ATW","BCP","BOA","CDM","CFG","CMA","CMG",
           "CSR","IAM","JET","LBV","LHM","MSA","RDS","SID","TGC","TQM"]

TICKER_NAMES = {
    "ADH": "Addoha",
    "ADI": "Alliances Darna Immobilier",
    "AKT": "Afric Industries SA",
    "ATW": "Attijariwafa Bank",
    "BCP": "Banque Centrale Populaire",
    "BOA": "Bank of Africa",
    "CDM": "Crédit du Maroc",
    "CFG": "CFG Bank",
    "CMA": "Ciments de l'Atlas",
    "CMG": "CMGP Group",
    "CSR": "Cosumar",
    "IAM": "Itissalat Al-Maghrib",
    "JET": "Jet Contractors",
    "LBV": "Label Vie",
    "LHM": "LafargeHolcim Maroc",
    "MSA": "Marsa Maroc",
    "RDS": "Résidences Dar Saada",
    "SID": "Sonasid",
    "TGC": "Total Gaz Maroc",
    "TQM": "Total Maroc",
}

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")


def _make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent":      UA,
        "Accept":          "text/html,application/xhtml+xml,*/*;q=0.8",
        "Accept-Language": "fr-FR,fr;q=0.9,en-US;q=0.8",
        "Accept-Encoding": "gzip, deflate, br",
        "Connection":      "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "Cache-Control":   "max-age=0",
    })
    try:
        s.get("https://www.casablanca-bourse.com/", timeout=15, verify=False)
        log.info("    Session cookie set")
    except Exception as e:
        log.warning(f"    Cookie error: {e}")
    return s


def _num(raw) -> float | None:
    if raw is None:
        return None
    s = str(raw).strip().replace("\xa0","").replace("\u202f","").replace(" ","")
    s = re.sub(r"[^\d,\.\-\+]", "", s)
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def _is_year(v: float) -> bool:
    """Return True if v looks like a calendar year (1990–2100)."""
    return 1990 <= v <= 2100 and float(v) == int(v)
# Moroccan public holidays (Islamic dates approximate — moon sighting may shift them)
MOROCCO_HOLIDAYS = {
    date(2026, 1, 1), date(2026, 1, 11), date(2026, 1, 14), date(2026, 3, 20), date(2026, 3, 21),
    date(2026, 5, 1), date(2026, 5, 26), date(2026, 5, 27), date(2026, 6, 16),
    date(2026, 7, 30), date(2026, 8, 14), date(2026, 8, 20), date(2026, 8, 21),
    date(2026, 8, 25), date(2026, 11, 6), date(2026, 11, 18),
    date(2027, 1, 1), date(2027, 1, 11), date(2027, 1, 14), date(2027, 3, 10), date(2027, 3, 11),
    date(2027, 5, 1), date(2027, 5, 17), date(2027, 5, 18), date(2027, 6, 7),
    date(2027, 7, 30), date(2027, 8, 14), date(2027, 8, 15), date(2027, 8, 20), date(2027, 8, 21),
    date(2027, 11, 6), date(2027, 11, 18),
}


# ─────────────────────────────────────────────────────────────────────────────
#  Layout-independent BVC extraction (same engine as the Streamlit app)
# ─────────────────────────────────────────────────────────────────────────────
_clean_num = _num
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

BVC_URL_TEMPLATES = {
    "index": [
        "https://www.casablanca-bourse.com/live-market/indices/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/fr/live-market/indices/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/live-market/indices",
    ],
    "stock": [
        "https://www.casablanca-bourse.com/live-market/actions/cours?symbol={symbol}&ce={ce}",
        "https://www.casablanca-bourse.com/live-market/actions/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/fr/live-market/actions/cours?symbol={symbol}",
        "https://www.casablanca-bourse.com/live-market/actions",
    ],
}
# BVC internal instrument code ("ce" URL parameter) — optional, add as needed.
BVC_CE_CODES = {"ATW": "BCM130843"}
_INDEX_ALIASES = {"MSI20": ["MSI20", "MASI20", "MASI 20", "MSI 20"]}
ENDPOINTS_FILE = DATA_DIR / "bvc_endpoints.json"   # committed with data/ → persists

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




def _expand(tpl: str, symbol: str):
    if "{ce}" in tpl:
        ce = BVC_CE_CODES.get(symbol)
        if not ce:
            return None
        tpl = tpl.replace("{ce}", ce)
    return tpl.replace("{symbol}", symbol)


def _load_endpoints() -> dict:
    try:
        return json.loads(ENDPOINTS_FILE.read_text())
    except Exception:
        return {}


def _save_endpoint(kind: str, symbol: str, url: str) -> None:
    try:
        tpl = url
        if BVC_CE_CODES.get(symbol):
            tpl = tpl.replace(BVC_CE_CODES[symbol], "{ce}")
        if symbol:
            tpl = tpl.replace(symbol, "{symbol}")
        data = _load_endpoints()
        lst = [t for t in data.get(kind, []) if t != tpl]
        data[kind] = ([tpl] + lst)[:5]
        ENDPOINTS_FILE.write_text(json.dumps(data, indent=2))
        log.info(f"      endpoint remembered: {tpl}")
    except Exception as e:
        log.warning(f"      could not save endpoint: {e}")


class _Chrome:
    """One lazily-started headless Chrome shared by the whole run (or None)."""
    driver = None
    tried = False

    @classmethod
    def get(cls):
        if cls.tried:
            return cls.driver
        cls.tried = True
        try:
            from selenium import webdriver
            from selenium.webdriver.chrome.options import Options
            o = Options()
            for a in ["--headless=new", "--no-sandbox", "--disable-dev-shm-usage",
                      "--disable-gpu", "--window-size=1920,1080",
                      "--disable-blink-features=AutomationControlled", f"user-agent={UA}"]:
                o.add_argument(a)
            o.set_capability("goog:loggingPrefs", {"performance": "ALL"})
            cls.driver = webdriver.Chrome(options=o)       # Selenium Manager finds the driver
            cls.driver.execute_cdp_cmd("Network.enable", {})
            log.info("    Headless Chrome started")
        except Exception as e:
            log.warning(f"    Chrome unavailable ({str(e)[:80]}) — HTTP only")
            cls.driver = None
        return cls.driver

    @classmethod
    def quit(cls):
        try:
            cls.driver and cls.driver.quit()
        except Exception:
            pass


def bvc_fetch(kind: str, symbol: str, session: requests.Session) -> dict:
    """Canonical fields (price, open, high, low, prev_close, change_pct, ytd_pct,
    volume_mad, qty_traded, n_trans, capitalisation) for a stock or index."""
    lo, hi = (300, 10000) if kind == "index" else (0.01, 1e6)
    ok = lambda f: f.get("price") is not None and lo < f["price"] < hi

    # 1) remembered endpoints
    for tpl in _load_endpoints().get(kind, []):
        url = _expand(tpl, symbol)
        if not url:
            continue
        try:
            r = session.get(url, timeout=15, verify=False)
            f = _fields_from_json(r.json(), symbol) if r.ok else {}
            if ok(f):
                log.info(f"      api (remembered) {url}")
                return f
        except Exception as e:
            log.warning(f"      api {url}: {str(e)[:60]}")

    # 2) plain HTTP
    for tpl in BVC_URL_TEMPLATES[kind]:
        url = _expand(tpl, symbol)
        if not url:
            continue
        try:
            r = session.get(url, timeout=25, verify=False)
            log.info(f"      HTTP {r.status_code} | {len(r.text):,} chars | {url}")
            if r.status_code == 403:
                session.get("https://www.casablanca-bourse.com/", timeout=10, verify=False)
                continue
            if not r.ok or len(r.text) < 1000:
                continue
            for blob in _embedded_json(r.text):
                f = _fields_from_json(blob, symbol)
                if ok(f):
                    return f
            f = _fields_from_labels(_labels_from_html(r.text))
            if ok(f):
                return f
        except Exception as e:
            log.warning(f"      {url}: {str(e)[:60]}")

    # 3) headless Chrome + network capture
    drv = _Chrome.get()
    if drv is None:
        return {}
    for tpl in BVC_URL_TEMPLATES[kind]:
        url = _expand(tpl, symbol)
        if not url:
            continue
        try:
            drv.get_log("performance")          # flush logs from the previous page
            drv.get(url)
        except Exception as e:
            log.warning(f"      chrome get {url}: {str(e)[:60]}")
            continue
        seen, deadline = set(), time.time() + 20
        while time.time() < deadline:
            time.sleep(1.5)
            try:
                logs = drv.get_log("performance")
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
                    body = drv.execute_cdp_cmd("Network.getResponseBody", {"requestId": rid})
                    f = _fields_from_json(json.loads(body.get("body") or "null"), symbol)
                    if ok(f):
                        log.info(f"      chrome/api {resp.get('url')}")
                        _save_endpoint(kind, symbol, resp.get("url"))
                        return f
                except Exception:
                    continue
            try:
                f = _fields_from_labels(drv.execute_script(_DOM_PAIRS_JS) or {})
                if ok(f) and len(f) >= 3:
                    log.info(f"      chrome/dom {url}")
                    return f
            except Exception:
                pass
    return {}


def scrape_ticker(ticker: str, session: requests.Session) -> dict:
    f = bvc_fetch("stock", ticker, session)
    if not f.get("price"):
        return {"price": None, "error": "failed"}
    log.info(f"      price={f.get('price')} open={f.get('open')} "
             f"high={f.get('high')} low={f.get('low')}")
    return {"price": f.get("price"), "open": f.get("open"), "high": f.get("high"),
            "low": f.get("low"), "qty": f.get("qty_traded"), "vol": f.get("volume_mad"),
            "ntrans": f.get("n_trans"), "cap": f.get("capitalisation"),
            "prev_close": f.get("prev_close")}


def scrape_masi20(session: requests.Session) -> dict | None:
    """MASI20 spot + high/low/variations. Rejects years and out-of-range values."""
    f = bvc_fetch("index", "MSI20", session)
    v = f.get("price")
    if v is None or _is_year(v) or not (1000 < v < 2000):
        return None
    var = f.get("change_pct")
    if var is None and f.get("prev_close"):
        var = (v / f["prev_close"] - 1) * 100
    nz = lambda x: x if x else None          # the page shows 0 for missing high/low
    return {"valeur": v, "haut": nz(f.get("high")), "bas": nz(f.get("low")),
            "var_veille": var, "var_ytd": f.get("ytd_pct"), "veille": f.get("prev_close")}


def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
    """Enforce exact ALL_COLS schema — rename legacy names, drop extras."""
    df.columns = [str(c).strip() for c in df.columns]
    # Rename any wrong column names to canonical
    df = df.rename(columns={
        "Plus haut du jour":      "+haut du jour",
        "Plus bas du jour":       "+bas du jour",
        "Nombre de transactions": "Nombre de contrats",
    })
    # Drop columns not in schema (e.g. Variation)
    df = df[[c for c in df.columns if c in ALL_COLS]]
    # Drop duplicate header rows
    dc = COL_DATE if COL_DATE in df.columns else df.columns[0]
    df = df[~df[dc].astype(str).str.strip().isin([dc, "Séance"])]
    # Add missing, enforce order, convert numerics
    for col in ALL_COLS:
        if col not in df.columns:
            df[col] = None
    df = df[ALL_COLS]
    for col in ALL_COLS[3:]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def write_ticker(ticker: str, scrape: dict, target_date: date) -> str:
    if not scrape.get("price"):
        return f"❌ no price"

    path = DATA_DIR / f"{ticker}.xlsx"
    new_row = {
        COL_DATE:   target_date.strftime("%d/%m/%Y"),
        COL_INST:   TICKER_NAMES.get(ticker, ticker),
        COL_TICK:   ticker,
        COL_OPEN:   scrape.get("open"),
        COL_CLOSE:  scrape.get("price"),
        COL_HIGH:   scrape.get("high"),
        COL_LOW:    scrape.get("low"),
        COL_QTY:    scrape.get("qty"),
        COL_VOL:    scrape.get("vol"),
        COL_NTRANS: scrape.get("ntrans"),
        COL_CAP:    scrape.get("cap"),
        COL_ADJ:    scrape.get("price"),
    }

    if path.exists():
        try:
            df = pd.read_excel(path, dtype={COL_DATE: str})
        except Exception as e:
            return f"❌ read error: {e}"
        df = _clean_df(df)
        df["_dt"] = pd.to_datetime(df[COL_DATE], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date
        if mask.any():
            for col, val in new_row.items():
                if val is not None and col in df.columns:
                    df.loc[mask, col] = val
            df.drop(columns=["_dt"])[ALL_COLS].to_excel(path, index=False)
            return f"✅ updated → {scrape['price']:.2f}"
        else:
            df = df.drop(columns=["_dt"])
            pd.concat([pd.DataFrame([new_row], columns=ALL_COLS), df],
                      ignore_index=True)[ALL_COLS].to_excel(path, index=False)
            return f"✅ added → {scrape['price']:.2f}"
    else:
        pd.DataFrame([new_row], columns=ALL_COLS).to_excel(path, index=False)
        return f"✅ created → {scrape['price']:.2f}"


def write_masi20(m: dict, target_date: date) -> str:
    path = DATA_DIR / "MASI20.xlsx"
    COLS = MASI20_COLS
    valeur = m["valeur"]
    new_row = {
        "séance":           target_date.strftime("%d/%m/%Y"),
        "code indice":      "MSI20",
        "libellé indice":   "MASI 20",
        "valeur indice":    valeur,
        "plus haut":        m.get("haut"),
        "plus bas":         m.get("bas"),
        "Variation veille": m.get("var_veille"),
        "Variation 31/12":  m.get("var_ytd"),
    }
    if path.exists():
        df = pd.read_excel(path, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]
        seen, keep = set(), []
        for c in df.columns:
            if c.lower() not in seen:
                seen.add(c.lower()); keep.append(c)
        df = df[keep]
        for col in COLS:
            if col not in df.columns:
                df[col] = None
        df = df[COLS]
        for col in COLS[3:]:
            df[col] = pd.to_numeric(df[col], errors="coerce")
        df["_dt"] = pd.to_datetime(df["séance"], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date
        if mask.any():
            for col, val in new_row.items():
                if val is not None and col in COLS[3:]:
                    df.loc[mask, col] = val
            df.drop(columns=["_dt"])[COLS].to_excel(path, index=False)
        else:
            pd.concat([pd.DataFrame([new_row], columns=COLS),
                       df.drop(columns=["_dt"])[COLS]],
                      ignore_index=True).to_excel(path, index=False)
    else:
        pd.DataFrame([new_row], columns=COLS).to_excel(path, index=False)
    return f"✅ MASI20 {target_date} → {valeur:,.4f}"


def fix_masi20_bad_values(path: Path) -> None:
    """Fix any rows where valeur indice was wrongly set to a year (e.g. 2026)."""
    if not path.exists():
        return
    df = pd.read_excel(path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    for col in ["valeur indice"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
            bad = df[col].apply(lambda v: _is_year(v) if pd.notna(v) else False)
            if bad.any():
                log.warning(f"    Fixing {bad.sum()} bad MASI20 values (years): "
                            f"{df.loc[bad, col].tolist()}")
                df.loc[bad, col] = None   # set to NaN — will be filled on next scrape
    df.to_excel(path, index=False)


def _is_trading_day(d: date) -> bool:
    return d.weekday() < 5 and d not in MOROCCO_HOLIDAYS


def _prev_trading_day(d: date) -> date:
    d -= timedelta(days=1)
    while not _is_trading_day(d):
        d -= timedelta(days=1)
    return d


def target_session(now: datetime | None = None) -> tuple[date, str]:
    """Which session's close the BVC pages show right now (Casablanca time).
    GitHub often starts scheduled runs hours late, so the date written must come
    from the clock, not from 'today':
      • trading day, after 15:40  → today's close            ("close")
      • trading day, 09:30–15:40  → session in progress: only the previous
                                    close is final           ("prev_close")
      • before 09:30 / non-trading day → page still shows the last close
                                    → last trading day       ("close")"""
    now = now or datetime.now(ZoneInfo("Africa/Casablanca"))
    today, mins = now.date(), now.hour * 60 + now.minute
    if _is_trading_day(today) and mins >= 15 * 60 + 40:
        return today, "close"
    if _is_trading_day(today) and mins >= 9 * 60 + 30:
        return _prev_trading_day(today), "prev_close"
    return _prev_trading_day(today), "close"


def _as_close(scrape: dict, mode: str) -> dict:
    """In 'prev_close' mode keep only yesterday's close; today's intraday
    open/high/low/volumes belong to an unfinished session and are dropped."""
    if mode == "close" or not scrape.get("price"):
        return scrape
    return {"price": scrape.get("prev_close")}


def main():
    today, mode = target_session()
    log.info(f"  Run at {datetime.now(ZoneInfo('Africa/Casablanca')):%a %d/%m/%Y %H:%M} "
             f"Casablanca → writing session {today:%d/%m/%Y} ({mode})")

    log.info("=" * 64)
    log.info(f"  MASI20 Scraper — {today.strftime('%A %d/%m/%Y')}")
    log.info(f"  Tickers ({len(TICKERS)}): {TICKERS}")
    log.info(f"  Columns: {ALL_COLS}")
    log.info("=" * 64)

    # Fix any existing bad MASI20 values before we start
    log.info("  Checking MASI20.xlsx for bad values…")
    fix_masi20_bad_values(DATA_DIR / "MASI20.xlsx")

    log.info("  Building BVC session…")
    session = _make_session()

    ok = fail = 0
    results = {}

    for i, ticker in enumerate(TICKERS, 1):
        log.info(f"\n  [{i:02d}/{len(TICKERS)}] {ticker} — {TICKER_NAMES.get(ticker,'?')}…")
        scrape = _as_close(scrape_ticker(ticker, session), mode)
        status = write_ticker(ticker, scrape, today)
        log.info(f"    → {status}")
        results[ticker] = status
        ok   += 1 if "✅" in status else 0
        fail += 1 if "❌" in status else 0
        time.sleep(1.0)

    log.info(f"\n  Scraping MASI20 index…")
    masi = scrape_masi20(session)
    if masi and mode == "prev_close":
        masi = ({"valeur": masi["veille"], "haut": None, "bas": None,
                 "var_veille": None, "var_ytd": None} if masi.get("veille") else None)
    masi_val = masi["valeur"] if masi else None
    if masi:
        log.info(f"    {write_masi20(masi, today)}")
    else:
        log.warning("    ⚠️  MASI20 not found — check the index page / data/bvc_endpoints.json")
    _Chrome.quit()

    (DATA_DIR / "last_scrape.json").write_text(json.dumps({
        "date": today.isoformat(), "ok": ok, "fail": fail,
        "masi20": masi_val, "results": results,
        "run_at": datetime.now().isoformat(), "columns": ALL_COLS,
    }, indent=2, ensure_ascii=False))

    log.info(f"\n{'='*64}")
    log.info(f"  {ok}/{len(TICKERS)} OK | {fail} failed")
    log.info(f"{'='*64}")
    return 1 if fail > len(TICKERS) // 2 else 0


if __name__ == "__main__":
    sys.exit(main())
