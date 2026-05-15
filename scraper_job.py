"""
scraper_job.py — GitHub Actions daily scraper
=============================================
Exact column schema matching original xlsx files (from LBV.xlsx reference):
  Séance | Instrument | Ticker | Ouverture | Dernier Cours |
  +haut du jour | +bas du jour | Nombre de titres échangés |
  Volume des échanges | Nombre de contrats | Capitalisation | Cours ajusté

Ticker list matches actual xlsx files in data/ folder.
"""
from __future__ import annotations

import json
import logging
import sys
import time
from datetime import date, datetime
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
    import re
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


def _parse_page(html: str) -> dict:
    """
    Parse BVC French instrument page.
    French label → scrape key → Excel column:
      Cours (MAD)             → price    → Dernier Cours
      Ouverture               → open     → Ouverture
      Plus haut               → high     → +haut du jour
      Plus bas                → low      → +bas du jour
      Capitalisation          → cap      → Capitalisation
      Volume des échanges     → vol      → Volume des échanges
      Quantité échangée       → qty      → Nombre de titres échangés
      Nombre de transactions  → ntrans   → Nombre de contrats
    """
    import re
    result = {k: None for k in ["price","open","high","low","cap","vol","qty","ntrans"]}

    soup = BeautifulSoup(html, "html.parser")
    data: dict[str, str] = {}
    for tr in soup.find_all("tr"):
        th = tr.find("th")
        td = tr.find("td")
        if th and td:
            key  = th.get_text(strip=True)
            span = td.find("span", attrs={"dir": "ltr"})
            val  = span.get_text(strip=True) if span \
                   else td.get_text(" ", strip=True).strip()
            if key and val and key != val and len(key) < 60:
                data[key] = val

    log.info(f"      Labels: {list(data.keys())}")

    LABEL_MAP = [
        ("price",  ["Cours (MAD)"]),
        ("open",   ["Ouverture"]),
        ("high",   ["Plus haut"]),
        ("low",    ["Plus bas"]),
        ("cap",    ["Capitalisation", "Capitalisation (MAD)"]),
        ("vol",    ["Volume des échanges (MAD)", "Volume des échanges", "Volume"]),
        ("qty",    ["Quantité échangée", "Nombre de titres échangés"]),
        ("ntrans", ["Nombre de transactions", "Nombre de contrats"]),
    ]
    for key, labels in LABEL_MAP:
        for lbl in labels:
            if lbl in data:
                result[key] = _num(data[lbl])
                break
    return result


def scrape_ticker(ticker: str, session: requests.Session) -> dict:
    url = f"https://www.casablanca-bourse.com/fr/live-market/instruments/{ticker}?pwa=1"
    for attempt in range(3):
        try:
            r = session.get(url, timeout=30, verify=False)
            log.info(f"      HTTP {r.status_code} | {len(r.text):,} chars")
            if r.status_code == 403:
                log.warning(f"      403 — refreshing cookies (attempt {attempt+1})")
                time.sleep(3)
                session.get("https://www.casablanca-bourse.com/", timeout=10, verify=False)
                continue
            if r.status_code == 200 and len(r.text) > 1000:
                parsed = _parse_page(r.text)
                log.info(f"      price={parsed['price']} open={parsed['open']} "
                         f"high={parsed['high']} low={parsed['low']}")
                if parsed.get("price") and parsed["price"] > 0:
                    return parsed
                log.warning("      price=None")
        except Exception as e:
            log.warning(f"      attempt {attempt+1}: {e}")
            time.sleep(2)
    return {"price": None, "error": "failed"}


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


def scrape_masi20(session: requests.Session) -> float | None:
    """
    Scrape MASI20 spot value.
    Guards against accidentally grabbing the year (2026) or other non-index numbers.
    MASI20 is currently ~1300–1600. Valid range: 1000–2000, must not be a year integer.
    """
    def _valid_masi(v: float | None) -> bool:
        if v is None:
            return False
        if _is_year(v):          # reject 2026, 2025, etc.
            return False
        return 1000 < v < 2000   # tight range for MASI20

    # Try futures page
    try:
        r = session.get("https://futures.casablanca-bourse.com/",
                        timeout=20, verify=False)
        soup = BeautifulSoup(r.text, "html.parser")
        # Look for the MASI.20 / MARCHÉ COMPTANT section specifically
        for table in soup.find_all("table"):
            text = table.get_text(" ", strip=True).upper()
            if "MASI" not in text:
                continue
            for row in table.find_all("tr"):
                cells = [td.get_text(strip=True) for td in row.find_all(["td","th"])]
                # The MASI20 row has: VALEUR | VEILLE | VARIATION | +HAUT | +BAS | DATE
                # First numeric that passes _valid_masi is the Valeur
                for cell in cells:
                    v = _num(cell)
                    if _valid_masi(v):
                        log.info(f"      MASI20 from futures: {v}")
                        return v
    except Exception as e:
        log.warning(f"      Futures error: {e}")

    # Fallback: BVC MASI20 index page
    try:
        r2 = session.get(
            "https://www.casablanca-bourse.com/fr/live-market/indices/MSI20?pwa=1",
            timeout=20, verify=False)
        for tr in BeautifulSoup(r2.text, "html.parser").find_all("tr"):
            th = tr.find("th")
            td = tr.find("td")
            if th and td and "valeur" in th.get_text(strip=True).lower():
                span = td.find("span", attrs={"dir": "ltr"})
                v = _num(span.get_text(strip=True) if span
                         else td.get_text(" ", strip=True))
                if _valid_masi(v):
                    log.info(f"      MASI20 from BVC index: {v}")
                    return v
    except Exception as e:
        log.warning(f"      BVC index error: {e}")

    return None


def write_masi20(valeur: float, target_date: date) -> str:
    path = DATA_DIR / "MASI20.xlsx"
    COLS = MASI20_COLS
    new_row = {
        "séance":           target_date.strftime("%d/%m/%Y"),
        "code indice":      "MSI20",
        "libellé indice":   "MASI 20",
        "valeur indice":    valeur,
        "plus haut":        None,
        "plus bas":         None,
        "Variation veille": None,
        "Variation 31/12":  None,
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
            df.loc[mask, "valeur indice"] = valeur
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


def main():
    today = date.today()
    if today.weekday() >= 5:
        log.info(f"Weekend — skipping")
        return 0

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
        scrape = scrape_ticker(ticker, session)
        status = write_ticker(ticker, scrape, today)
        log.info(f"    → {status}")
        results[ticker] = status
        ok   += 1 if "✅" in status else 0
        fail += 1 if "❌" in status else 0
        time.sleep(1.0)

    log.info(f"\n  Scraping MASI20 index…")
    masi_val = scrape_masi20(session)
    if masi_val:
        log.info(f"    {write_masi20(masi_val, today)}")
    else:
        log.warning("    ⚠️  MASI20 not found — check futures page structure")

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
