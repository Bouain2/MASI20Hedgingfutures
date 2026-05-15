"""
scraper_job.py — GitHub Actions daily scraper
==============================================
Exact column schema (must match original xlsx files):
  Séance | Instrument | Ticker | Ouverture | Dernier Cours |
  +haut du jour | +bas du jour | Nombre de titres échangés |
  Volume des échanges | Nombre de contrats | Capitalisation | Cours ajusté

BVC French label → Excel column mapping (confirmed from live data):
  Cours (MAD)              → Dernier Cours
  Ouverture                → Ouverture
  Plus haut                → +haut du jour
  Plus bas                 → +bas du jour
  Quantité échangée        → Nombre de titres échangés
  Volume des échanges      → Volume des échanges
  Nombre de transactions   → Nombre de contrats
  Capitalisation           → Capitalisation
  Cours de clôture veille  → NOT stored (prev close, not today's data)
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

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

REPO_ROOT = Path(__file__).resolve().parent
DATA_DIR  = REPO_ROOT / "data"
DATA_DIR.mkdir(exist_ok=True)

# ── EXACT column names from original xlsx files ───────────────────────────────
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

MASI20_COLS = [
    "séance", "code indice", "libellé indice", "valeur indice",
    "plus haut", "plus bas", "Variation veille", "Variation 31/12",
]

TICKERS = [
    "ATW","IAM","BCP","LHM","MSA","ADH","BOA","TQM","CMKC","CSR",
    "CIH","CDM","MNG","WAA","CMA","SID","AFM","COSU","DARI","HPS",
]
TICKER_NAMES = {
    "ATW":"Attijariwafa Bank","IAM":"Itissalat Al-Maghrib",
    "BCP":"Banque Centrale Populaire","LHM":"LafargeHolcim Maroc",
    "MSA":"Marsa Maroc","ADH":"Addoha","BOA":"Bank of Africa",
    "TQM":"Total Maroc","CMKC":"Ciments du Maroc","CSR":"Cosumar",
    "CIH":"CIH Bank","CDM":"Crédit du Maroc","MNG":"Managem",
    "WAA":"Wafa Assurance","CMA":"Co-working Space Maroc","SID":"Sonasid",
    "AFM":"Afma","COSU":"Cosumar","DARI":"Dari Couspate","HPS":"HPS",
}


def _make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent":      ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                            "AppleWebKit/537.36 (KHTML, like Gecko) "
                            "Chrome/124.0.0.0 Safari/537.36"),
        "Accept":          ("text/html,application/xhtml+xml,application/xml;"
                            "q=0.9,image/avif,image/webp,*/*;q=0.8"),
        "Accept-Language": "fr-FR,fr;q=0.9,en-US;q=0.8,en;q=0.7",
        "Accept-Encoding": "gzip, deflate, br",
        "Connection":      "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest":  "document",
        "Sec-Fetch-Mode":  "navigate",
        "Sec-Fetch-Site":  "none",
        "Sec-Fetch-User":  "?1",
        "Cache-Control":   "max-age=0",
    })
    try:
        s.get("https://www.casablanca-bourse.com/", timeout=15, verify=False)
        log.info("    Session cookie set from homepage")
    except Exception as e:
        log.warning(f"    Homepage cookie fetch failed: {e}")
    return s


def _num(raw: str | None) -> float | None:
    if not raw:
        return None
    import re
    s = str(raw).strip().replace("\xa0","").replace("\u202f","").replace(" ","")
    s = re.sub(r"[^\d,\.\-\+]", "", s)
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def _parse_page(html: str) -> dict:
    """
    Parse BVC French instrument page.

    BVC French label → scrape key:
      Cours (MAD)             → price      → COL_CLOSE (Dernier Cours)
      Ouverture               → open       → COL_OPEN
      Plus haut               → high       → COL_HIGH  (+haut du jour)
      Plus bas                → low        → COL_LOW   (+bas du jour)
      Cours de clôture veille → prev_close → NOT written to xlsx
      Capitalisation          → cap        → COL_CAP
      Volume des échanges     → vol        → COL_VOL
      Quantité échangée       → qty        → COL_QTY
      Nombre de transactions  → ntrans     → COL_NTRANS (Nombre de contrats)
    """
    import re
    result = {k: None for k in
              ["price", "open", "high", "low", "prev_close",
               "vol", "qty", "ntrans", "cap"]}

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

    log.info(f"      Labels found: {list(data.keys())}")

    # Exact label-to-key mapping — ONLY French labels
    LABEL_MAP = [
        # (scrape_key, [exact_french_labels_in_priority_order])
        ("price",      ["Cours (MAD)"]),
        ("open",       ["Ouverture"]),
        ("high",       ["Plus haut"]),           # → +haut du jour
        ("low",        ["Plus bas"]),             # → +bas du jour
        ("prev_close", ["Cours de clôture veille",
                        "Cours de cloture veille",
                        "Cours de clôture préc."]),
        ("cap",        ["Capitalisation", "Capitalisation (MAD)"]),
        ("vol",        ["Volume des échanges (MAD)",
                        "Volume des échanges",
                        "Volume"]),
        ("qty",        ["Quantité échangée",
                        "Nombre de titres échangés"]),
        ("ntrans",     ["Nombre de transactions",
                        "Nombre de contrats"]),
    ]
    for key, labels in LABEL_MAP:
        for lbl in labels:
            if lbl in data:
                result[key] = _num(data[lbl])
                break

    return result


def scrape_ticker(ticker: str, session: requests.Session) -> dict:
    url = (f"https://www.casablanca-bourse.com/fr/live-market/"
           f"instruments/{ticker}?pwa=1")

    for attempt in range(3):
        try:
            r = session.get(url, timeout=30, verify=False)
            log.info(f"      HTTP {r.status_code} | {len(r.text):,} chars")

            if r.status_code == 403:
                log.warning(f"      403 attempt {attempt+1} — refreshing cookies")
                time.sleep(3)
                session.get("https://www.casablanca-bourse.com/",
                            timeout=10, verify=False)
                continue

            if r.status_code == 200 and len(r.text) > 1000:
                parsed = _parse_page(r.text)
                log.info(f"      price={parsed.get('price')} "
                         f"open={parsed.get('open')} "
                         f"high={parsed.get('high')} "
                         f"low={parsed.get('low')} "
                         f"vol={parsed.get('vol')}")
                if parsed.get("price") and parsed["price"] > 0:
                    return parsed
                else:
                    log.warning("      Page loaded but price=None — check labels above")

        except Exception as e:
            log.warning(f"      Attempt {attempt+1} error: {e}")
            time.sleep(2)

    return {"price": None, "error": "all attempts failed"}


def _normalise_df(df: pd.DataFrame) -> pd.DataFrame:
    """
    Enforce exact ALL_COLS schema:
    - Strip column name whitespace
    - Rename any legacy column names to current schema
    - Drop unrecognised columns (Variation, etc.)
    - Add missing columns as NaN
    - Remove duplicate header rows
    - Convert numeric columns
    """
    df.columns = [str(c).strip() for c in df.columns]

    # Rename legacy column names to canonical names
    legacy = {
        "Plus haut du jour":      "+haut du jour",
        "Plus bas du jour":       "+bas du jour",
        "Nombre de transactions": "Nombre de contrats",
        "+Haut du jour":          "+haut du jour",
        "+Bas du jour":           "+bas du jour",
    }
    df = df.rename(columns=legacy)

    # Drop columns not in schema (e.g. Variation added by mistake)
    df = df.loc[:, [c for c in df.columns if c in ALL_COLS]]

    # Drop duplicate header rows
    dc = COL_DATE if COL_DATE in df.columns else df.columns[0]
    df = df[df[dc].astype(str).str.strip() != dc]
    df = df[df[dc].astype(str).str.strip() != "Séance"]

    # Add missing columns
    for col in ALL_COLS:
        if col not in df.columns:
            df[col] = None

    # Enforce column order and convert numerics
    df = df[ALL_COLS]
    for col in ALL_COLS[3:]:   # skip Séance, Instrument, Ticker
        df[col] = pd.to_numeric(df[col], errors="coerce")

    return df


def write_ticker(ticker: str, scrape: dict, target_date: date) -> str:
    if not scrape.get("price"):
        return f"❌ no price"

    path = DATA_DIR / f"{ticker}.xlsx"
    inst = TICKER_NAMES.get(ticker, ticker)

    # Build new row with EXACT column names
    new_row = {
        COL_DATE:   target_date.strftime("%d/%m/%Y"),
        COL_INST:   inst,
        COL_TICK:   ticker,
        COL_OPEN:   scrape.get("open"),
        COL_CLOSE:  scrape.get("price"),     # Dernier Cours = today's price
        COL_HIGH:   scrape.get("high"),      # +haut du jour ← Plus haut
        COL_LOW:    scrape.get("low"),       # +bas du jour  ← Plus bas
        COL_QTY:    scrape.get("qty"),
        COL_VOL:    scrape.get("vol"),
        COL_NTRANS: scrape.get("ntrans"),
        COL_CAP:    scrape.get("cap"),
        COL_ADJ:    scrape.get("price"),     # Cours ajusté = same as close
    }

    if path.exists():
        try:
            df = pd.read_excel(path, dtype={COL_DATE: str})
        except Exception as e:
            return f"❌ read error: {e}"

        df = _normalise_df(df)
        df["_dt"] = pd.to_datetime(df[COL_DATE], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date

        if mask.any():
            for col, val in new_row.items():
                if val is not None and col in df.columns:
                    df.loc[mask, col] = val
            df.drop(columns=["_dt"])[ALL_COLS].to_excel(path, index=False)
            return f"✅ updated {target_date} → {scrape['price']:.2f}"
        else:
            df = df.drop(columns=["_dt"])
            combined = pd.concat(
                [pd.DataFrame([new_row], columns=ALL_COLS), df],
                ignore_index=True
            )
            combined[ALL_COLS].to_excel(path, index=False)
            return f"✅ added {target_date} → {scrape['price']:.2f}"
    else:
        pd.DataFrame([new_row], columns=ALL_COLS).to_excel(path, index=False)
        return f"✅ created {target_date} → {scrape['price']:.2f}"


def scrape_masi20(session: requests.Session) -> float | None:
    # Try futures page first
    try:
        r = session.get("https://futures.casablanca-bourse.com/",
                        timeout=20, verify=False)
        soup = BeautifulSoup(r.text, "html.parser")
        for table in soup.find_all("table"):
            if "MASI" in table.get_text().upper():
                for row in table.find_all("tr"):
                    cells = [td.get_text(strip=True)
                             for td in row.find_all(["td","th"])]
                    for cell in cells:
                        val = _num(cell)
                        if val and 900 < val < 4000:
                            log.info(f"      MASI20 from futures: {val}")
                            return val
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
                val  = _num(span.get_text(strip=True) if span
                            else td.get_text(" ", strip=True))
                if val and 900 < val < 4000:
                    log.info(f"      MASI20 from BVC index: {val}")
                    return val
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
        # Deduplicate columns (case-insensitive)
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
            pd.concat(
                [pd.DataFrame([new_row], columns=COLS),
                 df.drop(columns=["_dt"])[COLS]],
                ignore_index=True
            ).to_excel(path, index=False)
    else:
        pd.DataFrame([new_row], columns=COLS).to_excel(path, index=False)
    return f"✅ MASI20 {target_date} → {valeur:,.4f}"


def main():
    today = date.today()
    if today.weekday() >= 5:
        log.info(f"Weekend ({today.strftime('%A')}) — skipping")
        return 0

    log.info("=" * 64)
    log.info(f"  MASI20 Scraper — {today.strftime('%A %d/%m/%Y')}")
    log.info(f"  Expected columns: {ALL_COLS}")
    log.info("=" * 64)

    log.info("  Building BVC session…")
    session = _make_session()

    ok = fail = 0
    results = {}

    for i, ticker in enumerate(TICKERS, 1):
        log.info(f"\n  [{i:02d}/20] {ticker}…")
        scrape = scrape_ticker(ticker, session)
        status = write_ticker(ticker, scrape, today)
        log.info(f"    → {status}")
        results[ticker] = status
        ok   += 1 if "✅" in status else 0
        fail += 1 if "❌" in status else 0
        time.sleep(1.0)

    log.info(f"\n  Scraping MASI20…")
    masi_val = scrape_masi20(session)
    if masi_val:
        log.info(f"    {write_masi20(masi_val, today)}")
    else:
        log.warning("    ⚠️  MASI20 not found")

    # Save run log
    (DATA_DIR / "last_scrape.json").write_text(json.dumps({
        "date": today.isoformat(),
        "ok": ok, "fail": fail,
        "masi20": masi_val,
        "results": results,
        "run_at": datetime.now().isoformat(),
        "columns": ALL_COLS,
    }, indent=2, ensure_ascii=False))

    log.info(f"\n{'='*64}")
    log.info(f"  Result: {ok}/20 OK | {fail} failed")
    log.info(f"{'='*64}")
    return 1 if fail > 15 else 0


if __name__ == "__main__":
    sys.exit(main())
