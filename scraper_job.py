"""
scraper_job.py — GitHub Actions daily scraper
==============================================
Runs at 15:45 Morocco time (14:45 UTC) via GitHub Actions.
Uses ONLY requests — no Selenium, no Chromium, no browser.
BVC pages are server-side rendered and respond to requests
when the session cookie is set correctly.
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

# ── Column constants — must match app.py exactly ──────────────────────────────
COL_DATE   = "Séance"
COL_INST   = "Instrument"
COL_TICK   = "Ticker"
COL_OPEN   = "Ouverture"
COL_CLOSE  = "Dernier Cours"
COL_HIGH   = "Plus haut du jour"
COL_LOW    = "Plus bas du jour"
COL_QTY    = "Nombre de titres échangés"
COL_VOL    = "Volume des échanges"
COL_NTRANS = "Nombre de transactions"
COL_VAR    = "Variation"
COL_CAP    = "Capitalisation"
COL_ADJ    = "Cours ajusté"
ALL_COLS   = [COL_DATE, COL_INST, COL_TICK, COL_OPEN, COL_CLOSE,
              COL_HIGH, COL_LOW, COL_QTY, COL_VOL, COL_NTRANS, COL_VAR, COL_CAP, COL_ADJ]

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
    """Create a session that mimics a real browser exactly."""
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
    # Hit homepage to get session cookies (critical for BVC)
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
    """Parse BVC instrument page — confirmed French label structure."""
    import re
    result = {k: None for k in
              ["price","change_pct","open","high","low","prev_close",
               "volume_mad","qty_traded","n_trans","capitalisation"]}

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

    FR_MAP = [
        ("price",          ["Cours (MAD)", "Cours"]),
        ("change_pct",     ["Variation"]),
        ("open",           ["Ouverture"]),
        ("high",           ["Plus haut", "Plus haut du jour"]),
        ("low",            ["Plus bas", "Plus bas du jour"]),
        ("prev_close",     ["Cours de clôture veille","Cours de cloture veille",
                            "Cours de clôture préc.","Previous closing price"]),
        ("capitalisation", ["Capitalisation","Capitalisation (MAD)"]),
        ("volume_mad",     ["Volume des échanges (MAD)","Volume des échanges","Volume"]),
        ("qty_traded",     ["Quantité échangée","Nombre de titres échangés"]),
        ("n_trans",        ["Nombre de transactions","Nombre de contrats"]),
    ]
    for key, labels in FR_MAP:
        for lbl in labels:
            if lbl in data:
                raw = data[lbl]
                if key == "change_pct":
                    m = re.search(r"[-+]?\d[\d\s,\.]*", raw)
                    result[key] = _num(m.group()) if m else None
                else:
                    result[key] = _num(raw)
                break
    return result


def scrape_ticker(ticker: str, session: requests.Session) -> dict:
    """Scrape one ticker using the shared session (cookies already set)."""
    url = (f"https://www.casablanca-bourse.com/fr/live-market/"
           f"instruments/{ticker}?pwa=1")

    for attempt in range(3):
        try:
            r = session.get(url, timeout=30, verify=False)
            log.info(f"      HTTP {r.status_code} | {len(r.text)} chars")

            if r.status_code == 403:
                log.warning(f"      403 on attempt {attempt+1} — waiting 3s")
                time.sleep(3)
                # Refresh cookies on 403
                session.get("https://www.casablanca-bourse.com/", timeout=10, verify=False)
                continue

            if r.status_code == 200 and len(r.text) > 1000:
                parsed = _parse_page(r.text)
                if parsed.get("price") and parsed["price"] > 0:
                    return parsed
                else:
                    log.warning(f"      Page loaded but price not found")
                    # Log a snippet to debug
                    log.info(f"      HTML snippet: {r.text[2000:2500]!r}")

        except Exception as e:
            log.warning(f"      Attempt {attempt+1} error: {e}")
            time.sleep(2)

    return {"price": None, "error": "all attempts failed"}


def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
    """Clean and standardize dataframe columns."""
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.match(r'^\d+\.?\d*$|^nan$|^None$')]
    dc = COL_DATE if COL_DATE in df.columns else df.columns[0]
    df = df[df[dc].astype(str).str.strip() != dc]
    df = df[df[dc].astype(str).str.strip() != "Séance"]
    
    # Keep all columns that are in ALL_COLS
    keep = [c for c in ALL_COLS if c in df.columns]
    df = df[keep]
    
    # Add missing columns with None values
    for col in ALL_COLS:
        if col not in df.columns:
            df[col] = None
    
    # Convert numeric columns
    for col in ALL_COLS[3:]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    
    return df[ALL_COLS]


def write_ticker(ticker: str, scrape: dict, target_date: date) -> str:
    """Write or update ticker data to Excel file."""
    if not scrape.get("price"):
        return f"❌ {ticker}: no price"

    path = DATA_DIR / f"{ticker}.xlsx"
    new_row = {
        COL_DATE:   target_date.strftime("%d/%m/%Y"),
        COL_INST:   TICKER_NAMES.get(ticker, ticker),
        COL_TICK:   ticker,
        COL_OPEN:   scrape.get("open"),
        COL_CLOSE:  scrape.get("price"),
        COL_HIGH:   scrape.get("high"),
        COL_LOW:    scrape.get("low"),
        COL_QTY:    scrape.get("qty_traded"),
        COL_VOL:    scrape.get("volume_mad"),
        COL_NTRANS: scrape.get("n_trans"),
        COL_VAR:    scrape.get("change_pct"),
        COL_CAP:    scrape.get("capitalisation"),
        COL_ADJ:    scrape.get("price"),
    }

    if path.exists():
        df = pd.read_excel(path, dtype={COL_DATE: str})
        df = _clean_df(df)
        df["_dt"] = pd.to_datetime(df[COL_DATE], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date
        
        if mask.any():
            # Update existing row
            for col, val in new_row.items():
                if val is not None and col in df.columns:
                    df.loc[mask, col] = val
            df.drop(columns=["_dt"])[ALL_COLS].to_excel(path, index=False)
            return f"✅ updated {target_date} → {scrape['price']:.2f}"
        else:
            # Add new row at the top
            df = df.drop(columns=["_dt"])
            pd.concat([pd.DataFrame([new_row], columns=ALL_COLS), df],
                      ignore_index=True)[ALL_COLS].to_excel(path, index=False)
            return f"✅ added {target_date} → {scrape['price']:.2f}"
    else:
        # Create new file with all columns
        pd.DataFrame([new_row], columns=ALL_COLS).to_excel(path, index=False)
        return f"✅ created {target_date} → {scrape['price']:.2f}"


def scrape_masi20(session: requests.Session) -> float | None:
    """Get MASI20 from futures page."""
    import re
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
                            return val
    except Exception as e:
        log.warning(f"  Futures MASI20 error: {e}")

    # Fallback: BVC index page
    try:
        r2 = session.get(
            "https://www.casablanca-bourse.com/fr/live-market/indices/MSI20?pwa=1",
            timeout=20, verify=False)
        for tr in BeautifulSoup(r2.text, "html.parser").find_all("tr"):
            th = tr.find("th")
            td = tr.find("td")
            if th and td:
                if "valeur" in th.get_text(strip=True).lower():
                    span = td.find("span", attrs={"dir":"ltr"})
                    raw = span.get_text(strip=True) if span \
                          else td.get_text(" ", strip=True)
                    val = _num(raw)
                    if val and 900 < val < 4000:
                        return val
    except Exception as e:
        log.warning(f"  BVC MASI20 index error: {e}")
    return None


def write_masi20(valeur: float, target_date: date) -> str:
    """Write or update MASI20 data to Excel file."""
    path = DATA_DIR / "MASI20.xlsx"
    COLS = MASI20_COLS
    new_row = {
        "séance": target_date.strftime("%d/%m/%Y"),
        "code indice": "MSI20", "libellé indice": "MASI 20",
        "valeur indice": valeur, "plus haut": None,
        "plus bas": None, "Variation veille": None, "Variation 31/12": None,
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


def main():
    today = date.today()
    if today.weekday() >= 5:
        log.info(f"Weekend — skipping"); return 0

    log.info("=" * 64)
    log.info(f"  MASI20 Scraper — {today.strftime('%A %d/%m/%Y')}")
    log.info("=" * 64)

    # ONE shared session with cookies for all 20 tickers
    log.info("  Building session with BVC cookies…")
    session = _make_session()

    ok = fail = 0
    results = {}

    for i, ticker in enumerate(TICKERS, 1):
        log.info(f"\n  [{i:02d}/20] {ticker}…")
        scrape = scrape_ticker(ticker, session)
        status = write_ticker(ticker, scrape, today)
        log.info(f"    {ticker}: {status}")
        results[ticker] = status
        if "✅" in status:
            ok += 1
        else:
            fail += 1
        time.sleep(1.0)  # polite — avoid rate limiting

    log.info(f"\n  Scraping MASI20…")
    masi_val = scrape_masi20(session)
    if masi_val:
        log.info(f"    {write_masi20(masi_val, today)}")
    else:
        log.warning("    ⚠️  MASI20 not found")

    # Save run log
    (DATA_DIR / "last_scrape.json").write_text(json.dumps({
        "date": today.isoformat(), "ok": ok, "fail": fail,
        "masi20": masi_val, "results": results,
        "run_at": datetime.now().isoformat(),
    }, indent=2, ensure_ascii=False))

    log.info(f"\n{'='*64}")
    log.info(f"  {ok}/20 OK | {fail} failed")
    log.info(f"{'='*64}")
    return 1 if fail > 15 else 0


if __name__ == "__main__":
    sys.exit(main())
