"""
scraper_job.py — Run by GitHub Actions at 15:45 Morocco time (Mon–Fri)
=======================================================================
Scrapes the 20 MASI20 constituents + MASI20 index from BVC,
writes closing data to the Excel files in data/, commits via git.

No Streamlit, no browser UI — pure headless Python.
"""

import json
import logging
import sys
import time
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import requests
import urllib3

urllib3.disable_warnings()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ── Paths ──────────────────────────────────────────────────────────────────────
REPO_ROOT = Path(__file__).resolve().parent
DATA_DIR  = REPO_ROOT / "data"
DATA_DIR.mkdir(exist_ok=True)

# ── Column constants (must match app.py exactly) ───────────────────────────────
COL_DATE  = "Séance"
COL_INST  = "Instrument"
COL_TICK  = "Ticker"
COL_OPEN  = "Ouverture"
COL_CLOSE = "Dernier Cours"
COL_HIGH  = "+haut du jour"
COL_LOW   = "+bas du jour"
COL_QTY   = "Nombre de titres échangés"
COL_VOL   = "Volume des échanges"
COL_NTRANS= "Nombre de contrats"
COL_CAP   = "Capitalisation"
COL_ADJ   = "Cours ajusté"
ALL_COLS  = [COL_DATE, COL_INST, COL_TICK, COL_OPEN, COL_CLOSE,
             COL_HIGH, COL_LOW, COL_QTY, COL_VOL, COL_NTRANS, COL_CAP, COL_ADJ]

# MASI20 column constants
MASI20_COLS = [
    "séance", "code indice", "libellé indice", "valeur indice",
    "plus haut", "plus bas", "Variation veille", "Variation 31/12",
]

# ── Ticker list ────────────────────────────────────────────────────────────────
TICKERS = [
    "ATW","IAM","BCP","LHM","MSA","ADH","BOA","TQM","CMKC","CSR",
    "CIH","CDM","MNG","WAA","CMA","SID","AFM","COSU","DARI","HPS",
]
TICKER_NAMES = {
    "ATW":"Attijariwafa Bank","IAM":"Itissalat Al-Maghrib","BCP":"Banque Centrale Populaire",
    "LHM":"LafargeHolcim Maroc","MSA":"Marsa Maroc","ADH":"Addoha","BOA":"Bank of Africa",
    "TQM":"Total Maroc","CMKC":"Ciments du Maroc","CSR":"Cosumar","CIH":"CIH Bank",
    "CDM":"Crédit du Maroc","MNG":"Managem","WAA":"Wafa Assurance",
    "CMA":"Co-working Space Maroc","SID":"Sonasid","AFM":"Afma","COSU":"Cosumar",
    "DARI":"Dari Couspate","HPS":"HPS",
}

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")


def _clean_num(raw: str) -> float | None:
    if not raw:
        return None
    s = str(raw).strip().replace("\xa0","").replace("\u202f","").replace(" ","")
    import re
    s = re.sub(r"[^\d,\.\-\+]", "", s)
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def _parse_html(html: str) -> dict:
    """Parse BVC instrument page — confirmed French label structure."""
    from bs4 import BeautifulSoup
    import re

    result = {k: None for k in
              ["price","change_pct","open","high","low","prev_close",
               "volume_mad","qty_traded","n_trans","capitalisation"]}

    soup = BeautifulSoup(html, "html.parser")
    data = {}
    for tr in soup.find_all("tr"):
        th = tr.find("th")
        td = tr.find("td")
        if th and td:
            key = th.get_text(strip=True)
            span = td.find("span", attrs={"dir": "ltr"})
            val  = span.get_text(strip=True) if span else td.get_text(" ", strip=True).strip()
            if key and val and key != val:
                data[key] = val

    FR_MAP = [
        ("price",          ["Cours (MAD)", "Cours"]),
        ("change_pct",     ["Variation"]),
        ("open",           ["Ouverture"]),
        ("high",           ["Plus haut"]),
        ("low",            ["Plus bas"]),
        ("prev_close",     ["Cours de clôture veille","Cours de cloture veille",
                            "Cours de clôture préc.","Previous closing price"]),
        ("capitalisation", ["Capitalisation","Capitalisation (MAD)"]),
        ("volume_mad",     ["Volume des échanges (MAD)","Volume des échanges","Volume"]),
        ("qty_traded",     ["Quantité échangée","Nombre de titres échangés"]),
        ("n_trans",        ["Nombre de transactions","Nombre de contrats"]),
    ]
    for key, labels in FR_MAP:
        if result[key] is not None:
            continue
        for lbl in labels:
            if lbl in data:
                raw = data[lbl]
                if key == "change_pct":
                    import re
                    m = re.search(r"[-+]?\d[\d\s,\.]*", raw)
                    result[key] = _clean_num(m.group()) if m else None
                else:
                    result[key] = _clean_num(raw)
                break
    return result


def scrape_ticker(ticker: str) -> dict:
    """Scrape one ticker — requests/fr first, Selenium fallback."""
    url_fr = f"https://www.casablanca-bourse.com/fr/live-market/instruments/{ticker}?pwa=1"

    # Try requests
    try:
        s = requests.Session()
        s.headers["User-Agent"] = UA
        r = s.get(url_fr, timeout=30, verify=False)
        if r.status_code == 200 and len(r.text) > 2000:
            parsed = _parse_html(r.text)
            if parsed.get("price") and parsed["price"] > 0:
                parsed["method"] = "requests/fr"
                return parsed
    except Exception as e:
        log.warning(f"  {ticker} requests failed: {e}")

    # Selenium fallback
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        opts = Options()
        opts.add_argument("--headless=new")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
        opts.add_argument("--disable-gpu")
        opts.add_argument(f"user-agent={UA}")
        # GitHub Actions: system chromium
        for bin_path in ["/usr/bin/chromium-browser", "/usr/bin/chromium"]:
            if Path(bin_path).exists():
                opts.binary_location = bin_path
                break

        driver = webdriver.Chrome(service=Service("/usr/bin/chromedriver"), options=opts)
        driver.get(url_fr)
        try:
            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.XPATH,
                    "//*[normalize-space(text())='Cours (MAD)' or "
                    "normalize-space(text())='Ouverture']")))
            time.sleep(0.5)
        except Exception:
            time.sleep(5)
        html = driver.page_source
        driver.quit()

        parsed = _parse_html(html)
        parsed["method"] = "selenium/fr"
        return parsed
    except Exception as e:
        log.error(f"  {ticker} Selenium failed: {e}")
        return {"price": None, "error": str(e), "method": "failed"}


def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.match(r'^\d+\.?\d*$|^nan$|^None$')]
    date_col = COL_DATE if COL_DATE in df.columns else df.columns[0]
    df = df[df[date_col].astype(str).str.strip() != date_col]
    df = df[df[date_col].astype(str).str.strip() != "Séance"]
    keep = [c for c in ALL_COLS if c in df.columns]
    df = df[keep]
    for col in ALL_COLS:
        if col not in df.columns:
            df[col] = None
    for col in ALL_COLS[3:]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df[ALL_COLS]


def write_to_excel(ticker: str, scrape: dict, target_date: date) -> str:
    """Write one closing row to data/<ticker>.xlsx."""
    if not scrape.get("price"):
        return f"❌ {ticker}: no price"

    path      = DATA_DIR / f"{ticker}.xlsx"
    inst_name = TICKER_NAMES.get(ticker, ticker)
    new_row   = {
        COL_DATE:   target_date.strftime("%d/%m/%Y"),
        COL_INST:   inst_name,
        COL_TICK:   ticker,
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

    if path.exists():
        df = pd.read_excel(path, dtype={COL_DATE: str})
        df = _clean_df(df)
        df["_dt"] = pd.to_datetime(df[COL_DATE], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date

        if mask.any():
            for col, val in new_row.items():
                if val is not None and col in df.columns:
                    df.loc[mask, col] = val
            df = df.drop(columns=["_dt"])
            df[ALL_COLS].to_excel(path, index=False)
            return f"✅ {ticker}: updated {target_date}"
        else:
            df = df.drop(columns=["_dt"])
            combined = pd.concat(
                [pd.DataFrame([new_row], columns=ALL_COLS), df],
                ignore_index=True
            )
            combined[ALL_COLS].to_excel(path, index=False)
            return f"✅ {ticker}: added {target_date} → {scrape['price']:.2f}"
    else:
        pd.DataFrame([new_row], columns=ALL_COLS).to_excel(path, index=False)
        return f"✅ {ticker}: created {target_date} → {scrape['price']:.2f}"


def scrape_masi20_futures() -> float | None:
    """Get MASI20 spot from futures.casablanca-bourse.com."""
    try:
        r = requests.get("https://futures.casablanca-bourse.com/",
                         headers={"User-Agent": UA}, timeout=20, verify=False)
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(r.text, "html.parser")
        for td in soup.find_all("td"):
            txt = td.get_text(strip=True).replace(",",".").replace(" ","")
            try:
                v = float(txt)
                if 1000 < v < 3000:
                    return v
            except Exception:
                pass
    except Exception:
        pass
    return None


def write_masi20(valeur: float, target_date: date) -> str:
    """Write MASI20 index value to data/MASI20.xlsx."""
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
        df["_dt"] = pd.to_datetime(df[COLS[0]], dayfirst=True, errors="coerce")
        mask = df["_dt"].dt.date == target_date
        if mask.any():
            df.loc[mask, "valeur indice"] = valeur
            df.drop(columns=["_dt"])[COLS].to_excel(path, index=False)
        else:
            df = df.drop(columns=["_dt"])
            combined = pd.concat(
                [pd.DataFrame([new_row], columns=COLS), df[COLS]],
                ignore_index=True)
            combined.to_excel(path, index=False)
    else:
        pd.DataFrame([new_row], columns=COLS).to_excel(path, index=False)

    return f"✅ MASI20: {target_date} → {valeur:,.4f}"


def main():
    today = date.today()
    if today.weekday() >= 5:
        log.info(f"Weekend ({today}) — skipping")
        return

    log.info("=" * 60)
    log.info(f"  MASI20 Auto-Scraper — {today.strftime('%A %d/%m/%Y')}")
    log.info("=" * 60)

    ok, fail = 0, 0
    for ticker in TICKERS:
        log.info(f"  Scraping {ticker}…")
        scrape = scrape_ticker(ticker)
        if scrape.get("price"):
            status = write_to_excel(ticker, scrape, today)
            log.info(f"    {status}")
            ok += 1
        else:
            log.warning(f"    ❌ {ticker}: {scrape.get('error','no price')}")
            fail += 1
        time.sleep(1.5)   # polite pause between requests

    # MASI20 index
    log.info("  Scraping MASI20 futures…")
    masi_val = scrape_masi20_futures()
    if masi_val:
        status = write_masi20(masi_val, today)
        log.info(f"    {status}")
    else:
        log.warning("    ⚠️ MASI20 not found")

    log.info("=" * 60)
    log.info(f"  Done: {ok} OK, {fail} failed")
    log.info("=" * 60)

    if fail > ok:
        sys.exit(1)   # fail the GitHub Action if majority failed


if __name__ == "__main__":
    main()
