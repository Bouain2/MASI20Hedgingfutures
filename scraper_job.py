"""
scraper_job.py
==============
Runs via GitHub Actions at 15:45 Morocco time every weekday.
Scrapes all 20 MASI20 constituents + MASI20 index from BVC,
writes closing data to data/*.xlsx and data/MASI20.xlsx.

All column names match app.py exactly.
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
COL_HIGH   = "+haut du jour"
COL_LOW    = "+bas du jour"
COL_QTY    = "Nombre de titres échangés"
COL_VOL    = "Volume des échanges"
COL_NTRANS = "Nombre de contrats"
COL_CAP    = "Capitalisation"
COL_ADJ    = "Cours ajusté"
ALL_COLS   = [COL_DATE, COL_INST, COL_TICK, COL_OPEN, COL_CLOSE,
              COL_HIGH, COL_LOW, COL_QTY, COL_VOL, COL_NTRANS, COL_CAP, COL_ADJ]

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

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")


# ── Number parsing ────────────────────────────────────────────────────────────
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


# ── HTML parser — confirmed BVC French label structure ────────────────────────
def _parse_page(html: str) -> dict:
    from bs4 import BeautifulSoup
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
                    import re as _re
                    m = _re.search(r"[-+]?\d[\d\s,\.]*", raw)
                    result[key] = _num(m.group()) if m else None
                else:
                    result[key] = _num(raw)
                break
    return result


# ── Scrape one ticker ─────────────────────────────────────────────────────────
def scrape_ticker(ticker: str) -> dict:
    url_fr = (f"https://www.casablanca-bourse.com/fr/live-market/"
              f"instruments/{ticker}?pwa=1")

    # 1. requests (fast)
    for attempt in range(2):
        try:
            sess = requests.Session()
            sess.headers["User-Agent"] = UA
            # Hit homepage first to get session cookies
            sess.get("https://www.casablanca-bourse.com/", timeout=10, verify=False)
            r = sess.get(url_fr, timeout=25, verify=False)
            if r.status_code == 200 and len(r.text) > 2000:
                parsed = _parse_page(r.text)
                if parsed.get("price") and parsed["price"] > 0:
                    parsed["method"] = "requests"
                    return parsed
        except Exception as e:
            log.warning(f"  {ticker} requests attempt {attempt+1}: {e}")
            time.sleep(2)

    # 2. Selenium (reliable fallback)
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
        opts.add_argument("--window-size=1920,1080")
        opts.add_argument(f"user-agent={UA}")
        for bin_path in ["/usr/bin/chromium-browser",
                         "/usr/bin/chromium",
                         "/snap/bin/chromium"]:
            if Path(bin_path).exists():
                opts.binary_location = bin_path
                break

        # Find chromedriver
        driver_path = "/usr/bin/chromedriver"
        if not Path(driver_path).exists():
            from webdriver_manager.chrome import ChromeDriverManager
            from selenium.webdriver.chrome.service import Service as _Svc
            driver = webdriver.Chrome(
                service=_Svc(ChromeDriverManager().install()), options=opts)
        else:
            driver = webdriver.Chrome(
                service=Service(driver_path), options=opts)

        driver.get(url_fr)
        try:
            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.XPATH,
                    "//*[normalize-space(text())='Cours (MAD)' or "
                    "normalize-space(text())='Ouverture' or "
                    "normalize-space(text())='Plus haut']"
                ))
            )
            time.sleep(0.8)
        except Exception:
            time.sleep(5)

        html = driver.page_source
        driver.quit()

        parsed = _parse_page(html)
        parsed["method"] = "selenium"
        return parsed

    except Exception as e:
        log.error(f"  {ticker} Selenium error: {e}")
        return {"price": None, "error": str(e), "method": "failed"}


# ── Write to Excel ────────────────────────────────────────────────────────────
def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.match(r'^\d+\.?\d*$|^nan$|^None$')]
    dc = COL_DATE if COL_DATE in df.columns else df.columns[0]
    df = df[df[dc].astype(str).str.strip() != dc]
    df = df[df[dc].astype(str).str.strip() != "Séance"]
    keep = [c for c in ALL_COLS if c in df.columns]
    df = df[keep]
    for col in ALL_COLS:
        if col not in df.columns:
            df[col] = None
    for col in ALL_COLS[3:]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df[ALL_COLS]


def write_ticker(ticker: str, scrape: dict, target_date: date) -> str:
    if not scrape.get("price"):
        return f"❌ {ticker}: no price — {scrape.get('error','?')[:60]}"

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
            df.drop(columns=["_dt"])[ALL_COLS].to_excel(path, index=False)
            return f"✅ {ticker}: updated {target_date} → {scrape['price']:.2f}"
        else:
            df = df.drop(columns=["_dt"])
            pd.concat([pd.DataFrame([new_row], columns=ALL_COLS), df],
                      ignore_index=True)[ALL_COLS].to_excel(path, index=False)
            return f"✅ {ticker}: added   {target_date} → {scrape['price']:.2f}"
    else:
        pd.DataFrame([new_row], columns=ALL_COLS).to_excel(path, index=False)
        return f"✅ {ticker}: created {target_date} → {scrape['price']:.2f}"


# ── MASI20 index from futures page ───────────────────────────────────────────
def scrape_masi20() -> float | None:
    """Scrape MASI20 spot from futures.casablanca-bourse.com — most reliable source."""
    try:
        r = requests.get(
            "https://futures.casablanca-bourse.com/",
            headers={"User-Agent": UA}, timeout=25, verify=False
        )
        from bs4 import BeautifulSoup
        import re
        soup = BeautifulSoup(r.text, "html.parser")

        # Look for the MASI.20 section and its Valeur cell
        # The page has: MASI.20 | VALEUR | VEILLE | VARIATION ...
        for table in soup.find_all("table"):
            text = table.get_text()
            if "MASI" in text.upper():
                for row in table.find_all("tr"):
                    cells = [td.get_text(strip=True) for td in row.find_all(["td","th"])]
                    for cell in cells:
                        val = _num(cell)
                        if val and 900 < val < 4000:
                            log.info(f"    MASI20 from futures table: {val}")
                            return val

        # Fallback: any number in the right range on the page
        nums = re.findall(r"[\d\s]+,\d{2}", r.text)
        for n in nums:
            val = _num(n)
            if val and 900 < val < 4000:
                return val
    except Exception as e:
        log.warning(f"  MASI20 futures scrape error: {e}")

    # Last resort: BVC MASI20 index page
    try:
        r2 = requests.get(
            "https://www.casablanca-bourse.com/fr/live-market/indices/MSI20?pwa=1",
            headers={"User-Agent": UA}, timeout=20, verify=False
        )
        from bs4 import BeautifulSoup
        soup2 = BeautifulSoup(r2.text, "html.parser")
        for tr in soup2.find_all("tr"):
            th = tr.find("th")
            td = tr.find("td")
            if th and td:
                key = th.get_text(strip=True).lower()
                if "valeur" in key or "cours" in key:
                    span = td.find("span", attrs={"dir":"ltr"})
                    raw  = span.get_text(strip=True) if span \
                           else td.get_text(" ", strip=True)
                    val = _num(raw)
                    if val and 900 < val < 4000:
                        return val
    except Exception as e:
        log.warning(f"  MASI20 BVC index scrape error: {e}")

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
            df = df.drop(columns=["_dt"])
            pd.concat([pd.DataFrame([new_row], columns=COLS), df[COLS]],
                      ignore_index=True).to_excel(path, index=False)
    else:
        pd.DataFrame([new_row], columns=COLS).to_excel(path, index=False)
    return f"✅ MASI20: {target_date} → {valeur:,.4f}"


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    today = date.today()
    if today.weekday() >= 5:
        log.info(f"Weekend ({today.strftime('%A')}) — skipping")
        return 0

    log.info("=" * 64)
    log.info(f"  MASI20 Auto-Scraper — {today.strftime('%A %d/%m/%Y')}")
    log.info(f"  Target date: {today}")
    log.info("=" * 64)

    ok = fail = 0
    results = {}

    for ticker in TICKERS:
        log.info(f"\n  [{TICKERS.index(ticker)+1:02d}/20] {ticker}…")
        scrape = scrape_ticker(ticker)
        status = write_ticker(ticker, scrape, today)
        log.info(f"    {status}")
        results[ticker] = status
        if "✅" in status:
            ok += 1
        else:
            fail += 1
        time.sleep(1.2)

    log.info(f"\n  Scraping MASI20 index…")
    masi_val = scrape_masi20()
    if masi_val:
        masi_status = write_masi20(masi_val, today)
        log.info(f"    {masi_status}")
    else:
        log.warning("    ⚠️  MASI20 value not found")

    log.info("\n" + "=" * 64)
    log.info(f"  Results: {ok}/20 OK | {fail} failed")
    log.info("=" * 64)

    # Write a run log
    log_path = REPO_ROOT / "data" / "last_scrape.json"
    log_data = {
        "date":    today.isoformat(),
        "ok":      ok,
        "fail":    fail,
        "masi20":  masi_val,
        "results": results,
        "run_at":  datetime.now().isoformat(),
    }
    log_path.write_text(json.dumps(log_data, indent=2, ensure_ascii=False))

    if fail > 15:
        log.error("Too many failures — marking workflow as failed")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
