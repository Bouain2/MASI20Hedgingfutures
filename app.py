[...existing file content with modifications to import and function calls...]

# Add this import at the top of the file with your other Selenium imports:
from selenium.webdriver.chrome.service import Service

# ─────────────────────────────────────────────────────────────────────────
# Modified scrape_bvc_ticker function with improved webdriver setup
# ─────────────────────────────────────────────────────────────────────────

def scrape_bvc_ticker(ticker: str) -> dict:
    """
    Scrape live BVC ticker data for a single ticker.
    """
    opts = webdriver.ChromeOptions()
    opts.add_argument("--headless")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    
    # Point to the specific location where 'chromium-driver' installs it
    service = Service("/usr/bin/chromedriver")
    driver = webdriver.Chrome(service=service, options=opts)
    
    # ... rest of your scrape_bvc_ticker implementation ...


# ─────────────────────────────────────────────────────────────────────────
# Modified scrape_futures_selenium function with improved webdriver setup
# ─────────────────────────────────────────────────────────────────────────

def scrape_futures_selenium() -> dict:
    """
    Scrape futures contracts data using Selenium.
    """
    opts = webdriver.ChromeOptions()
    opts.add_argument("--headless")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    
    # Point to the specific location where 'chromium-driver' installs it
    service = Service("/usr/bin/chromedriver")
    driver = webdriver.Chrome(service=service, options=opts)
    
    # ... rest of your scrape_futures_selenium implementation ...
