"""
browser/open_chrome.py
-----------------------
Handles Chrome WebDriver setup using Portable Chrome in stealth mode.
Stealth mode hides all Selenium/automation fingerprints from anti-bot systems.
"""

import os
import time
import glob
import socket
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.chrome.service import Service


# ── Stealth JS injected into every page before it loads ─────────────────────
STEALTH_JS = """
// Overwrite the 'webdriver' property to undefined
Object.defineProperty(navigator, 'webdriver', { get: () => undefined });

// Overwrite plugins to look like a real browser
Object.defineProperty(navigator, 'plugins', {
    get: () => [1, 2, 3, 4, 5],
});

// Overwrite languages
Object.defineProperty(navigator, 'languages', {
    get: () => ['en-US', 'en'],
});

// Fix chrome runtime
window.chrome = {
    runtime: {},
    loadTimes: function() {},
    csi: function() {},
    app: {}
};

// Overwrite permissions
const originalQuery = window.navigator.permissions.query;
window.navigator.permissions.query = (parameters) => (
    parameters.name === 'notifications' ?
        Promise.resolve({ state: Notification.permission }) :
        originalQuery(parameters)
);

// Remove automation-related properties
delete window.cdc_adoQpoasnfa76pfcZLmcfl_Array;
delete window.cdc_adoQpoasnfa76pfcZLmcfl_Promise;
delete window.cdc_adoQpoasnfa76pfcZLmcfl_Symbol;
"""


def _clean_session_locks(session_dir: str, log):
    """Remove stale Chrome lock files that cause silent crashes on relaunch."""
    lock_patterns = [
        os.path.join(session_dir, "**", "lockfile"),
        os.path.join(session_dir, "**", "SingletonLock"),
        os.path.join(session_dir, "**", "SingletonCookie"),
        os.path.join(session_dir, "**", "SingletonSocket"),
    ]
    removed = 0
    for pattern in lock_patterns:
        for lock_file in glob.glob(pattern, recursive=True):
            try:
                os.remove(lock_file)
                log(f"  Removed lock: {os.path.basename(lock_file)}")
                removed += 1
            except Exception as e:
                log(f"  Could not remove {lock_file}: {e}")
    if removed:
        log(f"Cleaned {removed} stale lock file(s)")
    else:
        log("No stale locks found")


def _find_free_port(start: int = 9222) -> int:
    """Find a free debugging port starting from `start`."""
    port = start
    while port < 9300:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port      # port is free
            except OSError:
                port += 1        # port in use, try next
    return 9300                  # fallback


def create_driver(headless: bool = False, log_func=None) -> tuple:
    """
    Initialize and return a stealth Chrome WebDriver using Portable Chrome.

    Args:
        headless (bool): Run Chrome without a visible window.
        log_func (callable): Optional logging callback (e.g. GUI status updater).

    Returns:
        tuple: (driver, wait) — configured WebDriver and WebDriverWait instances.
    """

    def log(msg):
        print(msg)
        if log_func:
            log_func(msg)

    # ── Resolve paths ────────────────────────────────────────────────────────
    import sys
    if getattr(sys, 'frozen', False):
        # --onefile: bundled data (PortableChrome) extracted to sys._MEIPASS
        # session/output dirs must be next to exe (writable), not in temp
        BUNDLE_ROOT  = sys._MEIPASS
        RUNTIME_ROOT = os.path.dirname(sys.executable)
    else:
        BUNDLE_ROOT  = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        RUNTIME_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

    PORTABLE_CHROME_PATH = os.path.join(
        BUNDLE_ROOT,
        "PortableChrome",
        "App",
        "Chrome-bin",
        "chrome.exe"
    )

    # dice_session is written at runtime — must live next to exe, not in temp
    SESSION_DIR = os.path.join(RUNTIME_ROOT, "dice_session")

    # ── Validate portable Chrome exists ─────────────────────────────────────
    if not os.path.exists(PORTABLE_CHROME_PATH):
        raise FileNotFoundError(
            f"Portable Chrome not found at:\n{PORTABLE_CHROME_PATH}\n\n"
            "Please place GoogleChromePortable inside YourProject\\PortableChrome\\"
        )

    # ── Auto-create session folder ───────────────────────────────────────────
    os.makedirs(SESSION_DIR, exist_ok=True)
    log(f"Session folder ready: {SESSION_DIR}")

    # ── Clean stale lock files before launching ──────────────────────────────
    log("Cleaning stale session locks...")
    _clean_session_locks(SESSION_DIR, log)
    time.sleep(1) 

    # ── Find a free debugging port ───────────────────────────────────────────
    debug_port = _find_free_port(9222)
    log(f"Using debug port: {debug_port}")

    # ── Chrome options ───────────────────────────────────────────────────────
    options = webdriver.ChromeOptions()
    options.binary_location = PORTABLE_CHROME_PATH
    options.add_argument(f"--user-data-dir={SESSION_DIR}")
    options.add_argument("--profile-directory=Default")

    # ── Stability flags ──────────────────────────────────────────────────────
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument(f"--remote-debugging-port={debug_port}")
    options.add_argument("--disable-software-rasterizer")
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-background-networking")
    options.add_argument("--disable-default-apps")
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--start-maximized")

    # ── Stealth: hide automation fingerprints ────────────────────────────────
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    # Realistic user agent (not the default HeadlessChrome agent)
    options.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/143.0.7499.170 Safari/537.36"
    )

    if headless:
        options.add_argument("--headless=new")
        log("Running in headless mode")

    # ── Launch driver using bundled ChromeDriver ────────────────────────────
    CHROMEDRIVER_PATH = os.path.join(
        BUNDLE_ROOT,
        "PortableChrome",
        "Driver",
        "chromedriver.exe"
    )
    if not os.path.exists(CHROMEDRIVER_PATH):
        raise FileNotFoundError(
            f"ChromeDriver not found at:\n{CHROMEDRIVER_PATH}\n\n"
            "Expected: PortableChrome\\Driver\\chromedriver.exe"
        )
    log(f"Using bundled ChromeDriver: {CHROMEDRIVER_PATH}")
    driver = webdriver.Chrome(
        service=Service(CHROMEDRIVER_PATH),
        options=options
    )

    # ── Inject stealth JS before every page loads ────────────────────────────
    driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
        "source": STEALTH_JS
    })

    # ── Patch navigator.webdriver via CDP ────────────────────────────────────
    driver.execute_cdp_cmd("Network.setUserAgentOverride", {
        "userAgent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/143.0.7499.170 Safari/537.36"
        ),
        "acceptLanguage": "en-US,en;q=0.9",
        "platform": "Win32"
    })

    wait = WebDriverWait(driver, 15)
    log("Browser ready in stealth mode!")
    return driver, wait