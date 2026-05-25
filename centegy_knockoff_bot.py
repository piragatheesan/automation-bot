"""
SETUP:
    pip install playwright pyxlsb pandas openpyxl pyautogui pygetwindow
    pip install pywinauto pytesseract Pillow aiofiles logging.handlers
    playwright install chromium

RUN:
    python centegy_knockoff_bot_enterprise.py
"""

# ══════════════════════════════════════════════════════════════════════════════
# IMPORTS
# ══════════════════════════════════════════════════════════════════════════════
from __future__ import annotations

import asyncio
import concurrent.futures
import ctypes
import json
import logging
import logging.handlers
import os
import re
import sys
import time
import traceback
import threading
from collections import defaultdict
from dataclasses import dataclass, field, asdict
from datetime import datetime, timedelta
from enum import Enum
from pathlib import Path
from typing import Any, Optional
from urllib.parse import urlencode, quote

import pandas as pd
from pyxlsb import open_workbook
from playwright.async_api import (
    async_playwright, Page, Frame, Locator,
    TimeoutError as PlaywrightTimeout,
    Error as PlaywrightError,
)

# ── Optional desktop automation ───────────────────────────────────────────────
try:
    import pyautogui
    pyautogui.FAILSAFE = False
    pyautogui.PAUSE    = 0.05
    PYAUTOGUI_OK = True
except ImportError:
    PYAUTOGUI_OK = False

try:
    import pygetwindow as gw
    PYGETWINDOW_OK = True
except ImportError:
    PYGETWINDOW_OK = False

try:
    from pywinauto import Desktop as WinDesktop
    PYWINAUTO_OK = True
except ImportError:
    PYWINAUTO_OK = False

DESKTOP_AUTO = PYAUTOGUI_OK or PYGETWINDOW_OK or PYWINAUTO_OK

try:
    import pytesseract
    from PIL import Image
    import io
    OCR_AVAILABLE = True
except ImportError:
    OCR_AVAILABLE = False

# ── Keep screen awake (#16 Memory leak / screen lock protection) ──────────────
if sys.platform == "win32":
    try:
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000002 | 0x00000001)
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
# #36 CONFIG VALIDATION SYSTEM
# ══════════════════════════════════════════════════════════════════════════════
CONFIG: dict[str, Any] = {
    "base_url":     "http://10.10.40.42:7003/ATLTEST",
    "login_url":    "http://10.10.40.42:7003/ATLTEST/shsm/login.jsp",
    "knockoff_url": "http://10.10.40.42:7003/ATLTEST/gnled/shgn_gp_gp_KNOCKOFF_PAYABLE_ADVICE_TEMP_GIS.jsp",
    "adj_url":      "http://10.10.40.42:7003/ATLTEST/gnled/shgn_gp_gp_KNOCKOFF_PA_AD_ENTRY_TEMP_GIS.jsp?t=JV&exRate=1.0&currCode=001",
    "username":     "KUMARESAN.PIRAYATHEESAN",
    "password":     "Atl@123@",
    "ledger_type":  "0002",
    "voucher_type": "JV",
    "currency":     "001",
    "mis_catg":     "0005",
    "gl_account":   "1301150001",
    "page_timeout": 90_000,
    "nav_timeout":  90_000,
    "frame_wait":   20,
    "start_row":    0,
    "max_rows":     None,
    "retry_count":  3,
    "log_file":     "knockoff_bot.log",
    "state_file":   "knockoff_state.json",
    "audit_file":   "audit_trail.jsonl",
    "shots_dir":    "screenshots",
    "headless":     False,
    "screenshot_every_step": True,
    "max_log_bytes":  10 * 1024 * 1024,   # 10 MB log rotation
    "max_log_backups": 5,
}

REQUIRED_KEYS = ["base_url", "login_url", "knockoff_url", "username", "password"]

def validate_config() -> list[str]:
    """#36 Validate config before bot starts."""
    errors = []
    for key in REQUIRED_KEYS:
        if not CONFIG.get(key):
            errors.append(f"CONFIG['{key}'] is missing or empty")
    if not CONFIG["login_url"].startswith("http"):
        errors.append("login_url must start with http")
    if CONFIG.get("retry_count", 1) < 1:
        errors.append("retry_count must be >= 1")
    return errors

Path(CONFIG["shots_dir"]).mkdir(exist_ok=True)


# ══════════════════════════════════════════════════════════════════════════════
# #28 AUTOMATIC LOG ROTATION + #17 STRUCTURED LOGGING
# ══════════════════════════════════════════════════════════════════════════════
class StructuredFormatter(logging.Formatter):
    """#17 Structured log formatter with step context."""
    def format(self, record):
        ts  = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
        lvl = f"{record.levelname:<8}"
        return f"{ts}  {lvl}  {record.getMessage()}"

def setup_logging():
    """#28 Rotating file handler + console."""
    logger = logging.getLogger("bot")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()

    # Rotating file — max 10 MB, keep 5 backups
    fh = logging.handlers.RotatingFileHandler(
        CONFIG["log_file"], maxBytes=CONFIG["max_log_bytes"],
        backupCount=CONFIG["max_log_backups"], encoding="utf-8"
    )
    fh.setFormatter(StructuredFormatter())
    fh.setLevel(logging.DEBUG)

    # Console — INFO only
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(StructuredFormatter())
    ch.setLevel(logging.INFO)

    logger.addHandler(fh)
    logger.addHandler(ch)
    return logger

log = setup_logging()


# ══════════════════════════════════════════════════════════════════════════════
# #37 EXCEPTION CLASSIFICATION
# ══════════════════════════════════════════════════════════════════════════════
class BotError(Exception):
    """Base bot error — always retried."""

class NoResultsError(BotError):
    """GO returned no results — skip row, don't retry."""

class SessionExpiredError(BotError):
    """Session expired — re-login needed."""

class MismatchError(BotError):
    """Debit/Credit mismatch after KO Direct."""

class OracleError(BotError):
    """ORA-XXXXX database error from Centegy."""

class FrameNotFoundError(BotError):
    """Expected iframe not found."""

def classify_error(msg: str) -> type:
    """#37 Classify error string into exception type."""
    m = msg.lower()
    if "ora-" in m:            return OracleError
    if "session" in m:         return SessionExpiredError
    if "debit" in m and "credit" in m: return MismatchError
    if "no data" in m:         return NoResultsError
    if "frame" in m:           return FrameNotFoundError
    return BotError


# ══════════════════════════════════════════════════════════════════════════════
# #27 PERFORMANCE TIMING METRICS
# ══════════════════════════════════════════════════════════════════════════════
class Timer:
    """Context manager for timing code blocks."""
    def __init__(self, label: str):
        self.label = label
        self.elapsed = 0.0
    def __enter__(self):
        self._start = time.perf_counter()
        return self
    def __exit__(self, *_):
        self.elapsed = time.perf_counter() - self._start
        log.debug(f"  ⏱ {self.label}: {self.elapsed:.2f}s")


# ══════════════════════════════════════════════════════════════════════════════
# #38 AUDIT TRAIL TRACKING
# ══════════════════════════════════════════════════════════════════════════════
class AuditTrail:
    """#38 Writes every row result to a JSONL audit file."""
    def __init__(self, path: str):
        self.path = path

    def record(self, row_idx: int, account: str, status: str,
               jv: str, error: str, duration_s: float):
        entry = {
            "ts":        datetime.now().isoformat(),
            "row":       row_idx,
            "account":   account,
            "status":    status,
            "jv":        jv,
            "error":     error,
            "duration_s": round(duration_s, 2),
        }
        try:
            with open(self.path, "a", encoding="utf-8") as f:
                f.write(json.dumps(entry) + "\n")
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════════════
# #24 LIVE MONITORING DASHBOARD (console)
# ══════════════════════════════════════════════════════════════════════════════
class Dashboard:
    """#24 Prints a live progress dashboard to console."""
    def __init__(self, total: int):
        self.total     = total
        self.done      = 0
        self.failed    = 0
        self.no_data   = 0
        self.start_ts  = datetime.now()

    def update(self, status: str):
        if status == "COMPLETED": self.done    += 1
        elif status == "FAILED":  self.failed  += 1
        elif status == "NO_DATA": self.no_data += 1

    def print(self):
        elapsed = str(datetime.now() - self.start_ts).split(".")[0]
        pct     = (self.done + self.failed + self.no_data) / max(self.total, 1) * 100
        bar_len = 30
        filled  = int(bar_len * pct / 100)
        bar     = "█" * filled + "░" * (bar_len - filled)
        remaining = self.total - self.done - self.failed - self.no_data
        rate    = (self.done + self.failed) / max(
            (datetime.now() - self.start_ts).total_seconds(), 1)
        eta_s   = remaining / rate if rate > 0 else 0
        eta     = str(timedelta(seconds=int(eta_s)))
        print(f"\r  [{bar}] {pct:5.1f}%  ✅{self.done} ❌{self.failed} "
              f"⚠️{self.no_data}  ETA:{eta}  ⏱{elapsed}   ", end="", flush=True)


# ══════════════════════════════════════════════════════════════════════════════
# #39 SMART RESUME / CHECKPOINT SYSTEM
# ══════════════════════════════════════════════════════════════════════════════
def save_state(row: int, extra: dict | None = None):
    data = {"last_row": row, "ts": datetime.now().isoformat()}
    if extra:
        data.update(extra)
    Path(CONFIG["state_file"]).write_text(json.dumps(data, indent=2))

def load_state() -> dict:
    try:
        return json.loads(Path(CONFIG["state_file"]).read_text())
    except Exception:
        return {}

def clear_state():
    try:
        Path(CONFIG["state_file"]).unlink()
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
# EXCEL HELPERS
# ══════════════════════════════════════════════════════════════════════════════
def to_dmy(v) -> str:
    if isinstance(v, (int, float)) and v > 0:
        return (datetime(1899, 12, 30) + timedelta(days=int(v))).strftime("%d/%m/%Y")
    s = str(v or "").strip()
    return "" if s.lower() in ("", "nan", "none") else s

def find_excel() -> str:
    for pat in ("*.xlsb", "*.xlsx"):
        files = [f for f in Path(".").glob(pat)
                 if "_OUTPUT_" not in f.name and not f.name.startswith("~$")]
        if files:
            return str(files[0])
    raise FileNotFoundError("No .xlsb or .xlsx file found in current folder")

def load_excel(path: str):
    log.info(f"Loading: {Path(path).name}")
    ext = Path(path).suffix.lower()
    try:
        if ext == ".xlsx":
            try:
                df = pd.read_excel(path, sheet_name=0, engine="openpyxl")
            except Exception:
                df = pd.read_excel(path, sheet_name=0, engine="xlrd")
        elif ext == ".xls":
            df = pd.read_excel(path, sheet_name=0, engine="xlrd")
        elif ext == ".xlsb":
            df = pd.read_excel(path, sheet_name=0, engine="pyxlsb")
        else:
            raise Exception(f"Unsupported Excel type: {ext}")

        log.info(f"Excel loaded successfully ({len(df)} rows) ✅")
        return df
    except Exception as e:
        log.error(f"Failed to load Excel file: {e}")
        raise Exception(
            "Excel file is corrupted, renamed incorrectly, "
            "or exported in unsupported format.\n"
            "Open the file in Excel and Save As → "
            "Excel Workbook (*.xlsx)"
        )

def build_rows(df: pd.DataFrame) -> list[dict]:
    rows, skip = [], 0
    for i, r in df.iterrows():
        code = str(r.get("Participant Code", "") or "").strip()
        if not code or code.lower() in ("nan","none","n/a","-",""):
            skip += 1
            continue
        bcode_raw = str(r.iloc[2] if len(r) > 2 else "").strip()
        bcode_raw = "" if bcode_raw.lower() in ("nan","none","") else bcode_raw
        bname = str(r.get("Branch  Name", r.get("Branch Name","")) or "").strip()
        bcode = str(r.get("Branch Code", bcode_raw) or bcode_raw).strip()
        rows.append({
            "df_idx":  i,
            "row_idx": i + 2,
            "code":    code,
            "bname":   bname,
            "bcode":   bcode or bcode_raw,
            "date":    to_dmy(r.get("Issue Date","")),
            "amount":  str(r.get("Due Amt (incl. Tax)","") or "").strip().replace(",",""),
            "profit":  str(r.get("Profit Center Code","") or "").strip(),
            "doc_no":  str(r.get("Document No.","") or "").strip(),
        })
    if skip:
        log.info(f"Skipped {skip} blank rows")
    return rows

def safe_write(df: pd.DataFrame, idx, col: str, val):
    """Write string to DataFrame without dtype errors."""
    if col not in df.columns:
        df[col] = ""
    df[col] = df[col].astype(object)
    df.at[idx, col] = str(val) if val is not None else ""

# #23 Parallelise Excel saving using thread pool
_excel_executor = concurrent.futures.ThreadPoolExecutor(max_workers=1)

def save_excel_bg(df: pd.DataFrame, src: str) -> str:
    """#23 Save Excel in background thread so bot doesn't pause."""
    stem = Path(src).stem.split("_OUTPUT_")[0]
    ts   = datetime.now().strftime("%Y%m%d_%H%M")
    out  = Path(src).parent / f"{stem}_OUTPUT_{ts}.xlsx"
    def _save():
        for i in range(10):
            try:
                df.to_excel(str(out), index=False)
                return str(out)
            except PermissionError:
                out2 = Path(src).parent / f"{stem}_OUTPUT_{ts}_{i+1}.xlsx"
                out.__class__ = type(out2)
                out.__dict__ = out2.__dict__ if hasattr(out2,'__dict__') else {}
                time.sleep(0.5)
        import tempfile
        tmp = Path(tempfile.gettempdir()) / f"{stem}_OUTPUT_{ts}.xlsx"
        try:
            df.to_excel(str(tmp), index=False)
            return str(tmp)
        except Exception as e:
            log.error(f"Failed to save excel in bg thread: {e}")
            return ""
    future = _excel_executor.submit(_save)
    return str(out)   # return expected path immediately; save happens in background

def save_excel_sync(df: pd.DataFrame, src: str) -> str:
    """Synchronous save (used at end of run)."""
    stem = Path(src).stem.split("_OUTPUT_")[0]
    ts   = datetime.now().strftime("%Y%m%d_%H%M")
    out  = Path(src).parent / f"{stem}_OUTPUT_{ts}.xlsx"
    for i in range(10):
        try:
            df.to_excel(str(out), index=False)
            log.info(f"  Saved => {out.name}")
            return str(out)
        except PermissionError:
            out = Path(src).parent / f"{stem}_OUTPUT_{ts}_{i+1}.xlsx"
    import tempfile
    tmp = Path(tempfile.gettempdir()) / f"{stem}_OUTPUT_{ts}.xlsx"
    df.to_excel(str(tmp), index=False)
    return str(tmp)


# ══════════════════════════════════════════════════════════════════════════════
# #34 POPUP / DIALOG MANAGEMENT (Desktop + Playwright)
# ══════════════════════════════════════════════════════════════════════════════
def dismiss_desktop_popups(label: str = "", attempts: int = 4):
    """Hybrid desktop popup dismissal — Windows dialogs + PyAutoGUI."""
    if not DESKTOP_AUTO:
        return
    dismissed = 0
    for _ in range(attempts):
        found = False
        if PYWINAUTO_OK:
            try:
                for win in WinDesktop(backend="uia").windows():
                    title = (win.window_text() or "").lower()
                    if any(k in title for k in ["confirm","alert","warning","error",
                                                 "information","message","centegy",
                                                 "session","timeout","ok","dialog"]):
                        for btn_name in ["OK","Yes","Close","Confirm","&OK","&Yes"]:
                            try:
                                btn = win.child_window(title=btn_name, control_type="Button")
                                if btn.exists(timeout=0.3):
                                    btn.click_input()
                                    dismissed += 1
                                    found = True
                                    break
                            except Exception:
                                pass
            except Exception:
                pass
        try:
            for title in gw.getAllTitles():
                t = (title or "").lower()
                if any(k in t for k in ["confirm","alert","message","error",
                                         "warning","information","10.10.40"]):
                    wins = gw.getWindowsWithTitle(title)
                    if wins:
                        wins[0].activate()
                        time.sleep(0.15)
                        pyautogui.press("enter")
                        dismissed += 1
                        found = True
                        break
        except Exception:
            pass
        if not found:
            if _ == 0 and label:
                try:
                    pyautogui.press("enter")
                    time.sleep(0.2)
                    pyautogui.press("escape")
                except Exception:
                    pass
            break
    if dismissed:
        log.info(f"  [Desktop] {dismissed} popup(s) dismissed ({label})")


# ══════════════════════════════════════════════════════════════════════════════
# #15 BACKGROUND POPUP WATCHER
# ══════════════════════════════════════════════════════════════════════════════
class PopupWatcher:
    """
    #15 Runs in background, auto-dismisses Playwright dialogs on any page.
    Also tracks dialog messages for JV extraction.
    """
    def __init__(self):
        self.messages:  list[str] = []
        self._pages:    set       = set()

    def attach(self, page: Page):
        if id(page) not in self._pages:
            self._pages.add(id(page))
            page.on("dialog", self._on_dialog)

    async def _on_dialog(self, dialog):
        msg = dialog.message or ""
        self.messages.append(msg)
        log.info(f"  [Dialog] {msg[:120]}")
        dismiss_desktop_popups("dialog")
        try:
            await dialog.accept()
        except Exception:
            pass

    def get_jv(self) -> str:
        for msg in reversed(self.messages):
            m = re.search(r'Token\s*ID\s*[:\-]?\s*(\d+)', msg, re.IGNORECASE)
            if m and m.group(1) not in ("0",""):
                return m.group(1)
            m = re.search(r'([A-Z]{2,}/\d{3,}/\d{2}/\d{2,4})', msg)
            if m:
                return m.group(1)
        return ""

    def has_mismatch(self) -> bool:
        return any("debit" in m.lower() and "credit" in m.lower()
                   and "mis" in m.lower() for m in self.messages)

    def has_oracle_error(self) -> bool:
        return any("ora-" in m.lower() for m in self.messages)

    def has_success(self) -> bool:
        return any("data saved successfully" in m.lower() for m in self.messages)

    def clear(self):
        self.messages.clear()


# ══════════════════════════════════════════════════════════════════════════════
# #19 OPTIMISED FRAME HANDLING + #25 AUTO-HEALING SELECTORS
# ══════════════════════════════════════════════════════════════════════════════
FRAME_PATTERNS = {
    "login":      ["shsm_mn_se_loginpage.jsp"],
    "branch":     ["stdgridscreen_SHSM_DS_LOGINSELECTION"],
    "branch_btn": ["bt_se_button_SHSM_DS_LOGINSELECTION"],
    "ko_form":    ["shgn_dh_se_displayselection_KNOCKOFF_PAYABLE_ADVICEMS"],
    "ko_results": ["shgn_ts_se_tblscreen_KNOCKOFF_PAYABLE_ADVDT"],
    "ko_btn":     ["shgn_bt_se_button_KNOCKOFF_PAYABLE_ADVICE_TEMP_GIS.jsp?lfid=1"],
    "adj_tbl":    ["tblscreen_KNOCKOFF_PA_AD_ENTRY",
                   "displayselection_KNOCKOFF_PA_AD",
                   "KNOCKOFF_PA_AD_ENTRY"],
}

# #25 Auto-healing selectors — fallback chains for each field
SELECTORS = {
    "username":     ['input[name="SUS_USERCODE"]',  'input[id="SUS_USERCODE"]'],
    "password":     ['input[name="SUS_PASSWORD"]',  'input[type="password"]'],
    "login_btn":    ['input[name="btnLogin"]',       'input[type="submit"]'],
    "ledger_type":  ['select[name="myForm:PSP_STYPCODE"]'],
    "ledger_acct":  ['input[name="myForm:PSA_SACTACCOUNT"]'],
    "voucher_type": ['select[name="myForm:PVT_VCHTTYPE"]'],
    "currency":     ['select[name="myForm:DC_CURR_CODE"]'],
    "date_from":    ['input[name="myForm:DATEFROM"]'],
    "date_to":      ['input[name="myForm:DATETO"]'],
    "mis_catg":     ['select[name*="MIS"]',          'select[id*="MIS"]',
                     'select[name*="mis"]'],
    "gl_account":   ['input[name*="GLACCODE"]',      'input[id*="GLACCODE"]',
                     'input[name*="glac"]',          'input[name*="GL"]'],
    "profit_ctr":   ['input[name*="PRFCCODE"]',      'input[id*="PRFCCODE"]',
                     'input[name*="profit"]',        'input[name*="PPF"]'],
    "adj_amount":   ['input[name*="TMP_AMOUNT"]',    'input[id*="AMOUNT"]',
                     'input[name*="amount"]'],
}

def get_frame(page: Page, name: str) -> Frame | None:
    """#19 Find frame by name key (uses FRAME_PATTERNS)."""
    patterns = FRAME_PATTERNS.get(name, [name])
    for f in page.frames:
        for p in patterns:
            if p in f.url:
                return f
    return None

async def wait_frame(page: Page, name: str, timeout_s: int | None = None) -> Frame | None:
    """#19 Wait for frame with exponential backoff."""
    t = timeout_s or CONFIG["frame_wait"]
    deadline = time.monotonic() + t
    delay = 0.2
    while time.monotonic() < deadline:
        f = get_frame(page, name)
        if f:
            return f
        await asyncio.sleep(min(delay, 1.0))
        delay = min(delay * 1.5, 1.0)
    return None

async def heal_selector(frame: Frame, field_key: str) -> str | None:
    """#25 Try each selector in chain, return first that matches."""
    for sel in SELECTORS.get(field_key, []):
        try:
            el = frame.locator(sel).first
            if await el.count():
                return sel
        except Exception:
            pass
    return None

# ══════════════════════════════════════════════════════════════════════════════
# #10 UNIVERSAL SAFE CLICK + #14 DYNAMIC WAIT
# ══════════════════════════════════════════════════════════════════════════════
async def safe_click(page_or_frame, selector: str,
                     timeout: int = 8000, js_fallback: bool = True) -> bool:
    try:
        loc = page_or_frame.locator(selector).first
        await loc.wait_for(state="visible", timeout=timeout)
        await loc.scroll_into_view_if_needed()
        await loc.click(timeout=timeout)
        return True
    except Exception as e1:
        if js_fallback:
            try:
                await page_or_frame.evaluate(f"""
                    (function() {{
                        var el = document.querySelector('{selector}');
                        if (el) {{ el.scrollIntoView({{block:'center'}});
                                   el.click(); return true; }}
                        return false;
                    }})()
                """)
                log.debug(f"  safe_click JS fallback: {selector}")
                return True
            except Exception as e2:
                log.debug(f"  safe_click failed: {selector} — {e2}")
    return False

async def wait_network_idle(page: Page, timeout: int = 10000):
    try:
        await page.wait_for_load_state("networkidle", timeout=timeout)
    except Exception:
        pass

async def dynamic_wait(page: Page, condition_js: str,
                        timeout_s: float = 15.0, poll_s: float = 0.3) -> bool:
    deadline = time.monotonic() + timeout_s
    while time.monotonic() < deadline:
        try:
            result = await page.evaluate(condition_js)
            if result:
                return True
        except Exception:
            pass
        await asyncio.sleep(poll_s)
    return False

async def wait_spinner_gone(page: Page, timeout_s: float = 15.0):
    spinner_js = """
        (function() {
            var spinners = document.querySelectorAll(
                '.loading, .spinner, .overlay, [class*="load"], [id*="load"],'+
                '[class*="wait"], [id*="wait"], [class*="spin"]'
            );
            for (var s of spinners) {
                var style = window.getComputedStyle(s);
                if (style.display !== 'none' && style.visibility !== 'hidden' &&
                    style.opacity !== '0') {
                    return false;   // spinner still visible
                }
            }
            return true;
        })()
    """
    await dynamic_wait(page, spinner_js, timeout_s=timeout_s)


# ══════════════════════════════════════════════════════════════════════════════
# #18 UNIVERSAL RETRY WRAPPER
# ══════════════════════════════════════════════════════════════════════════════
async def with_retry(coro_fn, label: str = "",
                     retries: int = 3, delay: float = 1.0,
                     reraise_types: tuple = (NoResultsError, SessionExpiredError)):
    last_exc = None
    for attempt in range(1, retries + 1):
        try:
            return await coro_fn()
        except reraise_types as e:
            raise
        except Exception as e:
            last_exc = e
            if attempt < retries:
                wait = delay * (2 ** (attempt - 1))
                log.warning(f"  [{label}] attempt {attempt}/{retries} failed: "
                            f"{str(e)[:80]} — retrying in {wait:.1f}s")
                await asyncio.sleep(wait)
            else:
                log.error(f"  [{label}] all {retries} attempts failed: {str(e)[:120]}")
    raise last_exc


# ══════════════════════════════════════════════════════════════════════════════
# #12 SCREENSHOT ON EVERY MAJOR STEP
# ══════════════════════════════════════════════════════════════════════════════
async def screenshot(page: Page, label: str, always: bool = False):
    if not always and not CONFIG["screenshot_every_step"]:
        return
    ts = datetime.now().strftime("%H%M%S")
    p  = Path(CONFIG["shots_dir"]) / f"{label}_{ts}.png"
    try:
        await page.screenshot(path=str(p), full_page=False)
        log.debug(f"  📸 {p.name}")
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
# #33 ERP ERROR PATTERN DETECTION
# ══════════════════════════════════════════════════════════════════════════════
ERP_ERROR_PATTERNS = [
    (r'ORA-(\d+)',                    "Oracle DB error"),
    (r'session\s+expired',            "Session expired"),
    (r'no\s+data\s+for\s+knockoff',   "No data for knockoff"),
    (r'debit.*credit.*mis',           "Debit/Credit mismatch"),
    (r'system\s+is\s+unable',         "System error"),
    (r'access\s+denied',              "Access denied"),
    (r'404',                          "Page not found"),
    (r'connection\s+refused',         "Connection refused"),
]

async def detect_erp_errors(page: Page) -> list[str]:
    errors = []
    try:
        text = await page.inner_text("body")
        for pattern, label in ERP_ERROR_PATTERNS:
            if re.search(pattern, text, re.IGNORECASE):
                errors.append(label)
                log.warning(f"  [ERP Error] {label}")
    except Exception:
        pass
    return errors


# ══════════════════════════════════════════════════════════════════════════════
# #11 INTELLIGENT SESSION RECOVERY / #32 AUTOMATIC BROWSER RECOVERY
# ══════════════════════════════════════════════════════════════════════════════
async def is_logged_in(page: Page) -> bool:
    try:
        url = page.url.lower()
        if "login" in url and "session" not in url:
            return False
        for f in page.frames:
            if "loginpage" in f.url.lower():
                el = await f.query_selector('input[name="SUS_USERCODE"]')
                if el:
                    return False
        return True
    except Exception:
        return False

async def recover_session(page: Page, watcher: PopupWatcher,
                          bcode: str = "", bname: str = ""):
    log.warning("  Session expired — recovering...")
    await do_login(page, watcher)
    if bcode:
        await select_branch(page, bcode, bname)
    log.info("  Session recovered ✅")


POPUP_TITLES = ["10.10.40.42","Centegy","iGTS","Knock","Voucher",
                "Confirmation","Alert","Warning","Error","Message","says","7003"]

def _popup_monitor_loop(stop_event):
    if not (PYWINAUTO_OK or PYAUTOGUI_OK):
        return
    handled = set()
    while not stop_event.is_set():
        try:
            if PYWINAUTO_OK:
                desk = WinDesktop(backend="uia")
                for win in desk.windows():
                    try:
                        title = win.window_text() or ""
                        hwnd = win.handle
                        if hwnd in handled: continue
                        if any(k.lower() in title.lower() for k in POPUP_TITLES):
                            for btn_txt in ["OK","YES","Continue","&OK","&Yes"]:
                                try:
                                    btn = win.child_window(title=btn_txt, control_type="Button")
                                    if btn.exists(timeout=0.3):
                                        btn.click_input()
                                        handled.add(hwnd)
                                        log.info(f"  [PopupMonitor] Clicked '{btn_txt}' on: {title[:60]}")
                                        break
                                except: pass
                    except: pass
        except: pass
        time.sleep(0.4)

def start_popup_monitor():
    stop_event = threading.Event()
    threading.Thread(target=_popup_monitor_loop, args=(stop_event,), daemon=True).start()
    return stop_event

def stop_popup_monitor(stop_event):
    stop_event.set()

async def pyautogui_press_enter(wait=1.5):
    await asyncio.sleep(wait)
    if PYAUTOGUI_OK:
        pyautogui.press("enter")
        await asyncio.sleep(0.2)
        pyautogui.hotkey("tab")
        pyautogui.press("enter")

def prevent_screen_sleep():
    try:
        import ctypes
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000002 | 0x00000001)
    except: pass

                
# ══════════════════════════════════════════════════════════════════════════════
# STEP 2: LOGIN
# ══════════════════════════════════════════════════════════════════════════════
# ══════════════════════════════════════════════════════════════════════════════
# STEP 2: LOGIN
# ══════════════════════════════════════════════════════════════════════════════
async def do_login(page: Page, watcher: PopupWatcher):
    """Login using Playwright locators (#3/#9)."""
    log.info("── LOGIN ──────────────────────────────────────────────────")
    await page.goto(CONFIG["login_url"], wait_until="domcontentloaded",
                    timeout=CONFIG["nav_timeout"])
    await wait_network_idle(page)

    # Find login frame
    lf = await wait_frame(page, "login", timeout_s=20)
    if not lf:
        log.info("  No login form — session may be active")
        return

    # #3 Use Playwright locators
    usr = lf.locator('input[name="SUS_USERCODE"]').first
    await usr.wait_for(state="visible", timeout=10000)
    await usr.fill(CONFIG["username"])
    await asyncio.sleep(0.3)

    pwd = lf.locator('input[name="SUS_PASSWORD"]').first
    await pwd.click()
    await page.keyboard.type(CONFIG["password"], delay=60)
    await asyncio.sleep(0.3)

    await safe_click(lf, 'input[name="btnLogin"]')
    await wait_network_idle(page, timeout=20000)
    await asyncio.sleep(1.5)
    await screenshot(page, "01_login")
    log.info("  Login submitted ✅")


# ══════════════════════════════════════════════════════════════════════════════
# STEP 3: BRANCH SELECTION
# ════
async def select_branch(page: Page, bcode: str, bname: str):
    if not bcode:
        return
    log.info(f"  Branch: {bname} ({bcode})")

    bf = await wait_frame(page, "branch", timeout_s=15)
    if not bf:
        log.warning("  Branch frame not found — URL fallback")
        url = (f"{CONFIG['base_url']}/shsm/shsm_uv_usersessionvalues.jsp"
               f"?loccode={bcode}&locadesc={bcode}")
        await page.goto(url, wait_until="domcontentloaded",
                        timeout=CONFIG["nav_timeout"])
        return

    sel_loc = bf.locator("select").first
    await sel_loc.wait_for(state="visible", timeout=8000)
    opts = await sel_loc.evaluate(
        "el => Array.from(el.options).map(o => ({v:o.value, t:o.text.trim()}))"
    )
    log.info(f"  {len(opts)} branch options")

    best = None
    for opt in opts:
        if bcode in opt["v"] or bcode in opt["t"]:
            best = opt["v"]
            log.info(f"  Matched: {opt['t']} ✅")
            break
    if not best:
        digits = re.sub(r'\D', '', bcode)
        for opt in opts:
            if digits and digits in re.sub(r'\D', '', opt["v"]):
                best = opt["v"]
                break
    if not best and opts:
        best = opts[0]["v"]
        log.warning(f"  No match — using first: {opts[0]['t']}")

    if best:
        await sel_loc.select_option(value=best)

    bbf = get_frame(page, "branch_btn")
    if bbf:
        for sel in ['input[type="image"]','input[type="submit"]','input[type="button"]']:
            loc = bbf.locator(sel).first
            if await loc.count():
                await loc.click()
                break

    await wait_network_idle(page, timeout=15000)
    await asyncio.sleep(1.5)
    await screenshot(page, "02_branch")
    log.info("  Branch selected ✅")

# ══════════════════════════════════════════════════════════════════════════════
# STEP 4: NAVIGATE TO KNOCKOFF FORM
# ══════════════════════════════════════════════════════════════════════════════
async def navigate_to_knockoff(page: Page):
    log.info("[Step 4] Navigate to Knockoff...")
    await page.goto(CONFIG["knockoff_url"], wait_until="domcontentloaded",
                    timeout=CONFIG["nav_timeout"])
    f = await wait_frame(page, "ko_form")
    if not f:
        raise FrameNotFoundError("Knockoff form frame not found")
    await screenshot(page, "03_knockoff_form")
    log.info("  Form ready ✅")
    return f


# ══════════════════════════════════════════════════════════════════════════════
# STEP 5: FILL KNOCKOFF FORM
# ══════════════════════════════════════════════════════════════════════════════
async def fill_knockoff_form(page: Page, rec: dict):
    log.info(f"[Step 5] Fill form | {rec['code']} | {rec['date']}")
    f = get_frame(page, "ko_form")
    if not f:
        raise FrameNotFoundError("Form frame missing")

    with Timer("fill_form"):
        lt_sel = await heal_selector(f, "ledger_type") or SELECTORS["ledger_type"][0]
        await f.locator(lt_sel).select_option(value=CONFIG["ledger_type"])
        log.info(f"  Ledger Type = {CONFIG['ledger_type']} ✅")
        await asyncio.sleep(0.3)

        acct_sel = await heal_selector(f, "ledger_acct") or SELECTORS["ledger_acct"][0]
        acct_loc = f.locator(acct_sel).first
        await acct_loc.wait_for(state="visible", timeout=8000)
        await acct_loc.click()
        await page.keyboard.press("Control+a")
        await page.keyboard.press("Delete")
        await page.keyboard.type(rec["code"], delay=60)
        await asyncio.sleep(0.4)
        await page.keyboard.press("Tab")
        log.info(f"  Ledger Account = {rec['code']} (Tab pressed)")

        await dynamic_wait(
            page,
            """(function(){
                var inputs = document.querySelectorAll('input[type="text"]');
                for (var el of inputs){
                    if((el.name||'').toUpperCase().includes('NARR') &&
                       el.value && el.value.length > 2) return true;
                }
                return false;
            })()""",
            timeout_s=10
        )
        log.info("  Account lookup complete ✅")

        vt_sel = await heal_selector(f, "voucher_type") or SELECTORS["voucher_type"][0]
        await f.locator(vt_sel).select_option(value=CONFIG["voucher_type"])
        log.info(f"  Voucher = JV ✅")
        await asyncio.sleep(0.2)

        cy_sel = await heal_selector(f, "currency") or SELECTORS["currency"][0]
        await f.locator(cy_sel).select_option(value=CONFIG["currency"])
        log.info(f"Currency = LKR ✅")
        await asyncio.sleep(0.2)

        if rec["date"]:
            date_js = f"""(function(){{
                ['input[name="myForm:DATEFROM"]','input[name="myForm:DATETO"]']
                .forEach(function(s){{
                    var el=document.querySelector(s);
                    if(el){{
                        el.value='{rec["date"]}';
                        ['change','blur'].forEach(function(ev){{
                            el.dispatchEvent(new Event(ev,{{bubbles:true}}));
                        }});
                    }}
                }});
            }})()"""
            await f.evaluate(date_js)
            log.info(f"  Dates = {rec['date']} ✅")

    await screenshot(page, "04_form_filled")


# ══════════════════════════════════════════════════════════════════════════════
# STEP 6: CLICK GO
# ══════════════════════════════════════════════════════════════════════════════
async def click_go(page: Page, rec: dict):
    log.info("[Step 6] Triggering GO...")
    today = datetime.now().strftime("%d/%m/%Y")
    params = {
        "pid":"2","fromform":"y",
        "r_PSP_STYPCODE":CONFIG["ledger_type"],
        "r_PSA_SACTACCOUNT":rec["code"],
        "r_LKH_TOKENID":"","r_PSP_STYPCODE_REF":"",
        "r_PSA_SACTACCOUNT_REF":"","r_DMY_DOC_REF":"",
        "r_ALT_NARRATION":"percent",
        "r_DATEFROM":rec["date"]or"","r_DATETO":rec["date"]or"",
        "r_CLEARDATE":"N","r_AGL_INDIVIDUAL_CLIENT":"",
        "r_AGL_LEADER_UNDWTREFNO":"","r_DMYDATE":today,
        "r_PBN_CODE":"","r_PPS_CLIENT_CODE":"",
        "r_ADVICETYPE":"","r_METHDMY":"I","r_TYPEDMY":"SKO",
        "r_PVT_VCHTTYPE":CONFIG["voucher_type"],
        "r_NETGROSDMY":"N","r_PTR_TRANCODE":"","r_PTR_TRANDESC":"",
        "r_NARDMY":"","r_MULTIPAYMENT":"N","r_ALT_NARRATION1":"",
        "r_PCH_CHRGCODE":"","r_PCH_CHRGDESC":"","r_PPF_PRFCCODE1":"",
        "r_PET_EXRTCODE1":"","r_ADVAMOUNT":"","r_DMYDRAWN":"",
        "r_PIT_INSTCODE1":"","r_LPD_RDTLINSTRNO1":"","r_LPD_RDTLINSTRDATE1":"",
        "r_TOTALKOAMT":"0.00","r_SHOWRECORDS":"A","r_INTERBRCODE":"",
        "r_AUTTAXONEPERCENT":"1","r_INTERBRTRAN":"0",
        "r_PERCENTAMT":"100.0","r_LSL_SLDRNARRATION":"percent",
        "r_DC_CURR_CODE":CONFIG["currency"],"r_DC_AMOUNT":"",
        "r_SUBNATURE":"O","r_DC_BAL_AMOUNT":"","r_USED_DC_AMOUNT":"N",
        "r_PCA_FUNDTYPE":"P",
    }
    url = (f"{CONFIG['base_url']}/gnled/"
           f"shgn_ts_se_tblscreen_KNOCKOFF_PAYABLE_ADVDT_TEMP_GIS.jsp?"
           + urlencode(params, quote_via=quote))

    await page.evaluate(f"""
        (function(){{
            for(var i=0;i<window.frames.length;i++){{
                try{{
                    var u=window.frames[i].location.href;
                    if(u&&u.indexOf('tblscreen_KNOCKOFF_PAYABLE_ADVDT')!==-1){{
                        window.frames[i].location.href='{url}';return;
                    }}
                }}catch(e){{}}
            }}
        }})()
    """)
    dismiss_desktop_popups("GO")
    await wait_network_idle(page, timeout=20000)
    await dynamic_wait(
        page,
        "document.querySelectorAll('tr').length > 1",
        timeout_s=15
    )
    await screenshot(page, "05_go_results")
    log.info("  GO triggered ✅")


# ══════════════════════════════════════════════════════════════════════════════
# STEP 7: TICK FIRST ROW CHECKBOX
# ══════════════════════════════════════════════════════════════════════════════
async def select_voucher_row(page: Page, rec: dict) -> bool:
    log.info("[Step 7] Selecting first voucher row...")

    await wait_spinner_gone(page, timeout_s=10)

    rf = await wait_frame(page, "ko_results")
    if not rf:
        log.warning("  Results frame not found")
        return False

    rows_ready = await dynamic_wait(
        rf,
        "document.querySelectorAll('tr').length > 1",
        timeout_s=15
    )
    if not rows_ready:
        log.warning("  No data rows appeared")
        return False

    row_count = await rf.evaluate("document.querySelectorAll('tr').length - 1")
    log.info(f"  {row_count} result row(s) found")

    ticked = await rf.evaluate("""
        (async function() {
            function trigger(el, ev) {
                el.dispatchEvent(new Event(ev, {bubbles: true, cancelable: true}));
            }
            let rows = document.querySelectorAll('tr');
            for (let i = 1; i < rows.length; i++) {
                let cb = rows[i].querySelector('input[type="checkbox"]');
                if (cb) {
                    cb.scrollIntoView({behavior: 'instant', block: 'center'});
                    cb.disabled = false;
                    cb.readOnly = false;
                    cb.checked = true;
                    trigger(cb, 'focus');
                    trigger(cb, 'input');
                    trigger(cb, 'change');
                    trigger(cb, 'click');
                    try { cb.click(); } catch(e) {}
                    if (cb.checked === true) {
                        return {success: true, row: i};
                    }
                }
            }
            return {success: false};
        })();
    """)

    if isinstance(ticked, dict) and ticked.get("success"):
        log.info(f"  Checkbox ticked (row {ticked['row']}) ✅")
        await asyncio.sleep(0.4)
        return True

    log.warning("  JS tick failed — trying native mouse click")
    try:
        cb_loc = rf.locator("tr:nth-child(2) input[type='checkbox']").first
        if await cb_loc.count():
            await cb_loc.scroll_into_view_if_needed()
            box = await cb_loc.bounding_box()
            if box:
                await page.mouse.click(
                    box["x"] + box["width"] / 2,
                    box["y"] + box["height"] / 2
                )
                checked = await cb_loc.is_checked()
                if checked:
                    log.info("  Checkbox ticked via native mouse ✅")
                    return True
    except Exception as e:
        log.warning(f"  Native mouse click: {e}")

    log.warning("  Could not tick checkbox — continuing")
    await screenshot(page, "07_checkbox_fail", always=True)
    return True   


# ══════════════════════════════════════════════════════════════════════════════
# STEP 8a: TEMP SAVE
# ══════════════════════════════════════════════════════════════════════════════
async def click_temp_save(page: Page, watcher: PopupWatcher) -> bool:
    log.info("[Step 8a] Temp Save...")
    watcher.clear()
    dismiss_desktop_popups("pre-TempSave")

    bf = get_frame(page, "ko_btn")
    if not bf:
        raise FrameNotFoundError("Button frame not found for Temp Save")

    loc = bf.locator('input[name="menuButton"]')
    count = await loc.count()
    for i in range(count):
        btn = loc.nth(i)
        val = (await btn.get_attribute("value") or "").strip()
        if "temp save" in val.lower():
            await btn.click()
            log.info(f"  Clicked: '{val}' ✅")
            break

    await wait_network_idle(page, timeout=20000)
    await wait_spinner_gone(page)
    dismiss_desktop_popups("post-TempSave")
    await screenshot(page, "08_temp_save")
    log.info("  Temp Save done ✅")
    return True


# ══════════════════════════════════════════════════════════════════════════════
# STEPS 8b-9: ADJUSTMENTS POPUP
# ══════════════════════════════════════════════════════════════════════════════
async def do_adjustments(page: Page, rec: dict):
    log.info("[Step 8b] Adjustments...")
    context = page.context

    popup = None
    for pg in context.pages:
        if "KNOCKOFF_PA_AD_ENTRY" in pg.url:
            popup = pg
            log.info("  Popup already open ✅")
            break

    popup_event  = asyncio.Event()
    popup_caught = []
    def on_page(pg):
        popup_caught.append(pg)
        popup_event.set()

    if not popup:
        context.on("page", on_page)

    bf = get_frame(page, "ko_btn")
    if bf:
        loc = bf.locator('input[name="menuButton"]')
        for i in range(await loc.count()):
            btn = loc.nth(i)
            val = (await btn.get_attribute("value") or "").strip()
            if "adjustment" in val.lower():
                await btn.click()
                log.info(f"  Clicked: '{val}' ✅")
                dismiss_desktop_popups("Adjustments")
                break

    if not popup:
        try:
            await asyncio.wait_for(popup_event.wait(), timeout=25)
            popup = popup_caught[0] if popup_caught else None
        except asyncio.TimeoutError:
            pass
        finally:
            context.remove_listener("page", on_page)

    if not popup:
        log.warning("  Popup not detected — navigating directly")
        popup = await context.new_page()
        try:
            await popup.goto(CONFIG["adj_url"], wait_until="domcontentloaded",
                             timeout=20_000)
        except Exception as e:
            log.warning(f"  Direct nav: {e}")

    if not popup:
        log.warning("  No adjustment popup — skipping")
        return

    await popup.wait_for_load_state("domcontentloaded", timeout=15_000)
    await wait_spinner_gone(popup, timeout_s=8)
    await screenshot(popup, "09_adj_popup")

    adj_frame = None
    for pat in FRAME_PATTERNS["adj_tbl"]:
        for f in popup.frames:
            if pat in f.url:
                adj_frame = f
                log.info(f"  Adj frame: {f.url[-50:]}")
                break
        if adj_frame:
            break
    if not adj_frame:
        adj_frame = popup.main_frame

    try:
        fields = await adj_frame.evaluate("""
            () => Array.from(document.querySelectorAll('input,select'))
                  .filter(e=>e.offsetParent!==null)
                  .map(e=>({tag:e.tagName,name:e.name||'',id:e.id||'',
                             type:e.type||'',value:(e.value||'').substring(0,30)}))
        """)
        log.info(f"  Visible fields ({len(fields)}):")
        for fld in fields:
            log.info(f"    {fld['tag']} name='{fld['name']}' id='{fld['id']}' "
                     f"type='{fld['type']}' val='{fld['value']}'")
    except Exception:
        pass

    mis_sel = await heal_selector(adj_frame, "mis_catg")
    if mis_sel:
        try:
            await adj_frame.locator(mis_sel).select_option(value=CONFIG["mis_catg"])
            log.info(f"  MIS = {CONFIG['mis_catg']} ✅")
            await asyncio.sleep(0.3)
        except Exception as e:
            log.warning(f"  MIS: {e}")

    gl_sel = await heal_selector(adj_frame, "gl_account")
    if gl_sel:
        try:
            gl_loc = adj_frame.locator(gl_sel).first
            await gl_loc.fill(CONFIG["gl_account"])
            await popup.keyboard.press("Tab")
            log.info(f"  GL = {CONFIG['gl_account']} ✅")
            await asyncio.sleep(0.5)
        except Exception as e:
            log.warning(f"  GL: {e}")

    if rec.get("profit"):
        pc_sel = await heal_selector(adj_frame, "profit_ctr")
        if pc_sel:
            try:
                await adj_frame.locator(pc_sel).first.fill(rec["profit"])
                log.info(f"  Profit Center = {rec['profit']} ✅")
                await asyncio.sleep(0.3)
            except Exception as e:
                log.warning(f"  Profit Center: {e}")

    if rec.get("amount"):
        amt_sel = await heal_selector(adj_frame, "adj_amount")
        if amt_sel:
            try:
                await adj_frame.locator(amt_sel).first.fill(rec["amount"])
                log.info(f"  Amount = {rec['amount']} ✅")
                await asyncio.sleep(0.3)
            except Exception as e:
                log.warning(f"  Amount: {e}")

    saved = False
    for f in popup.frames:
        try:
            result = await f.evaluate("""
                (function(){
                    var menu=document.querySelectorAll('input[name="menuButton"]');
                    for(var b of menu){
                        var v=(b.value||'').toLowerCase().trim();
                        if(v.includes('save')&&!v.includes('close')){
                            b.click();return 'menuButton:'+b.value;
                        }
                    }
                    var btns=document.querySelectorAll(
                        'input[type="button"],input[type="submit"],input[type="image"]');
                    for(var b of btns){
                        var v=(b.value||b.title||'').toLowerCase().trim();
                        if(v.includes('save')&&!v.includes('close')){
                            b.click();return 'button:'+b.value;
                        }
                    }
                    return null;
                })()
            """)
            if result:
                saved = True
                log.info(f"  Saved via [{result}] ✅")
                dismiss_desktop_popups("AdjSave")
                await wait_network_idle(popup, timeout=10000)
                break
        except Exception:
            pass
    if not saved:
        log.warning("  Save button not found")

    for f in popup.frames:
        try:
            result = await f.evaluate("""
                (function(){
                    var btns=document.querySelectorAll('input[name="menuButton"]');
                    for(var b of btns){
                        if((b.value||'').toLowerCase().includes('close')){
                            b.click();return b.value;
                        }
                    }
                    return null;
                })()
            """)
            if result:
                log.info(f"  Closed [{result}] ✅")
                break
        except Exception:
            pass

    try:
        await popup.close()
    except Exception:
        pass

    await screenshot(page, "09b_adj_done")
    log.info("  Adjustments complete ✅")


# ══════════════════════════════════════════════════════════════════════════════
# STEPS 10-11: KNOCK OFF DIRECT + PDF + JV
# ══════════════════════════════════════════════════════════════════════════════
async def knock_off_direct_and_get_jv(page: Page, watcher: PopupWatcher) -> tuple[bool, str]:
    log.info("[Step 10] Knock Off Direct...")
    dismiss_desktop_popups("pre-KO")
    context   = page.context
    watcher.clear()
    jv_number = ""

    pdf_event  = asyncio.Event()
    pdf_caught = []
    def on_page(pg):
        pdf_caught.append(pg)
        pdf_event.set()
    context.on("page", on_page)

    bf = get_frame(page, "ko_btn")
    if not bf:
        context.remove_listener("page", on_page)
        raise FrameNotFoundError("Button frame not found for KO Direct")

    loc = bf.locator('input[name="menuButton"]')
    for i in range(await loc.count()):
        btn = loc.nth(i)
        val = (await btn.get_attribute("value") or "").strip()
        if "knock off direct" in val.lower():
            await btn.click()
            log.info(f"  Clicked: '{val}' ✅")
            break

    await wait_network_idle(page, timeout=25000)
    await asyncio.sleep(3)
    dismiss_desktop_popups("post-KO")

    if watcher.has_oracle_error():
        context.remove_listener("page", on_page)
        raise OracleError("Oracle error after KO Direct")
    if watcher.has_mismatch():
        context.remove_listener("page", on_page)
        raise MismatchError("Debit/Credit mismatch")

    jv_number = watcher.get_jv()
    if jv_number:
        log.info(f"  JV from dialog: {jv_number} ✅")

    log.info("[Step 11] Waiting for PDF...")
    pdf_page = None
    try:
        await asyncio.wait_for(pdf_event.wait(), timeout=20)
        PDF_KW = ["crystal","report","voucher","print","pdf","jasper","receipt"]
        for pg in pdf_caught:
            if any(k in pg.url.lower() for k in PDF_KW):
                pdf_page = pg
                break
        if not pdf_page and pdf_caught:
            pdf_page = pdf_caught[-1]
    except asyncio.TimeoutError:
        PDF_KW = ["crystal","report","voucher","print","pdf","jasper","receipt"]
        for pg in context.pages:
            if pg != page and any(k in pg.url.lower() for k in PDF_KW):
                pdf_page = pg
                break
        if not pdf_page:
            others = [p for p in context.pages if p != page]
            if others:
                pdf_page = others[-1]
    finally:
        context.remove_listener("page", on_page)

    if pdf_page:
        log.info(f"  PDF: {pdf_page.url[-60:]}")
        try:
            await pdf_page.wait_for_load_state("domcontentloaded", timeout=15_000)
            await asyncio.sleep(2)
            text = await pdf_page.inner_text("body")
            log.info(f"  PDF text[:200]: {text[:200]}")

            m = re.search(
                r'Voucher\s+No\s*[:\-]?\s*([A-Z]+/[0-9]+/[0-9]+/[0-9]+)',
                text, re.IGNORECASE
            )
            if m:
                jv_number = m.group(1).strip()
                log.info(f"  JV from PDF: {jv_number} ✅")
            elif not jv_number:
                m2 = re.search(r'([A-Z]{2,}/[0-9]{4,}/[0-9]+/[0-9]+)', text)
                if m2:
                    jv_number = m2.group(1).strip()
                    log.info(f"  JV (pattern2): {jv_number} ✅")

            if not jv_number and OCR_AVAILABLE:
                log.info("  Trying OCR fallback...")
                try:
                    screenshot_bytes = await pdf_page.screenshot(full_page=True)
                    img   = Image.open(io.BytesIO(screenshot_bytes))
                    ocr_text = pytesseract.image_to_string(img)
                    log.info(f"  OCR text[:200]: {ocr_text[:200]}")
                    m3 = re.search(r'([A-Z]{2,}/[0-9]{4,}/[0-9]+/[0-9]+)', ocr_text)
                    if m3:
                        jv_number = m3.group(1).strip()
                        log.info(f"  JV from OCR: {jv_number} ✅")
                except Exception as ocr_e:
                    log.warning(f"  OCR failed: {ocr_e}")

        except Exception as e:
            log.warning(f"  PDF read: {e}")
        try:
            await pdf_page.close()
        except Exception:
            pass
    else:
        log.warning("  No PDF page found")

    await screenshot(page, "10_ko_done")
    return True, jv_number


# ══════════════════════════════════════════════════════════════════════════════
# PROCESS ONE ROW
# ══════════════════════════════════════════════════════════════════════════════
async def process_row(page: Page, rec: dict, row_num: int, total: int,
                      df: pd.DataFrame, watcher: PopupWatcher,
                      audit: AuditTrail, cur_branch: list) -> str:
    log.info(f"\n{'═'*64}")
    log.info(f"  ROW {row_num}/{total} | {rec['code']} | "
             f"{rec['bname']} ({rec['bcode']}) | {rec['date']}")
    log.info(f"{'═'*64}")
    t0  = time.perf_counter()
    jv  = ""
    err = ""

    for attempt in range(1, CONFIG["retry_count"] + 1):
        try:
            if attempt > 1:
                log.info(f"  ── Retry {attempt}/{CONFIG['retry_count']} ──")
                await asyncio.sleep(1.5)

            if not await is_logged_in(page):
                await recover_session(page, watcher, rec["bcode"], rec["bname"])
                cur_branch[0] = rec["bcode"]

            if rec["bcode"] and rec["bcode"] != cur_branch[0]:
                log.info(f"  Branch change: {cur_branch[0]} → {rec['bcode']}")
                await do_login(page, watcher)
                await select_branch(page, rec["bcode"], rec["bname"])
                cur_branch[0] = rec["bcode"]

            await navigate_to_knockoff(page)
            await fill_knockoff_form(page, rec)
            await click_go(page, rec)

            ok = await select_voucher_row(page, rec)
            if not ok:
                raise NoResultsError("No results after GO")

            await click_temp_save(page, watcher)
            await pyautogui_press_enter(wait=1.0)
            await do_adjustments(page, rec)
            ok2, jv = await knock_off_direct_and_get_jv(page, watcher)
            await pyautogui_press_enter(wait=2.0)

            if not ok2:
                raise MismatchError("KO Direct failed")

            safe_write(df, rec["df_idx"], "JV Number",     jv)
            safe_write(df, rec["df_idx"], "Status",        "COMPLETED")
            safe_write(df, rec["df_idx"], "Error Message", "")
            log.info(f"  ✅ COMPLETED — JV: {jv}")

            audit.record(rec["row_idx"], rec["code"], "COMPLETED",
                         jv, "", time.perf_counter() - t0)
            return "COMPLETED"

        except NoResultsError as e:
            err = str(e)
            log.warning(f"  No results — skipping row")
            safe_write(df, rec["df_idx"], "Status",        "NO_DATA")
            safe_write(df, rec["df_idx"], "Error Message", err)
            audit.record(rec["row_idx"], rec["code"], "NO_DATA",
                         "", err, time.perf_counter() - t0)
            return "NO_DATA"

        except SessionExpiredError:
            await recover_session(page, watcher, rec["bcode"], rec["bname"])
            cur_branch[0] = rec["bcode"]
            continue

        except (PlaywrightTimeout, PlaywrightError, BotError, Exception) as e:
            err = str(e)[:150]
            log.error(f"  ✗ attempt {attempt}: {err}")
            await screenshot(page, f"err_row{rec['row_idx']}_att{attempt}", always=True)
            if attempt == CONFIG["retry_count"]:
                safe_write(df, rec["df_idx"], "Status",        "FAILED")
                safe_write(df, rec["df_idx"], "Error Message", err)
                audit.record(rec["row_idx"], rec["code"], "FAILED",
                             "", err, time.perf_counter() - t0)
                return "FAILED"
        await asyncio.sleep(1)

    return "FAILED"


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
prevent_screen_sleep()
popup_stop = start_popup_monitor()

async def main():
    cfg_errors = validate_config()
    if cfg_errors:
        for e in cfg_errors:
            print(f"  CONFIG ERROR: {e}")
        sys.exit(1)

    path     = find_excel()
    df       = load_excel(path)
    all_rows = build_rows(df)

    start = CONFIG["start_row"]
    state = load_state()
    if state and Path(CONFIG["state_file"]).exists():
        ans = input("\nCrash recovery found. Resume? (y/n): ").strip().lower()
        if ans == "y":
            start = state.get("last_row", 0)
            log.info(f"Resuming from row {start + 1}")

    end  = start + CONFIG["max_rows"] if CONFIG["max_rows"] else len(all_rows)
    rows = all_rows[start:end]

    audit = AuditTrail(CONFIG["audit_file"])
    dash  = Dashboard(len(rows))

    print(f"\n{'═'*60}")
    print(f"  File      : {Path(path).name}")
    print(f"  Rows      : {len(all_rows):,} total → {len(rows):,} to process")
    print(f"  From row  : #{start + 1}")
    print(f"  OCR       : {'✅' if OCR_AVAILABLE else '❌'}")
    print(f"  Desktop   : {'✅' if DESKTOP_AUTO else '❌'}")
    print(f"{'═'*60}\n")

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=CONFIG["headless"],
            args=["--start-maximized","--disable-infobars",
                  "--disable-dev-shm-usage","--no-sandbox"]
        )
        ctx  = await browser.new_context(no_viewport=True)
        page = await ctx.new_page()
        page.set_default_timeout(CONFIG["page_timeout"])

        watcher = PopupWatcher()
        watcher.attach(page)

        try:
            await do_login(page, watcher)
            first = rows[0] if rows else None
            if first:
                await select_branch(page, first["bcode"], first["bname"])
            cur_branch = [first["bcode"] if first else ""]

            for i, rec in enumerate(rows, 1):
                save_state(start + i - 1, {"account": rec["code"]})

                status = await process_row(
                    page, rec, i, len(rows), df,
                    watcher, audit, cur_branch
                )
                dash.update(status)
                dash.print()

                if i % 10 == 0:
                    save_excel_bg(df, path)

                await asyncio.sleep(0.5)

            print()  

        except Exception as e:
            print()
            log.error(f"BOT CRASHED: {e}")
            log.error(traceback.format_exc())
            await screenshot(page, "crash", always=True)
        finally:
            stop_popup_monitor(popup_stop)
            await browser.close()
        
    out = save_excel_sync(df, path)
    clear_state()

    elapsed = str(datetime.now() - dash.start_ts).split(".")[0]
    print(f"\n{'═'*60}")
    print(f"  ✅ Completed : {dash.done:,}")
    print(f"  ❌ Failed    : {dash.failed:,}")
    print(f"  ⚠️  No Data   : {dash.no_data:,}")
    print(f"  ⏱  Time      : {elapsed}")
    print(f"  📄 Output    : {Path(out).name}")
    print(f"  📋 Log       : {CONFIG['log_file']}")
    print(f"  🔍 Audit     : {CONFIG['audit_file']}")
    print(f"{'═'*60}")
    input("\nPress Enter to close...")


if __name__ == "__main__":
    bat = Path("SETUP_ENTERPRISE.bat")
    if not bat.exists():
        bat.write_text(
            "@echo off\n"
            "echo Installing enterprise bot packages...\n"
            "pip install playwright pyxlsb pandas openpyxl "
            "pyautogui pygetwindow pywinauto pytesseract Pillow aiofiles\n"
            "playwright install chromium\n"
            "echo.\necho Done. Run the bot with: python centegy_knockoff_bot_enterprise.py\n"
            "pause\n"
        )
    asyncio.run(main())
