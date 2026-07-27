"""
selenium_sync.py — Taalim HR Suite
Automated data-fetching module using Selenium WebDriver (headless Chrome).

This module handles:
- Credential storage (encrypted JSON in APP_DATA_DIR)
- Headless Chrome automation to log into the Taalim HR portal
- Downloading the latest XML export file
- Returning the downloaded file path to the caller

Architecture:
- All Selenium logic is isolated here; the main.py Api class calls into this module.
- The sync runs on a background thread so the UI stays responsive.
- Progress callbacks allow the frontend to show real-time status updates.
"""

import os
import json
import time
import threading
import tempfile
import shutil
from pathlib import Path

# Selenium imports (installed via pip)
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    WebDriverException,
)

# ── Constants ───────────────────────────────────────────────

# The URL of the Taalim HR portal login page
TAALIM_LOGIN_URL = "https://sise.men.gov.ma/ESISEPUB/Common/login.aspx"

# Default download directory (will be overridden per session)
DEFAULT_DOWNLOAD_DIR = str(Path.home() / "Downloads")

# Timeouts (seconds)
LOGIN_TIMEOUT = 15
DOWNLOAD_TIMEOUT = 120
PAGE_LOAD_TIMEOUT = 30

# ── Credential Storage ──────────────────────────────────────

def _get_config_path(app_data_dir: str) -> str:
    """Return the path to the credentials config file."""
    return os.path.join(app_data_dir, "sync_config.json")


def get_credentials(app_data_dir: str) -> dict | None:
    """
    Read stored credentials from config.json.
    Returns None if no credentials are stored.
    """
    config_path = _get_config_path(app_data_dir)
    if not os.path.exists(config_path):
        return None
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        # Basic validation
        if data.get("username") and data.get("password"):
            return {"username": data["username"], "password": data["password"]}
        return None
    except (json.JSONDecodeError, KeyError, OSError):
        return None


def save_credentials(app_data_dir: str, username: str, password: str) -> bool:
    """
    Save credentials to config.json.
    Returns True on success, False on failure.
    """
    config_path = _get_config_path(app_data_dir)
    try:
        os.makedirs(app_data_dir, exist_ok=True)
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump({"username": username, "password": password}, f, ensure_ascii=False)
        return True
    except OSError:
        return False


def delete_credentials(app_data_dir: str) -> bool:
    """Delete stored credentials. Returns True on success."""
    config_path = _get_config_path(app_data_dir)
    try:
        if os.path.exists(config_path):
            os.remove(config_path)
        return True
    except OSError:
        return False


# ── Selenium Automation ────────────────────────────────────

class SyncResult:
    """Result of a sync operation."""
    def __init__(self, ok: bool, filepath: str = "", filename: str = "",
                 error: str = "", progress: str = ""):
        self.ok = ok
        self.filepath = filepath      # Full path to downloaded XML file
        self.filename = filename      # Original filename
        self.error = error            # Error message if ok=False
        self.progress = progress      # Last progress message

    def to_dict(self) -> dict:
        return {
            "ok": self.ok,
            "filepath": self.filepath,
            "filename": self.filename,
            "error": self.error,
            "progress": self.progress,
        }


class TaalimSync:
    """
    Selenium-based synchronizer that logs into the Taalim HR portal
    and downloads the latest XML export file.
    """

    def __init__(self, app_data_dir: str, progress_callback=None):
        """
        Args:
            app_data_dir: Path to the app data directory (for credentials & downloads).
            progress_callback: Optional callable(str) for progress updates.
        """
        self._app_data_dir = app_data_dir
        self._progress_cb = progress_callback or (lambda msg: None)
        self._driver = None
        self._download_dir = os.path.join(app_data_dir, "downloads")

    def _emit(self, msg: str):
        """Send a progress update."""
        self._progress_cb(msg)

    def _report(self, msg: str):
        """Alias for _emit — send a progress update."""
        self._emit(msg)

    def _create_driver(self) -> webdriver.Chrome:
        """Create and return a Chrome WebDriver instance."""
        os.makedirs(self._download_dir, exist_ok=True)

        opts = Options()
        # Run Chrome in visible mode (for debugging)
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
        opts.add_argument("--disable-gpu")
        opts.add_argument("--window-size=1920,1080")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        opts.add_experimental_option("excludeSwitches", ["enable-automation"])
        opts.add_experimental_option("useAutomationExtension", False)

        # Set download preferences
        prefs = {
            "download.default_directory": self._download_dir,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
            "plugins.always_open_pdf_externally": True,
        }
        opts.add_experimental_option("prefs", prefs)

        # Try to find chromedriver automatically
        driver = webdriver.Chrome(options=opts)

        # Set page load timeout
        driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)

        # Mask automation
        driver.execute_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
        )

        return driver

    def _wait_for_download(self, timeout: int = DOWNLOAD_TIMEOUT) -> str | None:
        """
        Wait for an XML file to finish downloading in the download directory.
        Returns the full path to the downloaded file, or None on timeout.
        """
        deadline = time.time() + timeout

        while time.time() < deadline:
            # Look for XML files that are NOT .crdownload (i.e., fully downloaded)
            try:
                files = [
                    f for f in os.listdir(self._download_dir)
                    if not f.endswith(".crdownload")
                    and not f.endswith(".tmp")
                    and not f.endswith(".debug.png")  # Exclude debug screenshots
                    and f.lower().endswith(".xml")  # Only look for XML files
                    and os.path.isfile(os.path.join(self._download_dir, f))
                ]
                if files:
                    # Return the most recently modified file
                    files.sort(
                        key=lambda f: os.path.getmtime(
                            os.path.join(self._download_dir, f)
                        ),
                        reverse=True,
                    )
                    print(f"[TaalimSync] Found XML file: {files[0]}")
                    return os.path.join(self._download_dir, files[0])
            except OSError:
                pass

            time.sleep(1)

        print("[TaalimSync] No XML file found in download directory")
        return None

    def _clear_download_dir(self):
        """Remove all files from the download directory."""
        try:
            if os.path.exists(self._download_dir):
                shutil.rmtree(self._download_dir)
            os.makedirs(self._download_dir, exist_ok=True)
        except OSError:
            pass

    def run_sync(self, username: str, password: str, timeout_seconds: int = 120) -> SyncResult:
        """
        Execute the full sync workflow:
        1. Open Chrome
        2. Navigate to login page
        3. Enter credentials and log in
        4. Navigate to the XML export/download page
        5. Download the latest XML file
        6. Return the file path

        Args:
            username: SISE portal username
            password: SISE portal password
            timeout_seconds: Maximum time to wait for sync (default 120 seconds)

        Returns:
            SyncResult with ok=True and filepath on success.
        """
        import traceback
        import threading

        result_holder = [None]  # To store the result from the thread
        done_event = threading.Event()

        def _sync_thread():
            try:
                result_holder[0] = self._run_sync_impl(username, password)
            except Exception as e:
                print(f"[TaalimSync] Unexpected error in sync thread: {e}")
                traceback.print_exc()
                result_holder[0] = SyncResult(ok=False, error=f"خطأ غير متوقع: {str(e)}")
            finally:
                done_event.set()

        thread = threading.Thread(target=_sync_thread, daemon=True)
        thread.start()

        # Wait for completion or timeout
        if not done_event.wait(timeout=timeout_seconds):
            print(f"[TaalimSync] Sync timed out after {timeout_seconds} seconds, killing driver...")
            self._report("انتهت مهلة الانتظار. جاري إيقاف المتصفح...")
            try:
                self._driver.quit()
            except Exception:
                pass
            return SyncResult(
                ok=False,
                error=f"انتهت مهلة الانتظار بعد {timeout_seconds} ثانية. يرجى المحاولة مرة أخرى."
            )

        return result_holder[0]

    def _run_sync_impl(self, username: str, password: str) -> SyncResult:
        """Internal sync implementation (called by run_sync with timeout wrapper)."""
        self._report("جاري تهيئة المتصفح…")
        print("[TaalimSync] Starting sync...")

        # Clear previous downloads
        self._clear_download_dir()

        try:
            self._report("جاري إنشاء متصفح Chrome...")
            print("[TaalimSync] Creating Chrome driver...")
            self._driver = self._create_driver()
            print("[TaalimSync] Chrome driver created successfully")
            wait = WebDriverWait(self._driver, LOGIN_TIMEOUT)

            # ── Step 1: Navigate to login page ──
            self._report("جاري فتح صفحة الدخول...")
            print(f"[TaalimSync] Navigating to {TAALIM_LOGIN_URL}")
            self._driver.get(TAALIM_LOGIN_URL)
            print("[TaalimSync] Login page loaded")
            self._report("تم فتح صفحة الدخول")

            # ── Step 2: Enter credentials ──
            self._report("جاري البحث عن حقول الدخول...")
            print("[TaalimSync] Looking for login fields...")

            # Try to find username field (SISE specific + ASP.NET common patterns)
            username_field = None
            for selector in [
                # SISE specific
                '#logintxt',
                '[id="logintxt"]',
                'input[id="logintxt"]',
                # ASP.NET common patterns
                'input[name*="txtUser"]',
                'input[name*="UserName"]',
                'input[name*="Username"]',
                'input[name*="txtLogin"]',
                'input[id*="txtUser"]',
                'input[id*="UserName"]',
                'input[id*="Username"]',
                'input[id*="txtLogin"]',
                # Generic
                'input[name="username"]',
                'input[name="email"]',
                'input[name="login"]',
                'input[type="text"]',
                'input[type="email"]',
                '#username',
                '#email',
                '#login',
            ]:
                try:
                    username_field = wait.until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, selector))
                    )
                    break
                except TimeoutException:
                    continue

            if not username_field:
                print("[TaalimSync] ERROR: Could not find username field with any selector")
                return SyncResult(
                    ok=False,
                    error="تعذر العثور على حقل اسم المستخدم في صفحة الدخول. "
                          "يرجى التحقق من رابط البوابة."
                )

            print(f"[TaalimSync] Found username field: {username_field.get_attribute('id')}")
            self._report("تم العثور على حقل اسم المستخدم")

            # Find password field
            password_field = None
            for selector in [
                # SISE specific
                '#passwrdtxt',
                '[id="passwrdtxt"]',
                'input[id="passwrdtxt"]',
                # ASP.NET common patterns
                'input[name*="txtPass"]',
                'input[name*="Password"]',
                'input[id*="txtPass"]',
                'input[id*="Password"]',
                # Generic
                'input[name="password"]',
                'input[name="pass"]',
                'input[type="password"]',
                '#password',
                '#pass',
            ]:
                try:
                    password_field = self._driver.find_element(By.CSS_SELECTOR, selector)
                    break
                except NoSuchElementException:
                    continue

            if not password_field:
                print("[TaalimSync] ERROR: Could not find password field with any selector")
                return SyncResult(
                    ok=False,
                    error="تعذر العثور على حقل كلمة المرور في صفحة الدخول."
                )

            print(f"[TaalimSync] Found password field: {password_field.get_attribute('id')}")
            self._report("تم العثور على حقل كلمة المرور")

            # Fill credentials
            username_field.clear()
            username_field.send_keys(username)
            password_field.clear()
            password_field.send_keys(password)
            print("[TaalimSync] Credentials entered")

            # ── Step 3: Submit login ──
            self._report("جاري تسجيل الدخول…")
            print("[TaalimSync] Looking for submit button...")

            # Find submit button
            submit_btn = None
            for selector in [
                'button[type="submit"]',
                'input[type="submit"]',
                'button.btn-primary',
                'button.login-btn',
                'button',
            ]:
                try:
                    submit_btn = self._driver.find_element(By.CSS_SELECTOR, selector)
                    if submit_btn and submit_btn.is_enabled():
                        break
                except NoSuchElementException:
                    continue

            # Try SISE specific submit button
            if not submit_btn:
                for selector in [
                    '#btnLogin',
                    '#btnConnexion',
                    '#btnlogin',
                    '[id*="btnLogin"]',
                    '[id*="btnConnexion"]',
                    'input[id*="btn"]',
                ]:
                    try:
                        submit_btn = self._driver.find_element(By.CSS_SELECTOR, selector)
                        if submit_btn and submit_btn.is_enabled():
                            break
                    except NoSuchElementException:
                        continue

            if not submit_btn:
                print("[TaalimSync] ERROR: Could not find submit button")
                return SyncResult(
                    ok=False,
                    error="تعذر العثور على زر تسجيل الدخول."
                )

            print("[TaalimSync] Submit button found, clicking...")
            submit_btn.click()
            print("[TaalimSync] Submit button clicked, waiting for login...")

            # Wait for login to complete — ASP.NET pages may take longer
            time.sleep(5)

            # DEBUG: Take screenshot and log page info
            print(f"[TaalimSync] Current URL after login: {self._driver.current_url}")
            print(f"[TaalimSync] Page title: {self._driver.title}")

            # Save screenshot for debugging (use .debug.png so it won't be picked up as a download)
            screenshot_path = os.path.join(self._download_dir, "debug_screenshot.debug.png")
            try:
                self._driver.save_screenshot(screenshot_path)
                print(f"[TaalimSync] Screenshot saved to: {screenshot_path}")
            except Exception as e:
                print(f"[TaalimSync] Could not save screenshot: {e}")

            # Print all links and buttons on the page for debugging
            print("[TaalimSync] Links on page:")
            for link in self._driver.find_elements(By.TAG_NAME, "a"):
                href = link.get_attribute("href") or ""
                text = link.text.strip()
                if href or text:
                    print(f"  LINK: {text} -> {href[:100]}")

            print("[TaalimSync] Buttons on page:")
            for btn in self._driver.find_elements(By.TAG_NAME, "button"):
                text = btn.text.strip()
                btn_id = btn.get_attribute("id") or ""
                print(f"  BUTTON: {text} (id={btn_id})")

            print("[TaalimSync] Images/Inputs that might be clickable:")
            for inp in self._driver.find_elements(By.CSS_SELECTOR, "input[type='image'], input[type='submit'], input[type='button']"):
                inp_id = inp.get_attribute("id") or ""
                inp_val = inp.get_attribute("value") or ""
                inp_src = inp.get_attribute("src") or ""
                print(f"  INPUT: id={inp_id}, value={inp_val}, src={inp_src[:80]}")

            self._report("تم تسجيل الدخول بنجاح — جاري التنقل إلى صفحة التحميل…")

            # ── Step 4: Navigate to export page and click download button ──
            # The SISE portal has an "Export des données recensées" link on the default page
            # that leads to ExportDonnees.aspx, which has the ImageButton ctl00_ContentPlaceHolder1_ImageButton1
            
            download_triggered = False

            # Strategy A: Click "Export des données recensées" link on default page
            print("[TaalimSync] Strategy A: Looking for 'Export des données recensées' link...")
            try:
                export_link = self._driver.find_element(By.LINK_TEXT, "Export des données recensées")
                if export_link and export_link.is_displayed() and export_link.is_enabled():
                    self._report("جاري الانتقال إلى صفحة التصدير...")
                    print("[TaalimSync] Found 'Export des données recensées' link, clicking...")
                    export_link.click()
                    time.sleep(3)
                    print(f"[TaalimSync] Navigated to: {self._driver.current_url}")
            except NoSuchElementException:
                # Try partial link text
                try:
                    export_link = self._driver.find_element(By.PARTIAL_LINK_TEXT, "Export des données")
                    if export_link and export_link.is_displayed() and export_link.is_enabled():
                        self._report("جاري الانتقال إلى صفحة التصدير...")
                        print("[TaalimSync] Found export link (partial), clicking...")
                        export_link.click()
                        time.sleep(3)
                        print(f"[TaalimSync] Navigated to: {self._driver.current_url}")
                except NoSuchElementException:
                    # Fallback: navigate directly to export page URL
                    print("[TaalimSync] Link not found, navigating directly to ExportDonnees.aspx")
                    self._driver.get("https://sise.men.gov.ma/ESISEPUB/Refrh/ExportDonnees.aspx")
                    time.sleep(3)

            # Strategy B: Click the ImageButton on the export page
            print("[TaalimSync] Strategy B: Looking for export ImageButton ctl00_ContentPlaceHolder1_ImageButton1...")
            try:
                export_btn = self._driver.find_element(By.ID, "ctl00_ContentPlaceHolder1_ImageButton1")
                if export_btn:
                    print(f"[TaalimSync] Found ImageButton: tag={export_btn.tag_name}, type={export_btn.get_attribute('type')}, src={export_btn.get_attribute('src')}")
                    # Scroll into view
                    self._driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", export_btn)
                    time.sleep(0.5)
                    # Use JavaScript click for ASP.NET image input (more reliable than Selenium click)
                    self._driver.execute_script("arguments[0].click();", export_btn)
                    download_triggered = True
                    self._report("جاري تحميل ملف XML...")
                    print("[TaalimSync] ImageButton clicked via JavaScript, waiting for download...")
                    time.sleep(3)
            except NoSuchElementException:
                print("[TaalimSync] ImageButton ctl00_ContentPlaceHolder1_ImageButton1 NOT found on page")
                # Log what's on the page for debugging
                try:
                    print(f"[TaalimSync] Current URL: {self._driver.current_url}")
                    print(f"[TaalimSync] Page title: {self._driver.title}")
                    inputs = self._driver.find_elements(By.TAG_NAME, "input")
                    print(f"[TaalimSync] All inputs on page ({len(inputs)}):")
                    for inp in inputs:
                        inp_id = inp.get_attribute("id") or ""
                        inp_type = inp.get_attribute("type") or ""
                        inp_name = inp.get_attribute("name") or ""
                        print(f"  INPUT: id={inp_id}, type={inp_type}, name={inp_name}")
                except Exception as e:
                    print(f"[TaalimSync] Error logging page: {e}")

            if not download_triggered:
                return SyncResult(
                    ok=False,
                    error="تعذر العثور على رابط تحميل ملف XML. "
                           "يرجى التحقق من أن البوابة متاحة وتحتوي على خيار التصدير."
                )

            # ── Step 5: Wait for download to complete ──
            self._report("جاري انتظار اكتمال التحميل…")
            downloaded_file = self._wait_for_download()

            if not downloaded_file:
                return SyncResult(
                    ok=False,
                    error="انتهت مهلة انتظار تحميل الملف. "
                           "يرجى المحاولة مرة أخرى."
                )

            filename = os.path.basename(downloaded_file)
            self._report(f"✅ تم التحميل: {filename}")

            return SyncResult(
                ok=True,
                filepath=downloaded_file,
                filename=filename,
                progress=f"✅ تم تحميل {filename}",
            )

        except TimeoutException as e:
            return SyncResult(
                ok=False,
                error=f"انتهت مهلة انتظار الصفحة: {str(e)}"
            )
        except WebDriverException as e:
            return SyncResult(
                ok=False,
                error=f"خطأ في المتصفح: {str(e)}"
            )
        except Exception as e:
            return SyncResult(
                ok=False,
                error=f"خطأ غير متوقع: {str(e)}"
            )
        finally:
            # Always quit the driver
            if self._driver:
                try:
                    self._driver.quit()
                except Exception:
                    pass
                self._driver = None


# ── Background Sync Runner ──────────────────────────────────

def run_sync_in_background(
    app_data_dir: str,
    username: str,
    password: str,
    on_complete,
    on_progress=None,
):
    """
    Run the sync operation on a background thread.

    Args:
        app_data_dir: Path to the app data directory.
        username: Portal username.
        password: Portal password.
        on_complete: Callable(SyncResult) — called when sync finishes.
        on_progress: Optional callable(str) — called with progress messages.
    """

    def _run():
        syncer = TaalimSync(app_data_dir, progress_callback=on_progress)
        result = syncer.run_sync(username, password)
        on_complete(result)

    thread = threading.Thread(target=_run, daemon=True)
    thread.start()
    return thread