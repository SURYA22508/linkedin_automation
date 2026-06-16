import json
import time
import random
import logging
import os
from datetime import datetime
from pathlib import Path

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException, ElementClickInterceptedException
)
from webdriver_manager.chrome import ChromeDriverManager
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Logging Setup ──────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("linkedin_automation.log", encoding="utf-8"),
        logging.StreamHandler()
    ]
)
log = logging.getLogger(__name__)

CONFIG_FILE = "config.json"
OUTPUT_DIR  = "output"

# ── Helpers ────────────────────────────────────────────────────────────────────
def load_config():
    if not Path(CONFIG_FILE).exists():
        log.error(f"Config file '{CONFIG_FILE}' not found. Please create it first.")
        raise FileNotFoundError(f"Missing {CONFIG_FILE}")
    with open(CONFIG_FILE) as f:
        cfg = json.load(f)
    if cfg["linkedin"]["email"] == "your_email@example.com":
        log.error("Please update your LinkedIn credentials in config.json before running.")
        raise ValueError("Credentials not configured in config.json")
    return cfg

def random_delay(base: float = 2.0, variance: float = 2.0):
    time.sleep(base + random.uniform(0, variance))

def make_driver(headless: bool) -> webdriver.Chrome:
    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    opts.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    )
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=opts)
    driver.execute_script("Object.defineProperty(navigator,'webdriver',{get:()=>undefined})")
    driver.maximize_window()
    return driver

# ── Excel Writer ───────────────────────────────────────────────────────────────
def create_excel(jobs: list[dict], connections_sent: int, output_path: str):
    wb = openpyxl.Workbook()

    # ── Sheet 1 : Jobs ──────────────────────────────────────────────────────
    ws_jobs = wb.active
    ws_jobs.title = "Jobs"

    header_fill   = PatternFill("solid", start_color="0A66C2")   # LinkedIn blue
    header_font   = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    data_font     = Font(name="Arial", size=10)
    center_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align    = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin_border   = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )
    alt_fill = PatternFill("solid", start_color="EBF3FB")

    headers = ["#", "Job Title", "Company", "Location", "Date Posted",
               "Job Type", "Seniority Level", "Description", "Application Link", "Scraped At"]
    col_widths = [5, 30, 25, 20, 15, 15, 20, 60, 50, 20]

    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws_jobs.cell(row=1, column=col_idx, value=header)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center_align
        cell.border    = thin_border
        ws_jobs.column_dimensions[get_column_letter(col_idx)].width = width

    ws_jobs.row_dimensions[1].height = 30
    ws_jobs.freeze_panes = "A2"

    for row_idx, job in enumerate(jobs, start=2):
        row_fill = alt_fill if row_idx % 2 == 0 else PatternFill("solid", start_color="FFFFFF")
        row_data = [
            row_idx - 1,
            job.get("title", ""),
            job.get("company", ""),
            job.get("location", ""),
            job.get("date_posted", ""),
            job.get("job_type", ""),
            job.get("seniority_level", ""),
            job.get("description", ""),
            job.get("application_link", ""),
            job.get("scraped_at", ""),
        ]
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws_jobs.cell(row=row_idx, column=col_idx, value=value)
            cell.font      = data_font
            cell.border    = thin_border
            cell.fill      = row_fill
            cell.alignment = center_align if col_idx in (1, 5, 6, 7, 10) else left_align
        ws_jobs.row_dimensions[row_idx].height = 80

    # make Application Link clickable
    for row_idx, job in enumerate(jobs, start=2):
        link = job.get("application_link", "")
        if link:
            cell = ws_jobs.cell(row=row_idx, column=9)
            cell.hyperlink = link
            cell.font = Font(name="Arial", size=10, color="0563C1", underline="single")

    # ── Sheet 2 : Summary ───────────────────────────────────────────────────
    ws_sum = wb.create_sheet("Summary")
    summary_data = [
        ("LinkedIn Automation Report", ""),
        ("Generated At",  datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Total Jobs Scraped", len(jobs)),
        ("Connection Requests Sent", connections_sent),
        ("Search Keywords",
         ", ".join(load_config()["settings"]["job_search_keywords"])),
        ("Location Filter",
         load_config()["settings"]["job_location"]),
    ]
    title_font   = Font(bold=True, color="0A66C2", name="Arial", size=14)
    label_font   = Font(bold=True, name="Arial", size=11)
    value_font   = Font(name="Arial", size=11)

    for r, (label, value) in enumerate(summary_data, start=1):
        ws_sum.cell(row=r, column=1, value=label).font = title_font if r == 1 else label_font
        ws_sum.cell(row=r, column=2, value=value).font = value_font
    ws_sum.column_dimensions["A"].width = 35
    ws_sum.column_dimensions["B"].width = 55

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)
    log.info(f"Excel saved -> {output_path}")

# ── LinkedIn Automation Class ──────────────────────────────────────────────────
class LinkedInAutomation:
    LINKEDIN_URL = "https://www.linkedin.com"
    LOGIN_URL    = "https://www.linkedin.com/login"
    JOBS_URL     = "https://www.linkedin.com/jobs/search/"

    def __init__(self, config: dict):
        self.cfg      = config
        self.settings = config["settings"]
        self.driver   = None
        self.wait     = None
        self.jobs: list[dict]  = []
        self.connections_sent  = 0

    # ── Driver ─────────────────────────────────────────────────────────────
    def start(self):
        log.info("Starting Chrome browser...")
        self.driver = make_driver(self.settings.get("headless_mode", False))
        self.wait   = WebDriverWait(self.driver, 15)

    def quit(self):
        if self.driver:
            self.driver.quit()
            log.info("Browser closed.")

    # Helper to find first visible/enabled element matching selectors
    def _find_visible_element(self, xpaths: list[str], timeout: float = 10.0):
        start_time = time.time()
        while time.time() - start_time < timeout:
            for xpath in xpaths:
                elements = self.driver.find_elements(By.XPATH, xpath)
                for el in elements:
                    if el.is_displayed() and el.is_enabled():
                        return el
            time.sleep(0.5)
        raise TimeoutException(f"No visible element found for: {xpaths}")

    # ── Login ──────────────────────────────────────────────────────────────
    def login(self) -> bool:
        log.info("Logging in to LinkedIn...")
        self.driver.get(self.LOGIN_URL)
        random_delay(2)
        try:
            log.info("Locating username/email field...")
            email_el = self._find_visible_element([
                "//input[@type='email']",
                "//input[@id='username']",
                "//input[@name='session_key']",
                "//input[@autocomplete='username']"
            ])
            email_el.clear()
            email_el.send_keys(self.cfg["linkedin"]["email"])
            random_delay(0.5, 0.5)

            log.info("Locating password field...")
            pwd_el = self._find_visible_element([
                "//input[@type='password']",
                "//input[@id='password']",
                "//input[@name='session_password']",
                "//input[@autocomplete='current-password']"
            ])
            pwd_el.clear()
            pwd_el.send_keys(self.cfg["linkedin"]["password"])
            random_delay(0.5, 0.5)
            
            log.info("Submitting credentials...")
            pwd_el.send_keys(Keys.RETURN)
            random_delay(3)
            
            # Detect Checkpoint/2FA
            if "checkpoint" in self.driver.current_url:
                log.warning("[WARNING] LinkedIn Security Checkpoint detected! Please approve the sign-in prompt on your phone or solve the CAPTCHA in the browser window.")
                start_wait = time.time()
                solved = False
                while time.time() - start_wait < 120:
                    if "feed" in self.driver.current_url:
                        solved = True
                        break
                    time.sleep(2)
                if not solved:
                    log.error("[ERROR] Checkpoint challenge not solved in time. Aborting.")
                    return False
                log.info("Checkpoint resolved successfully! Continuing...")
                
            if "feed" in self.driver.current_url:
                log.info("Login successful [OK]")
                return True
                
            log.warning("Login may have failed - check browser or solve CAPTCHA manually.")
            return False
        except TimeoutException as e:
            log.error(f"Login page did not load or fields not found: {e}")
            return False


    # ── Connection Requests ────────────────────────────────────────────────
    def send_connection_requests(self):
        limit = self.settings.get("connection_requests_per_session", 10)
        log.info(f"Sending up to {limit} connection requests...")
        try:
            self.driver.get("https://www.linkedin.com/mynetwork/")
            random_delay(3)
            sent = 0
            while sent < limit:
                buttons = self.driver.find_elements(
                    By.XPATH,
                    "//button[contains(@aria-label,'Invite') or "
                    "(contains(@class,'connect') and .//span[text()='Connect'])]"
                )
                if not buttons:
                    log.info("No more 'Connect' buttons visible on this page.")
                    break
                for btn in buttons:
                    if sent >= limit:
                        break
                    try:
                        self.driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                        random_delay(1, 1)
                        btn.click()
                        random_delay(1, 0.5)
                        # dismiss "Add a note" modal → click "Send now"
                        try:
                            send_now = self.driver.find_element(
                                By.XPATH,
                                "//button[contains(@aria-label,'Send now') or "
                                ".//span[text()='Send without a note'] or "
                                ".//span[text()='Send now']]"
                            )
                            send_now.click()
                            random_delay(1, 0.5)
                        except NoSuchElementException:
                            pass
                        sent += 1
                        log.info(f"  Connection request sent ({sent}/{limit})")
                    except (ElementClickInterceptedException, Exception) as e:
                        log.debug(f"  Skipping button: {e}")
                        continue
                # scroll down for more suggestions
                self.driver.execute_script("window.scrollBy(0, 800);")
                random_delay(2)
        except Exception as e:
            log.error(f"Error while sending connections: {e}")
        self.connections_sent = sent
        log.info(f"Connections sent this session: {sent}")

    # ── Job Scraping ───────────────────────────────────────────────────────
    def scrape_jobs(self):
        keywords  = self.settings.get("job_search_keywords", ["Software Engineer"])
        location  = self.settings.get("job_location", "India")
        date_map  = {
            "past_day":   "r86400",
            "past_week":  "r604800",
            "past_month": "r2592000",
        }
        date_code = date_map.get(self.settings.get("job_date_posted", "past_week"), "r604800")

        for keyword in keywords:
            log.info(f"Scraping jobs for: '{keyword}' in '{location}'")
            url = (
                f"{self.JOBS_URL}?keywords={keyword.replace(' ', '%20')}"
                f"&location={location.replace(' ', '%20')}"
                f"&f_TPR={date_code}&sortBy=DD"
            )
            self.driver.get(url)
            random_delay(3)
            self._scroll_and_collect(keyword)

    def _scroll_and_collect(self, keyword: str):
        seen_ids: set[str] = set()
        max_pages = 5
        for page in range(max_pages):
            log.info(f"  Page {page + 1} ...")
            # collect job cards
            cards = self.driver.find_elements(
                By.CSS_SELECTOR,
                "li.jobs-search-results__list-item, div.job-card-container"
            )
            if not cards:
                log.info("  No job cards found.")
                break
            for card in cards:
                try:
                    job_id = card.get_attribute("data-job-id") or card.get_attribute("id") or str(random.randint(10000, 99999))
                    if job_id in seen_ids:
                        continue
                    seen_ids.add(job_id)
                    card.click()
                    random_delay(2)
                    job = self._extract_job_details(keyword)
                    if job:
                        self.jobs.append(job)
                        log.info(f"  [OK] {job['title']} @ {job['company']}")
                except Exception as e:
                    log.debug(f"  Skipping card: {e}")
                    continue
            # go to next page
            try:
                next_btn = self.driver.find_element(
                    By.XPATH,
                    "//button[@aria-label='View next page' or contains(@aria-label,'Next')]"
                )
                next_btn.click()
                random_delay(3)
            except NoSuchElementException:
                log.info("  No next-page button - done with this keyword.")
                break

    def _extract_job_details(self, keyword: str) -> dict | None:
        try:
            wait = WebDriverWait(self.driver, 8)

            def safe_text(selector, by=By.CSS_SELECTOR):
                try:
                    return wait.until(EC.presence_of_element_located((by, selector))).text.strip()
                except Exception:
                    return ""

            title = safe_text("h1.t-24, h2.job-details-jobs-unified-top-card__job-title, .jobs-unified-top-card__job-title")
            company = safe_text(".jobs-unified-top-card__company-name a, .job-details-jobs-unified-top-card__company-name")
            location = safe_text(".jobs-unified-top-card__bullet, .job-details-jobs-unified-top-card__primary-description-container")
            date_posted = safe_text(".jobs-unified-top-card__posted-date, span[class*='posted-date']")
            job_type = ""
            seniority = ""
            try:
                insights = self.driver.find_elements(
                    By.CSS_SELECTOR,
                    "li.jobs-unified-top-card__job-insight span, .job-details-jobs-unified-top-card__job-insight-view-model-secondary"
                )
                for el in insights:
                    txt = el.text.strip().lower()
                    if any(k in txt for k in ["full-time", "part-time", "contract", "internship", "temporary"]):
                        job_type = el.text.strip()
                    if any(k in txt for k in ["associate", "mid-senior", "entry level", "director", "executive", "internship"]):
                        seniority = el.text.strip()
            except Exception:
                pass

            description = ""
            try:
                desc_el = self.driver.find_element(
                    By.CSS_SELECTOR,
                    "div.jobs-description__content, div#job-details, div[class*='description']"
                )
                description = desc_el.text.strip()[:2000]  # cap at 2000 chars
            except Exception:
                pass

            # application link – prefer "Easy Apply" or external button
            app_link = self.driver.current_url
            try:
                apply_btn = self.driver.find_element(
                    By.CSS_SELECTOR,
                    "a.jobs-apply-button, a[class*='apply']"
                )
                href = apply_btn.get_attribute("href")
                if href:
                    app_link = href
            except Exception:
                pass

            if not title:
                return None
            return {
                "title":            title,
                "company":          company,
                "location":         location.split("\n")[0] if location else "",
                "date_posted":      date_posted,
                "job_type":         job_type,
                "seniority_level":  seniority,
                "description":      description,
                "application_link": app_link,
                "keyword":          keyword,
                "scraped_at":       datetime.now().strftime("%Y-%m-%d %H:%M"),
            }
        except Exception as e:
            log.debug(f"Detail extraction error: {e}")
            return None

    # ── Run ────────────────────────────────────────────────────────────────
    def run(self):
        timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.join(OUTPUT_DIR, f"linkedin_jobs_{timestamp}.xlsx")
        try:
            self.start()
            if not self.login():
                log.error("Aborting - login failed.")
                return
            random_delay(2)
            self.send_connection_requests()
            random_delay(2)
            self.scrape_jobs()
            if self.jobs:
                create_excel(self.jobs, self.connections_sent, output_path)
                log.info(f"\nDone! {len(self.jobs)} jobs saved -> {output_path}")
            else:
                log.warning("No jobs were collected.")
        finally:
            self.quit()


# ── Entry Point ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    cfg = load_config()
    bot = LinkedInAutomation(cfg)
    bot.run()
