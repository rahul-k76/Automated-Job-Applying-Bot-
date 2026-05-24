"""
NAUKRI AUTO-APPLY BOT 
Fully rewritten with confirmed working selectors (May 2025)
"""

import time
import random
import logging
import os
import sys
from datetime import datetime
from pathlib import Path

from selenium import webdriver
from selenium.webdriver import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException, ElementClickInterceptedException
)
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl import Workbook, load_workbook
from dotenv import load_dotenv

try:
    from colorama import Fore, Style, init
    init(autoreset=True)
except Exception:
    class _C:
        def __getattr__(self, _): return ""
    Fore = Style = _C()

load_dotenv()

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

# ── Logging ──────────────────────────────────────────────────
Path("logs").mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(f"logs/naukri_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# ════════════════════════════════════════════════════
#  EDIT THESE — Your details
# ════════════════════════════════════════════════════
YOUR_EMAIL     = os.getenv("NAUKRI_EMAIL",    "")
YOUR_PASSWORD  = os.getenv("NAUKRI_PASSWORD", "")
YOUR_FIRSTNAME = "Rahul"
YOUR_LASTNAME  = "Kumar"

JOB_KEYWORDS = [
    "machine learning engineer fresher",
    "data scientist fresher",
    "ml engineer fresher",
    "ai engineer fresher",
]
LOCATIONS = ["gurugram", "delhi"]   # "" = all India / remote
MAX_PAGES_PER_SEARCH  = 3    # pages to scan per keyword+location combo
MAX_TOTAL_APPLICATIONS = 60  # stop after this many applied
WORK_MODES = ["Work from office", "Hybrid", "Remote"]

YOUR_SKILLS = [
    "Python", "Machine Learning", "Scikit-Learn", "NLP",
    "SQL", "Streamlit", "Pandas", "NumPy", "MySQL", "Deep Learning",
]
TITLE_BLACKLIST = [
    "senior", "lead", "manager", "principal", "director", "architect",
    "consultant", "specialist", "staff", "head",
]
MIN_MATCH_PERCENT = 20
# ════════════════════════════════════════════════════


def human_delay(lo=2.0, hi=5.0):
    time.sleep(random.uniform(lo, hi))


def safe_click(driver, el):
    try:
        el.click()
    except ElementClickInterceptedException:
        driver.execute_script("arguments[0].click();", el)


def page_text(driver):
    try:
        return driver.find_element(By.TAG_NAME, "body").text.lower()
    except Exception:
        return driver.page_source.lower()


def try_escape_popup(driver):
    for locator in [(By.TAG_NAME, "body"), (By.TAG_NAME, "html")]:
        try:
            driver.find_element(*locator).send_keys(Keys.ESCAPE)
            human_delay(0.2, 0.5)
            return
        except Exception:
            continue
    try:
        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
        human_delay(0.2, 0.5)
    except Exception:
        pass


def switch_to_latest_window(driver):
    try:
        handles = driver.window_handles
        if handles:
            driver.switch_to.window(handles[-1])
            return True
    except Exception:
        pass
    return False


def switch_to_apply_frame(driver):
    driver.switch_to.default_content()
    frames = driver.find_elements(By.TAG_NAME, "iframe") + driver.find_elements(By.TAG_NAME, "frame")
    for frame in frames:
        try:
            driver.switch_to.default_content()
            driver.switch_to.frame(frame)
            text = page_text(driver)
            if any(token in text for token in [
                "submit and apply", "continue to apply", "already applied",
                "application submitted", "apply on company site", "cover letter",
                "resume", "mobile number"
            ]):
                return True
        except Exception:
            continue
    driver.switch_to.default_content()
    return False


def click_first_matching(driver, xpaths, timeout=3):
    for xpath in xpaths:
        try:
            btn = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            safe_click(driver, btn)
            human_delay(1, 2)
            return True
        except TimeoutException:
            continue
        except Exception:
            continue
    return False


def detect_apply_state(driver, original_url):
    current_url = (driver.current_url or "").lower()
    combined_text = page_text(driver)

    if any(text in combined_text for text in [
        "already applied", "you have already applied"
    ]):
        return "already_applied"

    if any(text in combined_text for text in [
        "daily quota has been expired", "you have exceeded the daily apply limit"
    ]):
        return "quota"

    if any(text in combined_text for text in [
        "application submitted", "successfully applied", "applied successfully",
        "your application has been submitted"
    ]):
        return "applied"

    if current_url != original_url.lower() and any(
        text in current_url for text in ["apply", "questionnaire", "company", "assessment"]
    ):
        return "apply_flow"

    if any(text in combined_text for text in [
        "submit and apply", "continue to apply", "apply on company site",
        "complete profile", "add resume", "cover letter", "mobile number"
    ]):
        return "apply_flow"

    return "unknown"


def fill_basic_apply_fields(driver):
    for field_id, value in {
        "CUSTOM-FIRSTNAME": YOUR_FIRSTNAME,
        "CUSTOM-LASTNAME": YOUR_LASTNAME,
    }.items():
        try:
            field = driver.find_element(By.ID, field_id)
            field.clear()
            field.send_keys(value)
        except NoSuchElementException:
            continue
        except Exception:
            continue


def complete_apply_flow(driver, original_url):
    submit_xpaths = [
        "//*[normalize-space()='Submit and Apply']",
        "//*[normalize-space()='Continue to Apply']",
        "//*[normalize-space()='Continue']",
        "//*[normalize-space()='Apply on company site']",
        "//button[contains(.,'Submit and Apply')]",
        "//button[contains(.,'Continue to Apply')]",
        "//button[contains(.,'Apply on company site')]",
        "//button[contains(.,'Continue')]",
    ]

    for _ in range(4):
        switch_to_latest_window(driver)
        switch_to_apply_frame(driver)
        fill_basic_apply_fields(driver)

        state = detect_apply_state(driver, original_url)
        if state in {"already_applied", "quota", "applied"}:
            driver.switch_to.default_content()
            return state

        clicked = click_first_matching(driver, submit_xpaths, timeout=2)
        post_click_state = detect_apply_state(driver, original_url)
        driver.switch_to.default_content()

        if post_click_state != "unknown":
            return post_click_state

        if not clicked:
            state = detect_apply_state(driver, original_url)
            if state != "unknown":
                return state
            break

        state = detect_apply_state(driver, original_url)
        if state != "unknown":
            return state

    return detect_apply_state(driver, original_url)


def apply_work_mode_filters(driver):
    for mode in WORK_MODES:
        try:
            checkbox = WebDriverWait(driver, 3).until(
                EC.presence_of_element_located((
                    By.XPATH,
                    "//label[normalize-space()='%s']//input[@type='checkbox']"
                    "|//span[normalize-space()='%s']/ancestor::label[1]//input[@type='checkbox']"
                    "|//*[normalize-space()='%s']/ancestor::label[1]//input[@type='checkbox']"
                    % (mode, mode, mode)
                ))
            )
            if not checkbox.is_selected():
                driver.execute_script("arguments[0].click();", checkbox)
                human_delay(1, 2)
        except Exception:
            continue


def skill_match(jd_text):
    jd = jd_text.lower()
    matched = [s for s in YOUR_SKILLS if s.lower() in jd]
    pct = int(len(matched) / len(YOUR_SKILLS) * 100)
    return f"{pct}% ({', '.join(matched[:3])}{'...' if len(matched) > 3 else ''})"


def skill_match_details(jd_text):
    jd = jd_text.lower()
    matched = [s for s in YOUR_SKILLS if s.lower() in jd]
    pct = int(len(matched) / len(YOUR_SKILLS) * 100)
    return pct, matched


def is_preferred_job(title, jd_text, search_keyword):
    title_l = (title or "").lower()
    jd_l = (jd_text or "").lower()
    query_l = (search_keyword or "").lower()
    combined = f"{title_l} {jd_l}"

    if any(bad in title_l for bad in TITLE_BLACKLIST):
        return False, "blacklisted title"

    query_tokens = [token for token in query_l.replace("-", " ").split() if len(token) > 2]
    title_hits = sum(1 for token in query_tokens if token in title_l)
    query_match = title_hits >= max(1, min(2, len(query_tokens)))

    pct, matched_skills = skill_match_details(jd_text)
    has_core_skill = any(
        skill in combined for skill in ["python", "machine learning", "data", "sql", "nlp", "ai"]
    )

    if not query_match:
        return False, "title does not match preference"
    if pct < MIN_MATCH_PERCENT and not has_core_skill:
        return False, f"low profile match ({pct}%)"

    reason = f"title match + {pct}% skill match"
    if matched_skills:
        reason += f" ({', '.join(matched_skills[:3])})"
    return True, reason


# ── Excel logger ─────────────────────────────────────
class Logger:
    def __init__(self, path="data/Naukri_appplication.xlsx"):
        p = Path(path)
        p.parent.mkdir(exist_ok=True)
        if p.exists():
            self.wb = load_workbook(p)
            self.ws = self.wb.active
        else:
            self.wb = Workbook()
            self.ws = self.wb.active
            self.ws.append(["Date", "Time", "Job Title", "Company",
                            "Location", "Skill Match", "Status", "URL"])
            self.wb.save(p)
        self.path = p
        self.seen = {r[7] for r in self.ws.iter_rows(min_row=2, values_only=True) if r[7]}

    def log(self, title, company, loc, match, status, url):
        now = datetime.now()
        self.ws.append([now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S"),
                        title, company, loc, match, status, url])
        self.wb.save(self.path)
        self.seen.add(url)

    def seen_url(self, url):
        return url in self.seen


# ── Driver setup ─────────────────────────────────────
def make_driver():
    opt = Options()
    opt.add_argument("--no-sandbox")
    opt.add_argument("--disable-gpu")
    opt.add_argument("--disable-software-rasterizer")
    opt.add_argument("--disable-dev-shm-usage")
    opt.add_argument("--remote-debugging-pipe")
    opt.add_argument("--start-maximized")
    opt.add_argument("--disable-notifications")
    opt.add_argument("--disable-save-password-bubble")
    opt.add_argument("--disable-features=PasswordManagerOnboarding,PasswordCheck,AutofillServerCommunication")
    opt.add_argument("--disable-blink-features=AutomationControlled")
    opt.add_experimental_option("excludeSwitches", ["enable-automation"])
    opt.add_experimental_option("useAutomationExtension", False)
    opt.add_experimental_option("prefs", {
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "profile.password_manager_leak_detection": False,
        "autofill.profile_enabled": False,
        "autofill.credit_card_enabled": False,
    })
    opt.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    chromedriver_path = os.getenv("CHROMEDRIVER_PATH")
    if chromedriver_path and Path(chromedriver_path).exists():
        svc = Service(chromedriver_path)
    else:
        svc = Service(ChromeDriverManager().install())
    drv = webdriver.Chrome(service=svc, options=opt)
    drv.execute_script("Object.defineProperty(navigator,'webdriver',{get:()=>undefined})")
    return drv


# ── Login ────────────────────────────────────────────
def login(driver):
    print(f"{Fore.YELLOW}[*] Logging in to Naukri...{Style.RESET_ALL}")
    driver.get("https://www.naukri.com/nlogin/login")
    human_delay(3, 5)

    try:
        # Confirmed working IDs on current Naukri login page
        u = WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.ID, "usernameField"))
        )
        u.clear()
        u.send_keys(YOUR_EMAIL)
        human_delay(0.5, 1.0)

        p = driver.find_element(By.ID, "passwordField")
        p.clear()
        p.send_keys(YOUR_PASSWORD)
        human_delay(0.5, 1.0)
        try_escape_popup(driver)
        p.send_keys(Keys.RETURN)
        human_delay(1, 2)
        try_escape_popup(driver)
        human_delay(4, 6)

        if "login" not in driver.current_url:
            print(f"{Fore.GREEN}[+] Login successful!{Style.RESET_ALL}")
            return True

        src = driver.page_source.lower()
        if "invalid" in src or "incorrect" in src:
            print(f"{Fore.RED}[-] Wrong email or password. Check credentials.{Style.RESET_ALL}")
        else:
            print(f"{Fore.RED}[-] Login failed. URL: {driver.current_url}{Style.RESET_ALL}")
        return False

    except Exception as e:
        logger.error(f"Login error: {e}")
        return False


# ── Collect job links from search pages ──────────────
def collect_job_links(driver, keyword, location, pages=3):
    jobs = []
    seen_urls = set()
    for page in range(1, pages + 1):
        # Naukri URL format (confirmed working):
        # naukri.com/python-developer-jobs-in-gurugram-1
        kw_slug  = keyword.strip().replace(" ", "-")
        loc_slug = location.strip().replace(" ", "-")

        if loc_slug:
            url = f"https://www.naukri.com/{kw_slug}-jobs-in-{loc_slug}-{page}"
        else:
            url = f"https://www.naukri.com/{kw_slug}-jobs-{page}"

        print(f"    Scanning: {url}")
        driver.get(url)
        human_delay(3, 5)
        apply_work_mode_filters(driver)
        human_delay(2, 3)

        # Try multiple selectors — Naukri changes class names often
        found = []
        for sel in ["a.title", "a.title.fw500", ".jobTuple a.title",
                    ".cust-job-tuple a", "article a[class*='title']"]:
            found = driver.find_elements(By.CSS_SELECTOR, sel)
            if found:
                break

        # Fallback: any link that looks like a job listing
        if not found:
            found = driver.find_elements(
                By.XPATH,
                "//a[contains(@href,'job-listings') or contains(@href,'/jobs/view/')]"
            )

        new_jobs = []
        for el in found:
            href = el.get_attribute("href")
            title = (el.text or "").strip()
            if not href or "naukri.com" not in href or href in seen_urls:
                continue
            if title and any(bad in title.lower() for bad in TITLE_BLACKLIST):
                continue
            new_jobs.append({
                "url": href,
                "title": title or "Unknown",
                "search_keyword": keyword,
                "search_location": location or "All India",
            })
            seen_urls.add(href)

        jobs.extend(new_jobs)
        print(f"    Found {len(new_jobs)} jobs (page {page})")

        if not new_jobs:
            break

    return jobs


# ── Apply to a single job URL ─────────────────────────
def apply_to_job(driver, job, log: Logger):
    url = job["url"]
    if log.seen_url(url):
        print(f"  {Fore.YELLOW}[skip] Already applied{Style.RESET_ALL}")
        return "skipped"

    try:
        driver.get(url)
        human_delay(2, 4)

        # Extract job info
        title = company = location = "Unknown"
        try:
            title = driver.find_element(By.CSS_SELECTOR,
                "h1.jd-header-title, h1.jobTitle, .jd-header h1, h1"
            ).text.strip()
        except Exception:
            pass

        try:
            company = driver.find_element(By.CSS_SELECTOR,
                "a.jd-header-comp-name, .comp-name, a[class*='comp-name']"
            ).text.strip()
        except Exception:
            pass

        try:
            location = driver.find_element(By.CSS_SELECTOR,
                ".location, .loc, span[class*='loc']"
            ).text.strip()
        except Exception:
            pass

        try:
            jd_text = driver.find_element(By.TAG_NAME, "body").text
            match = skill_match(jd_text)
        except Exception:
            jd_text = ""
            match = "N/A"

        print(f"  {Fore.CYAN}>> {title} @ {company}{Style.RESET_ALL}")

        fit, fit_reason = is_preferred_job(title, jd_text, job.get("search_keyword", ""))
        if not fit:
            print(f"  {Fore.YELLOW}[skip] {fit_reason}{Style.RESET_ALL}")
            log.log(title, company, location, match, f"SKIPPED-{fit_reason}", url)
            return "skipped"

        # ── Click Apply ──────────────────────────────
        applied = False
        for xpath in [
            "//*[text()='Apply']",
            "//*[text()='Apply Now']",
            "//button[contains(.,'Apply')]",
            "//a[contains(.,'Apply')]",
            "//div[contains(@class,'apply')]//button",
            "//*[contains(@class,'apply-button')]//button",
            "//button[contains(.,'Register to apply')]",
        ]:
            try:
                btn = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, xpath))
                )
                safe_click(driver, btn)
                human_delay(2, 3)
                applied = True
                break
            except TimeoutException:
                continue

        if not applied:
            print(f"  {Fore.RED}[x] No Apply button found{Style.RESET_ALL}")
            log.log(title, company, location, match, "FAILED-no-btn", url)
            return "failed"

        # ── Post-click handling ──────────────────────
        human_delay(1, 2)
        state = complete_apply_flow(driver, url)

        if state == "already_applied":
            print(f"  {Fore.YELLOW}[=] Already applied (Naukri says so){Style.RESET_ALL}")
            log.log(title, company, location, match, "Already Applied", url)
            return "skipped"

        if state == "quota":
            print(f"{Fore.RED}[!] Daily quota exceeded. Stopping now.{Style.RESET_ALL}")
            log.log(title, company, location, match, "QUOTA EXCEEDED", url)
            return "quota"

        if state == "applied":
            print(f"  {Fore.GREEN}[OK] Applied: {title} @ {company} | {match}{Style.RESET_ALL}")
            log.log(title, company, location, match, f"APPLIED-{fit_reason}", url)
            return "applied"

        if state == "apply_flow":
            print(f"  {Fore.GREEN}[OK] Apply flow opened: {title} @ {company} | {match}{Style.RESET_ALL}")
            log.log(title, company, location, match, f"APPLY-FLOW-{fit_reason}", url)
            return "applied"

        print(f"  {Fore.YELLOW}[?] Apply clicked but no confirmation: {title} @ {company}{Style.RESET_ALL}")
        log.log(title, company, location, match, f"CLICKED-APPLY-{fit_reason}", url)
        return "failed"

    except Exception as e:
        logger.error(f"Error on {url}: {e}")
        try:
            log.log("Error", "", "", "", f"ERROR: {str(e)[:60]}", url)
        except Exception:
            pass
        return "failed"


# ── Main ─────────────────────────────────────────────
def main():
    print(f"""
{Fore.CYAN}========================================
  NAUKRI AUTO-APPLY BOT  
  Target: {MAX_TOTAL_APPLICATIONS} applications
========================================{Style.RESET_ALL}
""")

    log    = Logger()
    driver = make_driver()
    counts = {"applied": 0, "failed": 0, "skipped": 0}

    try:
        if not login(driver):
            print(f"{Fore.RED}Cannot proceed without login. Exiting.{Style.RESET_ALL}")
            return

        human_delay(3, 5)

        # Phase 1: Collect all job links
        print(f"\n{Fore.YELLOW}--- Phase 1: Collecting job links ---{Style.RESET_ALL}")
        all_jobs = []
        seen_urls = set()
        for keyword in JOB_KEYWORDS:
            for location in LOCATIONS:
                loc_label = location or "All India"
                print(f"\n  '{keyword}' in '{loc_label}'")
                jobs = collect_job_links(driver, keyword, location, MAX_PAGES_PER_SEARCH)
                new_jobs = [job for job in jobs if job["url"] not in seen_urls]
                for job in new_jobs:
                    seen_urls.add(job["url"])
                all_jobs.extend(new_jobs)
                print(f"  +{len(new_jobs)} new links | Total: {len(all_jobs)}")
                human_delay(2, 4)

        print(f"\n{Fore.GREEN}Total unique jobs found: {len(all_jobs)}{Style.RESET_ALL}")

        # Phase 2: Apply to each job
        print(f"\n{Fore.YELLOW}--- Phase 2: Applying to jobs ---{Style.RESET_ALL}\n")
        for i, job in enumerate(all_jobs):
            if counts["applied"] >= MAX_TOTAL_APPLICATIONS:
                print(f"{Fore.GREEN}Reached target of {MAX_TOTAL_APPLICATIONS} applications!{Style.RESET_ALL}")
                break

            print(
                f"[{i+1}/{len(all_jobs)}] Applied:{counts['applied']} Failed:{counts['failed']} | "
                f"{job['search_keyword']} | ",
                end=""
            )
            result = apply_to_job(driver, job, log)

            if result == "quota":
                break
            counts[result if result in counts else "failed"] += 1
            human_delay(4, 8)

    except KeyboardInterrupt:
        print(f"\n{Fore.YELLOW}Stopped by user.{Style.RESET_ALL}")
    finally:
        driver.quit()

    print(f"""
{Fore.CYAN}========================================
         SESSION COMPLETE
  Applied  : {counts['applied']}
  Failed   : {counts['failed']}
  Skipped  : {counts['skipped']}
  Log      : data/Naukri_appplication.xlsx
========================================{Style.RESET_ALL}
""")


if __name__ == "__main__":
    main()
