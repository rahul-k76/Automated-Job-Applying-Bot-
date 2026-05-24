"""
╔══════════════════════════════════════════════════════════╗
║         LINKEDIN EASY APPLY BOT  — by Rahul Kumar        ║
║    Search bar navigation + Role-Fit Filter + Easy Apply  ║
║    v4 — Full multi-step Easy Apply form handling         ║
╚══════════════════════════════════════════════════════════╝

FIXES IN THIS VERSION (v4):
  - Complete multi-step Easy Apply flow with progress tracking
  - Handles all input types: text, number, tel, email, radio, checkbox, select, textarea
  - Resume upload step detection and handling
  - Voluntary disclosure / demographic question handling
  - Work authorization question handling
  - Detects "Review" page and submits correctly
  - Robust modal close on success or error
  - Better button detection priority: Submit > Review > Next > Continue

USAGE:
    1. Create .env file:
           LINKEDIN_EMAIL=your@email.com
           LINKEDIN_PASSWORD=yourpassword

    2. Install deps:
           pip install selenium webdriver-manager openpyxl python-dotenv colorama

    3. Run:
           python linkedin_bot.py
"""

import time
import random
import logging
import os
import sys
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    StaleElementReferenceException,
    WebDriverException,
    ElementClickInterceptedException,
)
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl import Workbook, load_workbook
from dotenv import load_dotenv

try:
    from colorama import Fore, Style, init
except Exception:
    class _DummyColors:
        BLACK = RED = GREEN = YELLOW = BLUE = MAGENTA = CYAN = WHITE = ""
        RESET = RESET_ALL = BRIGHT = DIM = NORMAL = ""
    Fore = Style = _DummyColors()
    def init(*args, **kwargs): return None

init(autoreset=True)
load_dotenv()

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

log_dir = Path("logs")
log_dir.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(
            log_dir / f"linkedin_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        ),
        logging.StreamHandler(),
    ],
)
logger = logging.getLogger(__name__)


# ─── Config ───────────────────────────────────────────────────────────────────
CONFIG = {
    "email":    os.getenv("LINKEDIN_EMAIL",    "your_email@gmail.com"),
    "password": os.getenv("LINKEDIN_PASSWORD", "your_password"),

    # 🎯 Each query is typed into LinkedIn's search bar
    "search_queries": [
        "Machine Learning Engineer fresher",
        "Python Developer entry level",
        "Junior Data Scientist",
        "AI Engineer fresher",
        "Data Analyst Python",
        "ML Engineer Internship",
    ],

    "location": "Gurugram, Haryana, India",
    "experience_level": ["1", "2"],   # 1=Internship, 2=Entry level

    # ⚠️ Keep <= 20 to avoid LinkedIn account flags
    "max_applications_per_day": 20,

    "excel_log": "data/linkedin_applications.xlsx",

    # Optional: path to your resume PDF for upload steps
    "resume_path": "",   # e.g. "C:/Users/Rahul/resume.pdf"
}


# ─── Role-fit filter ──────────────────────────────────────────────────────────
ROLE_FIT = {
    "required_any": [
        "python", "machine learning", "ml", "data", "ai", "nlp",
        "analyst", "engineer", "developer", "science", "scientist",
        "automation", "backend", "software",
    ],
    "blacklist_title": [
        "senior", "lead", "principal", "manager", "director", "head of",
        "vp ", "vice president", "architect", "staff engineer",
        "10+", "8+", "7+", "6+", "5 years", "6 years",
    ],
    "min_score": 1,
}

YOUR_SKILLS = [
    "python", "machine learning", "scikit", "sklearn", "nlp",
    "streamlit", "sql", "mysql", "pandas", "numpy",
    "azure", "oracle", "flask", "git", "data analysis",
    "classification", "regression", "naive bayes", "jupyter",
    "rest api", "fastapi", "opencv", "tensorflow", "keras",
]


# ─── Your profile answers ─────────────────────────────────────────────────────
YOUR_PROFILE = {
    "phone":               "xxx",     
    "city":                "Gurugram",
    "notice_period":       "0",
    "current_ctc":         "0",
    "expected_ctc":        "300000",
    "total_exp":           "0",
    "years_of_experience": "0",
    "graduation_year":     "2025",
    "willing_to_relocate": "Yes",
    "first_name":          "Rahul",
    "last_name":           "Kumar",
    "email":               os.getenv("LINKEDIN_EMAIL", "your_email@gmail.com"),
    "linkedin_url":        "",   # optional
    "website":             "",   # optional
    "cover_note": (
        "I am Rahul Kumar, a BCA graduate with hands-on experience in Python, "
        "Machine Learning (Scikit-Learn, NLP), Streamlit, and SQL. I have built "
        "production-level projects including an Email Spam Classifier. I hold Oracle AI "
        "certification and have Microsoft Azure exposure. I am eager to contribute to "
        "your team and grow as a data/ML professional."
    ),
}

# ─── Keyword → answer map for dynamic form fields ─────────────────────────────
# These are matched against the label text of each field (lowercase)
FIELD_ANSWER_MAP = {
    # Contact / personal
    "phone":           YOUR_PROFILE["phone"],
    "mobile":          YOUR_PROFILE["phone"],
    "contact number":  YOUR_PROFILE["phone"],
    "first name":      YOUR_PROFILE["first_name"],
    "last name":       YOUR_PROFILE["last_name"],
    "full name":       f"{YOUR_PROFILE['first_name']} {YOUR_PROFILE['last_name']}",
    "email":           YOUR_PROFILE["email"],
    "city":            YOUR_PROFILE["city"],
    "location":        YOUR_PROFILE["city"],
    "linkedin":        YOUR_PROFILE["linkedin_url"],
    "website":         YOUR_PROFILE["website"],
    "portfolio":       YOUR_PROFILE["website"],

    # Experience / compensation
    "years of experience": YOUR_PROFILE["years_of_experience"],
    "total experience":    YOUR_PROFILE["total_exp"],
    "experience":          YOUR_PROFILE["years_of_experience"],
    "notice period":       YOUR_PROFILE["notice_period"],
    "notice":              YOUR_PROFILE["notice_period"],
    "current ctc":         YOUR_PROFILE["current_ctc"],
    "current salary":      YOUR_PROFILE["current_ctc"],
    "expected ctc":        YOUR_PROFILE["expected_ctc"],
    "expected salary":     YOUR_PROFILE["expected_ctc"],
    "salary":              YOUR_PROFILE["expected_ctc"],
    "compensation":        YOUR_PROFILE["expected_ctc"],

    # Education
    "graduation":      YOUR_PROFILE["graduation_year"],
    "passing year":    YOUR_PROFILE["graduation_year"],
    "batch":           YOUR_PROFILE["graduation_year"],
    "cgpa":            "8.5",
    "percentage":      "75",

    # Misc
    "willing to relocate": "Yes",
    "relocate":            "Yes",
    "work authorization":  "Yes",
    "authorized":          "Yes",
    "sponsorship":         "No",
    "require sponsorship": "No",
    "cover":               YOUR_PROFILE["cover_note"],
    "cover letter":        YOUR_PROFILE["cover_note"],
}

# Dropdown preference order (first match wins)
DROPDOWN_PREFERENCES = [
    "Yes", "Immediate", "0 - 1 year", "0", "1", "Fresher",
    "Entry Level", "Bachelor", "No", "Male", "Female",
    "Decline to self identify", "I don't wish to answer",
]

# Radio / checkbox labels to auto-select
RADIO_YES_KEYWORDS   = ["yes", "agree", "willing", "authorized", "immediately", "fresher"]
RADIO_NO_KEYWORDS    = ["no", "require sponsorship", "not require"]


# ══════════════════════════════════════════════════════════════════════════════
#  DRIVER SETUP
# ══════════════════════════════════════════════════════════════════════════════
def create_driver() -> webdriver.Chrome:
    options = Options()
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    options.add_argument("--disable-notifications")
    options.add_argument("--start-maximized")
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    chromedriver_path = os.getenv("CHROMEDRIVER_PATH")
    if chromedriver_path and Path(chromedriver_path).exists():
        service = Service(chromedriver_path)
    else:
        service = Service(ChromeDriverManager().install())
    driver  = webdriver.Chrome(service=service, options=options)
    driver.execute_script(
        "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})"
    )
    return driver


# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════════════════════════════════════
def human_delay(lo=2.0, hi=5.0):
    time.sleep(random.uniform(lo, hi))


def wait_for(driver, by, selector, timeout=12):
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((by, selector))
    )


def wait_for_presence(driver, by, selector, timeout=12):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((by, selector))
    )


def find_first_available(driver, selectors, timeout=12, clickable=False):
    """Return the first element found from a list of selectors."""
    condition = (
        EC.element_to_be_clickable if clickable else EC.presence_of_element_located
    )
    end_time = time.time() + timeout

    while time.time() < end_time:
        for by, selector in selectors:
            try:
                return WebDriverWait(driver, 1).until(condition((by, selector)))
            except TimeoutException:
                continue
            except Exception:
                continue
        time.sleep(0.2)

    raise TimeoutException(f"Could not find any selector from: {selectors}")


def safe_click(driver, el):
    """Scroll into view first, then click. Falls back to JS click."""
    try:
        driver.execute_script(
            "arguments[0].scrollIntoView({block:'center', inline:'nearest'});", el
        )
        time.sleep(random.uniform(0.3, 0.6))
        el.click()
    except (ElementClickInterceptedException, Exception):
        try:
            driver.execute_script("arguments[0].click();", el)
        except Exception as e:
            logger.warning(f"safe_click failed: {e}")


def get_label_for(driver, element) -> str:
    """Try to find the label text associated with an input element."""
    label_text = ""
    try:
        eid = element.get_attribute("id")
        if eid:
            label_text = driver.find_element(
                By.XPATH, f'//label[@for="{eid}"]'
            ).text.lower()
            return label_text
    except Exception:
        pass
    # Try aria-label / placeholder
    for attr in ["aria-label", "placeholder", "name"]:
        val = element.get_attribute(attr)
        if val:
            return val.lower()
    # Try closest ancestor label text
    try:
        label_text = element.find_element(
            By.XPATH, "./ancestor::label"
        ).text.lower()
    except Exception:
        pass
    return label_text


def match_profile_value(label: str) -> str | None:
    """Return the best answer for a form field based on its label."""
    label = label.lower().strip()
    for key, value in FIELD_ANSWER_MAP.items():
        if key in label:
            return value
    return None


def element_text_exists(driver, text: str, timeout=4) -> bool:
    try:
        WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located(
                (By.XPATH, f'//*[contains(translate(text(),"ABCDEFGHIJKLMNOPQRSTUVWXYZ","abcdefghijklmnopqrstuvwxyz"),"{text.lower()}")]')
            )
        )
        return True
    except TimeoutException:
        return False


def is_session_alive(driver) -> bool:
    try:
        _ = driver.current_url
        return True
    except WebDriverException:
        return False


def close_modal(driver):
    """Attempt to close/dismiss the Easy Apply modal."""
    for xpath in [
        '//button[@aria-label="Dismiss"]',
        '//button[@aria-label="Cancel"]',
        '//button[contains(.,"Discard")]',
        '//button[contains(.,"Cancel")]',
    ]:
        try:
            btn = driver.find_element(By.XPATH, xpath)
            safe_click(driver, btn)
            human_delay(1, 1.5)
            return
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════════════
#  ROLE-FIT SCORER
# ══════════════════════════════════════════════════════════════════════════════
def is_role_fit(job_title: str, job_description: str) -> tuple:
    title_lower = job_title.lower()
    desc_lower  = job_description.lower()
    combined    = title_lower + " " + desc_lower

    for bad in ROLE_FIT["blacklist_title"]:
        if bad in title_lower:
            return False, 0, f"Blacklisted title keyword: '{bad}'"

    if not any(kw in combined for kw in ROLE_FIT["required_any"]):
        return False, 0, "No required keyword found in title/description"

    score = sum(1 for skill in YOUR_SKILLS if skill in desc_lower)
    if score < ROLE_FIT["min_score"]:
        return False, score, f"Skill score too low ({score}/{ROLE_FIT['min_score']})"

    return True, score, f"Role fit (score={score})"


# ══════════════════════════════════════════════════════════════════════════════
#  EXCEL LOGGER
# ══════════════════════════════════════════════════════════════════════════════
class AppLogger:
    HEADERS = [
        "Date", "Time", "Job Title", "Company", "Location",
        "Status", "Fit Score", "Job ID", "Platform", "Job URL", "Notes",
    ]

    def __init__(self, filepath):
        self.fp = Path(filepath)
        self.fp.parent.mkdir(exist_ok=True)

        if self.fp.exists():
            self.wb = load_workbook(self.fp)
            self.ws = self.wb.active
        else:
            self.wb = Workbook()
            self.ws = self.wb.active
            self.ws.append(self.HEADERS)
            self.wb.save(self.fp)

        self._ensure_headers()
        self.applied_ids = set(
            row[7]
            for row in self.ws.iter_rows(min_row=2, values_only=True)
            if row[7]
        )

    def _ensure_headers(self):
        current = [
            self.ws.cell(row=1, column=i).value
            for i in range(1, len(self.HEADERS) + 1)
        ]
        if current != self.HEADERS:
            for i, h in enumerate(self.HEADERS, 1):
                self.ws.cell(row=1, column=i, value=h)
            self.wb.save(self.fp)

    def log(self, title, company, location, status, fit_score, job_id, job_url="", notes=""):
        now = datetime.now()
        self.ws.append([
            now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S"),
            title, company, location,
            status, fit_score, job_id,
            "LinkedIn", job_url, notes,
        ])
        self.wb.save(self.fp)
        self.applied_ids.add(job_id)

    def already_applied(self, job_id) -> bool:
        return job_id in self.applied_ids

    @property
    def count(self):
        return self.ws.max_row - 1


# ══════════════════════════════════════════════════════════════════════════════
#  LINKEDIN BOT
# ══════════════════════════════════════════════════════════════════════════════
class LinkedInBot:
    def __init__(self, driver, app_logger: AppLogger):
        self.driver  = driver
        self.log     = app_logger
        self.applied = 0
        self.skipped = 0
        self.failed  = 0

    # ── Login ──────────────────────────────────────────────────────────────
    def login(self) -> bool:
        print(f"{Fore.YELLOW}Logging into LinkedIn...{Style.RESET_ALL}")
        self.driver.get("https://www.linkedin.com/login")
        try:
            if "feed" in self.driver.current_url or "mynetwork" in self.driver.current_url:
                print(f"{Fore.GREEN}Already logged in.{Style.RESET_ALL}")
                return True

            email_input = find_first_available(
                self.driver,
                [
                    (By.ID, "username"),
                    (By.NAME, "session_key"),
                    (By.CSS_SELECTOR, 'input[autocomplete="username"]'),
                    (By.CSS_SELECTOR, 'input[name="session_key"]'),
                    (By.CSS_SELECTOR, 'input[type="email"]'),
                ],
                timeout=20,
            )
            email_input.clear()
            email_input.send_keys(CONFIG["email"])
            human_delay(0.5, 1)

            password_input = find_first_available(
                self.driver,
                [
                    (By.ID, "password"),
                    (By.NAME, "session_password"),
                    (By.CSS_SELECTOR, 'input[autocomplete="current-password"]'),
                    (By.CSS_SELECTOR, 'input[name="session_password"]'),
                    (By.CSS_SELECTOR, 'input[type="password"]'),
                ],
                timeout=20,
            )
            password_input.clear()
            password_input.send_keys(CONFIG["password"])
            human_delay(0.5, 1)

            submit_btn = find_first_available(
                self.driver,
                [
                    (By.XPATH, '//button[@type="submit"]'),
                    (By.XPATH, '//button[contains(.,"Sign in")]'),
                    (By.CSS_SELECTOR, 'button[data-litms-control-urn*="login-submit"]'),
                ],
                timeout=10,
                clickable=True,
            )
            safe_click(self.driver, submit_btn)

            WebDriverWait(self.driver, 15).until(
                lambda d: (
                    "feed" in d.current_url
                    or "mynetwork" in d.current_url
                    or "checkpoint" in d.current_url
                    or "challenge" in d.current_url
                    or "login" not in d.current_url
                )
            )

            if "feed" in self.driver.current_url or "mynetwork" in self.driver.current_url:
                print(f"{Fore.GREEN}Login successful!{Style.RESET_ALL}")
                return True
            if "checkpoint" in self.driver.current_url or "challenge" in self.driver.current_url:
                logger.warning("LinkedIn asked for verification after sign-in.")
                print(
                    f"{Fore.YELLOW}LinkedIn opened a verification step. Complete it manually, then rerun.{Style.RESET_ALL}"
                )
                return False
            print(f"{Fore.RED}Login failed. Check credentials in .env{Style.RESET_ALL}")
            return False
        except Exception as e:
            logger.error(f"Login error: {e}")
            return False

    # ── Search via Search Bar ──────────────────────────────────────────────
    def search_jobs_via_searchbar(self, query: str) -> bool:
        print(f"\n{Fore.CYAN}Searching: '{query}'{Style.RESET_ALL}")
        try:
            search_bar = wait_for(
                self.driver,
                By.XPATH,
                '//input[contains(@placeholder,"Search") or @role="combobox"]',
                timeout=8,
            )
            search_bar.clear()
            human_delay(0.3, 0.7)

            for char in query:
                search_bar.send_keys(char)
                time.sleep(random.uniform(0.03, 0.12))

            human_delay(0.8, 1.5)
            search_bar.send_keys(Keys.RETURN)
            human_delay(2, 3)

            # Click "Jobs" tab
            try:
                jobs_tab = wait_for(
                    self.driver,
                    By.XPATH,
                    '//button[text()="Jobs"] | //a[text()="Jobs"] | '
                    '//li//button[contains(.,"Jobs")]',
                    timeout=6,
                )
                safe_click(self.driver, jobs_tab)
                human_delay(2, 3)
            except TimeoutException:
                logger.warning("Jobs tab not found — falling back to URL")
                self.driver.get(
                    f"https://www.linkedin.com/jobs/search/"
                    f"?keywords={quote_plus(query)}"
                    f"&location={quote_plus(CONFIG['location'])}"
                    f"&f_AL=true"
                    f"&f_E={'%2C'.join(CONFIG['experience_level'])}"
                    f"&sortBy=DD"
                )
                human_delay(3, 4)

            self._apply_easy_apply_filter()
            self._apply_location_filter()
            return True

        except Exception as e:
            logger.error(f"Search bar error: {e}")
            return False

    def _apply_easy_apply_filter(self):
        try:
            btn = WebDriverWait(self.driver, 5).until(
                EC.element_to_be_clickable((
                    By.XPATH,
                    '//button[contains(.,"Easy Apply")] | //label[contains(.,"Easy Apply")]',
                ))
            )
            aria         = btn.get_attribute("aria-pressed") or ""
            aria_checked = btn.get_attribute("aria-checked") or ""
            if aria.lower() != "true" and aria_checked.lower() != "true":
                safe_click(self.driver, btn)
                human_delay(1.5, 2.5)
                print(f"  {Fore.GREEN}Easy Apply filter applied{Style.RESET_ALL}")
        except TimeoutException:
            pass

    def _apply_location_filter(self):
        try:
            loc = WebDriverWait(self.driver, 4).until(
                EC.presence_of_element_located((
                    By.XPATH,
                    '//input[@aria-label="City, state, or zip code" '
                    'or contains(@id,"location")]',
                ))
            )
            current = loc.get_attribute("value") or ""
            if CONFIG["location"].lower() not in current.lower():
                loc.clear()
                human_delay(0.3, 0.6)
                loc.send_keys(CONFIG["location"])
                human_delay(0.8, 1.2)
                try:
                    suggestion = wait_for(
                        self.driver,
                        By.XPATH,
                        '//div[@role="option"] | //li[@role="option"]',
                        timeout=4,
                    )
                    safe_click(self.driver, suggestion)
                    human_delay(1, 2)
                except TimeoutException:
                    loc.send_keys(Keys.RETURN)
                    human_delay(1, 2)
        except TimeoutException:
            pass

    # ── Get Job Description ────────────────────────────────────────────────
    def get_job_description(self) -> str:
        try:
            el = WebDriverWait(self.driver, 6).until(
                EC.presence_of_element_located((
                    By.CSS_SELECTOR,
                    ".job-view-layout, .jobs-description, "
                    ".jobs-description-content__text, "
                    ".description__text, article.jobs-description",
                ))
            )
            return el.text.lower()
        except TimeoutException:
            return ""

    # ── Extract card data by index ─────────────────────────────────────────
    def extract_card_data(self, index: int) -> dict:
        data = {
            "title":   "Unknown",
            "company": "Unknown",
            "location":"Unknown",
            "job_id":  str(random.randint(100000, 999999)),
            "job_url": "",
            "element": None,
        }
        try:
            cards = self.driver.find_elements(
                By.CSS_SELECTOR,
                ".job-card-container, .jobs-search-results__list-item",
            )
            if index >= len(cards):
                return data

            card          = cards[index]
            data["element"] = card

            try:
                title_el      = card.find_element(
                    By.CSS_SELECTOR,
                    ".job-card-list__title, a.job-card-list__title, "
                    ".job-card-container__link",
                )
                data["title"]   = title_el.text.strip()
                data["job_url"] = title_el.get_attribute("href") or ""
                if "/jobs/view/" in data["job_url"]:
                    data["job_id"] = data["job_url"].split("/jobs/view/")[-1].split("/")[0]
                else:
                    data["job_id"] = str(hash(data["title"]))
            except StaleElementReferenceException:
                data["element"] = None
                return data
            except Exception:
                pass

            try:
                data["company"] = card.find_element(
                    By.CSS_SELECTOR,
                    ".job-card-container__company-name, "
                    ".artdeco-entity-lockup__subtitle",
                ).text.strip()
            except Exception:
                pass

            try:
                data["location"] = card.find_element(
                    By.CSS_SELECTOR,
                    ".job-card-container__metadata-item",
                ).text.strip()
            except Exception:
                pass

        except StaleElementReferenceException:
            logger.warning(f"Stale card list at index {index}")
            data["element"] = None
        except Exception as e:
            logger.warning(f"extract_card_data error [{index}]: {e}")

        return data

    # ══════════════════════════════════════════════════════════════════════
    #  EASY APPLY FORM — STEP FILLERS
    # ══════════════════════════════════════════════════════════════════════

    def _fill_text_inputs(self):
        """Fill all visible text / number / email / tel inputs on current step."""
        selectors = "input[type='text'], input[type='tel'], input[type='number'], input[type='email']"
        for inp in self.driver.find_elements(By.CSS_SELECTOR, selectors):
            try:
                if not inp.is_displayed() or not inp.is_enabled():
                    continue

                # Skip already-filled inputs unless they look wrong
                current_val = inp.get_attribute("value") or ""
                if current_val.strip():
                    continue

                label = get_label_for(self.driver, inp)
                value = match_profile_value(label)

                if value:
                    safe_click(self.driver, inp)
                    inp.clear()
                    inp.send_keys(str(value))
                    human_delay(0.2, 0.5)
                else:
                    # Fallback: if the field says "year" fill graduation year
                    if "year" in label:
                        safe_click(self.driver, inp)
                        inp.clear()
                        inp.send_keys(YOUR_PROFILE["graduation_year"])
                        human_delay(0.2, 0.4)
                    elif any(k in label for k in ["number", "count", "amount"]):
                        safe_click(self.driver, inp)
                        inp.clear()
                        inp.send_keys("0")
                        human_delay(0.2, 0.4)

            except StaleElementReferenceException:
                continue
            except Exception as e:
                logger.debug(f"_fill_text_inputs error: {e}")

    def _fill_textareas(self):
        """Fill textareas (cover letter, additional info, etc.)."""
        for ta in self.driver.find_elements(By.TAG_NAME, "textarea"):
            try:
                if not ta.is_displayed() or not ta.is_enabled():
                    continue
                current_val = ta.get_attribute("value") or ""
                if current_val.strip():
                    continue
                label = get_label_for(self.driver, ta)
                value = match_profile_value(label) or YOUR_PROFILE["cover_note"]
                safe_click(self.driver, ta)
                ta.clear()
                ta.send_keys(value)
                human_delay(0.3, 0.7)
            except StaleElementReferenceException:
                continue
            except Exception as e:
                logger.debug(f"_fill_textareas error: {e}")

    def _fill_selects(self):
        """Handle all <select> dropdowns on the current step."""
        for sel_el in self.driver.find_elements(By.TAG_NAME, "select"):
            try:
                if not sel_el.is_displayed() or not sel_el.is_enabled():
                    continue
                sel  = Select(sel_el)
                opts = [o.text.strip() for o in sel.options if o.text.strip()]

                # Check label for smarter answer
                label = get_label_for(self.driver, sel_el)
                value = match_profile_value(label)

                chosen = False
                if value:
                    for opt in opts:
                        if str(value).lower() in opt.lower():
                            sel.select_by_visible_text(opt)
                            chosen = True
                            break

                if not chosen:
                    for pref in DROPDOWN_PREFERENCES:
                        if pref in opts:
                            sel.select_by_visible_text(pref)
                            chosen = True
                            break

                if not chosen and len(opts) > 1:
                    # Skip placeholder "Select an option"
                    sel.select_by_index(1)

                human_delay(0.2, 0.5)
            except StaleElementReferenceException:
                continue
            except Exception as e:
                logger.debug(f"_fill_selects error: {e}")

    def _fill_radios(self):
        """Handle radio buttons on the current step."""
        radio_groups: dict[str, list] = {}

        for radio in self.driver.find_elements(By.XPATH, '//input[@type="radio"]'):
            try:
                if not radio.is_displayed():
                    continue
                name = radio.get_attribute("name") or radio.get_attribute("id") or "unnamed"
                radio_groups.setdefault(name, []).append(radio)
            except Exception:
                continue

        for group_name, radios in radio_groups.items():
            try:
                # If one is already selected, skip
                if any(r.is_selected() for r in radios):
                    continue

                selected = False
                for radio in radios:
                    try:
                        rid   = radio.get_attribute("id") or ""
                        label = ""
                        if rid:
                            try:
                                label = self.driver.find_element(
                                    By.XPATH, f'//label[@for="{rid}"]'
                                ).text.lower()
                            except Exception:
                                pass

                        if not label:
                            label = get_label_for(self.driver, radio)

                        # Prefer "yes" style answers
                        if any(kw in label for kw in RADIO_YES_KEYWORDS):
                            safe_click(self.driver, radio)
                            selected = True
                            human_delay(0.2, 0.4)
                            break
                    except StaleElementReferenceException:
                        break
                    except Exception:
                        continue

                # If nothing matched "yes", pick the first option
                if not selected and radios:
                    try:
                        safe_click(self.driver, radios[0])
                        human_delay(0.2, 0.4)
                    except Exception:
                        pass

            except Exception as e:
                logger.debug(f"_fill_radios group error: {e}")

    def _fill_checkboxes(self):
        """Check any unchecked required checkboxes (e.g. agreements)."""
        for cb in self.driver.find_elements(By.XPATH, '//input[@type="checkbox"]'):
            try:
                if not cb.is_displayed():
                    continue
                if cb.is_selected():
                    continue
                label = get_label_for(self.driver, cb).lower()
                # Only auto-check obvious consent / agreement boxes
                if any(k in label for k in ["agree", "consent", "confirm", "accept", "terms"]):
                    safe_click(self.driver, cb)
                    human_delay(0.2, 0.4)
            except StaleElementReferenceException:
                continue
            except Exception:
                pass

    def _handle_resume_upload(self):
        """If a resume upload input exists and a path is configured, upload it."""
        if not CONFIG.get("resume_path"):
            return
        resume_path = Path(CONFIG["resume_path"])
        if not resume_path.exists():
            logger.warning(f"Resume path not found: {resume_path}")
            return
        try:
            upload_input = self.driver.find_element(
                By.XPATH, '//input[@type="file"]'
            )
            upload_input.send_keys(str(resume_path.resolve()))
            human_delay(2, 3)
            print(f"  {Fore.GREEN}Resume uploaded: {resume_path.name}{Style.RESET_ALL}")
        except NoSuchElementException:
            pass
        except Exception as e:
            logger.debug(f"Resume upload error: {e}")

    def _get_current_step_title(self) -> str:
        """Try to read the modal's current step heading."""
        for sel in [
            "h3.t-16.t-bold.t-black",
            ".jobs-easy-apply-modal__content h3",
            "h3[data-test-modal-header]",
            "h3",
        ]:
            try:
                el = self.driver.find_element(By.CSS_SELECTOR, sel)
                txt = el.text.strip()
                if txt:
                    return txt
            except Exception:
                continue
        return ""

    def _is_application_submitted(self) -> bool:
        """Return True if we've detected a submission success signal."""
        success_phrases = [
            "application was sent",
            "your application was submitted",
            "applied to",
            "application submitted",
        ]
        page_src = self.driver.page_source.lower()
        return any(phrase in page_src for phrase in success_phrases)

    def _click_next_or_submit(self) -> str:
        """
        Find and click the most advanced available action button.
        Returns: 'submitted' | 'next' | 'review' | 'none'
        Priority: Submit application > Review > Next > Continue
        """
        # Priority order: most final first
        buttons_priority = [
            ("Submit application", "submitted"),
            ("Submit Application", "submitted"),
            ("Review your application", "review"),
            ("Review",               "review"),
            ("Next",                 "next"),
            ("Continue",             "next"),
            ("Save and continue",    "next"),
        ]

        for btn_text, action in buttons_priority:
            try:
                btn = self.driver.find_element(
                    By.XPATH,
                    f'//button[normalize-space(.)="{btn_text}"] | '
                    f'//button[contains(.,"{btn_text}")]',
                )
                if btn.is_displayed() and btn.is_enabled():
                    print(
                        f"  {Fore.BLUE}  → Clicking: [{btn_text}]{Style.RESET_ALL}",
                        flush=True,
                    )
                    safe_click(self.driver, btn)
                    return action
            except NoSuchElementException:
                continue
            except StaleElementReferenceException:
                continue
            except Exception as e:
                logger.debug(f"_click_next_or_submit error for '{btn_text}': {e}")
                continue

        return "none"

    # ── Main Easy Apply handler ────────────────────────────────────────────
    def fill_easy_apply_form(self) -> bool:
        """
        Drives the entire multi-step Easy Apply modal from open to Submit.
        Returns True if application was successfully submitted.
        """
        MAX_STEPS = 12
        step      = 0

        print(f"  {Fore.CYAN}  Starting Easy Apply form...{Style.RESET_ALL}")

        while step < MAX_STEPS:
            step += 1
            human_delay(1.5, 2.5)

            # Check if already submitted
            if self._is_application_submitted():
                print(f"  {Fore.GREEN}  ✓ Application submitted! (detected on step {step}){Style.RESET_ALL}")
                return True

            # Read step heading for logging
            step_title = self._get_current_step_title()
            print(
                f"  {Fore.YELLOW}  Step {step}: {step_title or '(unknown step)'}{Style.RESET_ALL}"
            )

            # ── Fill all field types on this step ──────────────────────────
            self._handle_resume_upload()
            self._fill_text_inputs()
            self._fill_textareas()
            self._fill_selects()
            self._fill_radios()
            self._fill_checkboxes()

            human_delay(0.8, 1.5)

            # ── Navigate to next step ──────────────────────────────────────
            action = self._click_next_or_submit()

            if action == "submitted":
                human_delay(2, 3)
                # Double-check with page content
                if self._is_application_submitted():
                    print(f"  {Fore.GREEN}  ✓ Application submitted successfully!{Style.RESET_ALL}")
                    return True
                # Sometimes LinkedIn shows a "Done" confirmation screen
                if element_text_exists(self.driver, "done", timeout=3):
                    print(f"  {Fore.GREEN}  ✓ Got 'Done' confirmation.{Style.RESET_ALL}")
                    return True
                # If submit button was clicked but no confirmation yet, keep looping
                logger.info("  Submit clicked but no confirmation — continuing loop")
                continue

            elif action == "review":
                # "Review" step — fill any remaining fields then submit
                human_delay(2, 3)
                print(f"  {Fore.CYAN}  On Review step — checking for final submission{Style.RESET_ALL}")
                # On the review page, just look for Submit button
                for _ in range(3):
                    human_delay(1.5, 2)
                    result = self._click_next_or_submit()
                    if result == "submitted":
                        human_delay(2, 3)
                        if self._is_application_submitted():
                            print(f"  {Fore.GREEN}  ✓ Submitted after review!{Style.RESET_ALL}")
                            return True
                    elif result == "none":
                        # No button found; might have already submitted
                        if self._is_application_submitted():
                            return True
                        break
                continue

            elif action == "next":
                # Normal step progression — keep looping
                continue

            elif action == "none":
                # No navigable button found — check if submitted or stuck
                human_delay(2, 3)
                if self._is_application_submitted():
                    print(f"  {Fore.GREEN}  ✓ Submitted (no button but confirmed){Style.RESET_ALL}")
                    return True

                # Try to find any primary / submit-type button as last resort
                try:
                    fallback = self.driver.find_element(
                        By.XPATH,
                        '//button[contains(@class,"artdeco-button--primary")]',
                    )
                    if fallback.is_displayed() and fallback.is_enabled():
                        btn_text = fallback.text.strip()
                        print(
                            f"  {Fore.YELLOW}  Fallback button: [{btn_text}]{Style.RESET_ALL}"
                        )
                        safe_click(self.driver, fallback)
                        human_delay(2, 3)
                        if self._is_application_submitted():
                            return True
                        continue
                except Exception:
                    pass

                logger.warning(f"  No action button on step {step} — aborting form")
                return False

        logger.warning(f"  Exceeded MAX_STEPS ({MAX_STEPS}) — form not completed")
        return False

    # ── Apply to One Job ───────────────────────────────────────────────────
    def apply_to_job(self, card_data: dict) -> bool:
        job_title = card_data["title"]
        company   = card_data["company"]
        location  = card_data["location"]
        job_id    = card_data["job_id"]
        job_url   = card_data["job_url"]
        card_el   = card_data["element"]

        if card_el is None:
            return False

        try:
            print(
                f"\n  {Fore.CYAN}-> [{job_title}] @ {company} | {location}{Style.RESET_ALL}",
                flush=True,
            )

            if self.log.already_applied(job_id):
                print(f"  {Fore.YELLOW}Already applied — skipping{Style.RESET_ALL}")
                self.skipped += 1
                return False

            for bad in ROLE_FIT["blacklist_title"]:
                if bad in job_title.lower():
                    print(f"  {Fore.YELLOW}Blacklisted ('{bad}') — skipping{Style.RESET_ALL}")
                    self.log.log(
                        job_title, company, location,
                        "Blacklisted", 0, job_id, job_url,
                        notes=f"Title blacklisted: '{bad}'",
                    )
                    self.skipped += 1
                    return False

            safe_click(self.driver, card_el)
            human_delay(2, 3)

            description        = self.get_job_description()
            fit, score, reason = is_role_fit(job_title, description)

            if not fit:
                print(f"  {Fore.YELLOW}Role-fit failed ({reason}) — skipping{Style.RESET_ALL}")
                self.log.log(
                    job_title, company, location,
                    "Not Fit", score, job_id, job_url,
                    notes=reason,
                )
                self.skipped += 1
                return False

            print(f"  {Fore.GREEN}Role-fit passed! {reason}{Style.RESET_ALL}")

            try:
                easy_apply_btn = wait_for(
                    self.driver,
                    By.XPATH,
                    '//button[contains(@class,"jobs-apply-button") '
                    'and contains(.,"Easy Apply")]',
                    timeout=6,
                )
            except TimeoutException:
                print(f"  {Fore.YELLOW}No Easy Apply button — skipping{Style.RESET_ALL}")
                self.log.log(
                    job_title, company, location,
                    "No Easy Apply", score, job_id, job_url,
                    notes="No Easy Apply button found",
                )
                self.skipped += 1
                return False

            print(
                f"  {Fore.BLUE}Opening Easy Apply modal: {job_title} @ {company}{Style.RESET_ALL}",
                flush=True,
            )
            safe_click(self.driver, easy_apply_btn)
            human_delay(2, 3)

            # ── Run the full multi-step form ───────────────────────────────
            success = self.fill_easy_apply_form()

            # Always clean up modal afterward
            close_modal(self.driver)
            human_delay(1, 2)

            status = "Applied" if success else "Form Error"
            color  = Fore.GREEN if success else Fore.RED
            print(f"  {color}{status}: {job_title} @ {company}{Style.RESET_ALL}")
            self.log.log(
                job_title, company, location,
                status, score, job_id, job_url,
                notes=reason,
            )

            if success:
                self.applied += 1
            else:
                self.failed += 1

            return success

        except StaleElementReferenceException:
            logger.warning(f"Stale element during apply for '{job_title}' — skipping")
            close_modal(self.driver)
            self.failed += 1
            return False
        except Exception as e:
            logger.error(f"Error on '{job_title}': {e}")
            close_modal(self.driver)
            self.log.log(
                job_title, company, location,
                "Error", 0, job_id, job_url,
                notes=str(e)[:300],
            )
            self.failed += 1
            return False

    # ── Main run loop ──────────────────────────────────────────────────────
    def run(self):
        print(
            f"\n{Fore.BLUE}"
            "╔══════════════════════════════════════════════════════════╗\n"
            "║      LINKEDIN EASY APPLY BOT  —  Rahul Kumar            ║\n"
            "║      Search bar + Role-fit filter + Full form handler   ║\n"
            f"║      Daily cap: {CONFIG['max_applications_per_day']} jobs"
            "                                 ║\n"
            f"╚══════════════════════════════════════════════════════════╝{Style.RESET_ALL}"
        )

        if not self.login():
            return

        for query in CONFIG["search_queries"]:
            if self.applied >= CONFIG["max_applications_per_day"]:
                print(
                    f"\n{Fore.YELLOW}Daily limit reached "
                    f"({CONFIG['max_applications_per_day']}). Stopping.{Style.RESET_ALL}"
                )
                break

            if not self.search_jobs_via_searchbar(query):
                logger.warning(f"Could not load results for: {query}")
                continue

            page = 1
            while self.applied < CONFIG["max_applications_per_day"]:

                all_cards = self.driver.find_elements(
                    By.CSS_SELECTOR,
                    ".job-card-container, .jobs-search-results__list-item",
                )
                if not all_cards:
                    print(f"  {Fore.YELLOW}No job cards on page {page}.{Style.RESET_ALL}")
                    break

                total = len(all_cards)
                print(f"\n  {Fore.CYAN}Page {page}: {total} jobs found{Style.RESET_ALL}")

                for i in range(total):
                    if self.applied >= CONFIG["max_applications_per_day"]:
                        break

                    if not is_session_alive(self.driver):
                        logger.error("WebDriver session died — stopping.")
                        return

                    card_data = self.extract_card_data(i)
                    if card_data["element"] is None:
                        logger.warning(f"Skipping card index {i} (stale/missing)")
                        continue

                    self.apply_to_job(card_data)
                    human_delay(4, 8)

                # Next page
                try:
                    next_btn = self.driver.find_element(
                        By.XPATH,
                        '//button[@aria-label="View next page"] | '
                        '//button[contains(@aria-label,"Next")]',
                    )
                    safe_click(self.driver, next_btn)
                    page += 1
                    human_delay(3, 5)
                except NoSuchElementException:
                    print(f"  No more pages for '{query}'.")
                    break

            human_delay(8, 15)

        # Summary
        print(
            f"\n{Fore.BLUE}"
            "╔══════════════════════════════════════╗\n"
            "║       LINKEDIN SESSION SUMMARY       ║\n"
            "╠══════════════════════════════════════╣\n"
            f"║  Applied  : {str(self.applied).ljust(26)}║\n"
            f"║  Failed   : {str(self.failed).ljust(26)}║\n"
            f"║  Skipped  : {str(self.skipped).ljust(26)}║\n"
            f"╚══════════════════════════════════════╝{Style.RESET_ALL}"
        )


# ══════════════════════════════════════════════════════════════════════════════
def main():
    app_logger = AppLogger(CONFIG["excel_log"])
    driver     = create_driver()
    try:
        bot = LinkedInBot(driver, app_logger)
        bot.run()
    except KeyboardInterrupt:
        print(f"\n{Fore.YELLOW}Stopped by user.{Style.RESET_ALL}")
    finally:
        driver.quit()
        print(f"{Fore.GREEN}Done. Log saved: data/linkedin_applications.xlsx{Style.RESET_ALL}")


if __name__ == "__main__":
    main()
