# 🤖 Auto Job Apply Bot — Rahul Kumar
## Naukri + LinkedIn Automation

---

## 📦 What's Inside

```
naukri_bot/
├── naukri_bot.py          ← Naukri automation (50-60 jobs/session)
├── linkedin_bot.py        ← LinkedIn Easy Apply (20 jobs/day)
├── run_all.py             ← Master runner (runs both)
├── requirements.txt       ← Python dependencies
├── .env                   ← Your credentials (EDIT THIS FIRST)
├── data/
│   ├── applications_log.xlsx      ← Naukri applications log
│   └── linkedin_applications.xlsx ← LinkedIn applications log
└── logs/                  ← Session logs with timestamps
```

---

## ⚡ Setup (One Time)

### Step 1 — Install Python dependencies
Open CMD/Terminal in this folder and run:
```bash
pip install -r requirements.txt
```

### Step 2 — Add your credentials
Open `.env` file and fill in:
```
NAUKRI_EMAIL=your_email@gmail.com
NAUKRI_PASSWORD=your_password
LINKEDIN_EMAIL=your_email@gmail.com
LINKEDIN_PASSWORD=your_password
```

### Step 3 — Customize your profile
Open `linkedin_bot.py` and update `YOUR_PROFILE`:
```python
YOUR_PROFILE = {
    "phone":      "9XXXXXXXXX",   ← Your phone number
    "expected_ctc": "300000",     ← Your expected salary
    ...
}
```

Open `naukri_bot.py` and update `YOUR_SKILLS` if needed.

---

## 🚀 Running the Bots

### Run both bots (Naukri + LinkedIn):
```bash
python run_all.py
```

### Run only Naukri (50-60 jobs):
```bash
python naukri_bot.py
# or
python run_all.py --naukri-only
```

### Run only LinkedIn (20 jobs):
```bash
python linkedin_bot.py
# or
python run_all.py --linkedin-only
```

---

## 🎯 Job Targets (Pre-configured for Rahul)

**Naukri searches for:**
- Machine Learning Engineer
- Python Developer
- Data Science
- ML Engineer Fresher
- Data Analyst
- Junior Python Developer
- AI Engineer

**In locations:** Gurugram

**LinkedIn Easy Apply for:**
- Machine Learning Engineer
- Python Developer
- Data Analyst
- Junior Data Scientist
- AI Engineer

---

## 📊 Output Logs

After each run, check the Excel files:
- `data/applications_log.xlsx` — All Naukri applications
- `data/linkedin_applications.xlsx` — All LinkedIn applications

Columns: Date | Time | Job Title | Company | Location | Skill Match | Status | URL

---

## ⚠️ Important Safety Rules

| Platform | Daily Limit | Risk |
|----------|------------|------|
| Naukri | 50-60/session | Low — Naukri tolerates automation |
| LinkedIn | MAX 20/day | HIGH — LinkedIn bans aggressively |

**DO NOT run LinkedIn bot more than once per day.**
**DO NOT change LinkedIn limit above 20 without risk.**

---

## 🔧 Troubleshooting

| Problem | Fix |
|---------|-----|
| `ChromeDriver not found` | Bot auto-downloads it. Check internet connection. |
| `Login failed` | Double-check .env credentials. Try manual login first. |
| `No jobs found` | Naukri may have changed layout — update CSS selectors in bot. |
| `CAPTCHA appeared` | Solve it manually. Bot will continue after. |
| `LinkedIn asking for OTP` | Enter OTP manually. Bot waits 30 seconds. |

---

## 📌 Notes

- The bot opens a **real Chrome window** — don't close it while running.
- Applications are saved so the bot **won't re-apply** to the same job.
- To run in background mode, set `headless=True` in `create_driver()`.
- For scheduled daily runs, use Windows Task Scheduler or cron (Linux).

---

*Built with ❤️ for Rahul Kumar | github.com/rahul-k76*
