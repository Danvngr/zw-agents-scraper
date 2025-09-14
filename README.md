# Zillow Agents Scraper (Educational Demo)

This project demonstrates how to use [Playwright](https://playwright.dev/python/) with Python to scrape basic contact information (name, email, phone, brokerage, profile link) of real estate agents from [Zillow Professionals](https://www.zillow.com/professionals/).

⚠️ **Disclaimer**  
This code is provided **for educational and demonstration purposes only**.  
Zillow's Terms of Service prohibit automated scraping and crawling of their website.  
Running this scraper against Zillow may violate their ToS and/or applicable law.  
By using this code you take **full responsibility** for your actions.  
The author is **not affiliated** with Zillow and provides no warranty of any kind.  

If you need Zillow data, use their official APIs or other authorized services.

---

## ✨ Features
- Exports to **CSV** and **XLSX** (with styled table + profile hyperlink).
- **Resume support**:
  - `--state` remembers the last listing page scraped.
  - `--resume` avoids re-processing already visited profiles.
- **Slow & human-like behavior**: waits, scrolling, randomized pauses.
- **Headful mode** (open browser window) to allow manual CAPTCHA solving.
- **Automatic stop** after 120 minutes runtime (safety limit).
- Supports direct navigation with `?page=N` for stable pagination.

---

## 📦 Requirements (for development)
- Python 3.10+  
- Virtual environment recommended:  

```bash
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python -m playwright install
```

Dependencies include:
- `playwright`
- `openpyxl`

---

## ▶️ Running from source
Example:
```bash
python zillow_agents_scraper.py "https://www.zillow.com/professionals/real-estate-agent-reviews/hernando-fl/" ^
  --out agents.csv ^
  --out-xlsx agents.xlsx ^
  --state state.json ^
  --resume visited.txt ^
  --headful
```

- First run: starts from page 1 and creates `state.json` + `visited.txt`.
- Subsequent runs: resumes from the last completed page and skips already-visited agents.
- To restart from scratch: delete `state.json`, `visited.txt`, and output files.

---

## 🏗️ Building EXE (Windows, single file)

We recommend bundling **Chromium only** (smaller EXE size).  
Run from inside your `venv`:

```bat
pyinstaller --onefile --console ^
  --collect-all playwright ^
  --add-data "%USERPROFILE%\AppData\Local\ms-playwright\.links;ms-playwright\.links" ^
  --add-data "%USERPROFILE%\AppData\Local\ms-playwright\chromium-1187;ms-playwright\chromium-1187" ^
  --add-data "%USERPROFILE%\AppData\Local\ms-playwright\ffmpeg-1011;ms-playwright\ffmpeg-1011" ^
  --add-data "%USERPROFILE%\AppData\Local\ms-playwright\winldd-1007;ms-playwright\winldd-1007" ^
  zillow_agents_scraper.py
```

The final binary will be in `dist\zillow_agents_scraper.exe`.

---

## ▶️ Running the EXE
Example:
```bat
dist\zillow_agents_scraper.exe "https://www.zillow.com/professionals/real-estate-agent-reviews/hernando-fl/" ^
  --out agents.csv ^
  --out-xlsx agents.xlsx ^
  --state state.json ^
  --resume visited.txt ^
  --headful
```

### Notes
- **Headful mode** opens Chrome → solve CAPTCHA manually if prompted.  
- Runtime files:
  - `agents.csv` / `agents.xlsx` → output
  - `state.json` → stores last completed page
  - `visited.txt` → stores visited profiles  
- Automatic stop after ~2h runtime (built into the code).

---

## ⚙️ Helper BAT scripts
- `run_zillow_headful_resume.bat` – start scraper, headful, resume until the end.
- `run_zillow_headful_resume_log.bat` – same, but also saves output log into `zillow.log`.
- `build_zillow_onefile.bat` – build a onefile EXE with Chromium bundled.

---

## 🚫 .gitignore suggestion
```
# Python
__pycache__/
*.pyc

# Build
dist/
build/
*.spec

# Playwright browsers (huge, skip)
ms-playwright/

# Runtime files
state.json
visited.txt
*.csv
*.xlsx
*.log
```

---

## ⚖️ License
MIT