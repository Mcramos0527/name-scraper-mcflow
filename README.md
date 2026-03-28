# NAME SCRAPER — Powered by McFlow
## Web Scraping Tool for Name-Based Search and Data Extraction

### HOW TO RUN

**Option A — Double click:**
Run `RUN.bat` — installs everything and launches the app.

**Option B — Manual:**
```
pip install pandas openpyxl requests beautifulsoup4
python create_sample.py   # creates test data
python main.py            # launches the app
```

---

### HOW TO USE

1. Enter the **target website URL** in Step 01
2. Click **LOAD** and select your Excel file with names (Step 02)
3. Click **RUN SCRAPER**
4. Watch results appear in real time in the log
5. Results exported automatically to Excel

---

### YOUR EXCEL FORMAT

One column with names to search:

| Name        |
|-------------|
| John Smith  |
| Jane Doe    |
| ...         |

---

### WHAT IT EXTRACTS PER MATCH

- Match status (FOUND / NOT FOUND)
- URL where match was found
- Page title
- Meta description
- Main heading (H1)

---

### TO BUILD .EXE

```
pip install pyinstaller
python -m PyInstaller --onefile --windowed --name NameScraper main.py
```

---

### DEMO

Use URL: https://books.toscrape.com
Load: sample_names.xlsx

---

Built by Max Ramos — Technical Business Analyst & Automation Engineer
Dublin, Ireland · github.com/Mcramos0527
