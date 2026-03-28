@echo off
echo.
echo  NAME SCRAPER — Powered by McFlow
echo  ===================================
echo.
echo  Installing dependencies...
pip install pandas openpyxl requests beautifulsoup4 -q
echo  Done.
echo.
echo  Creating sample data...
python create_sample.py
echo.
echo  Launching app...
python main.py
