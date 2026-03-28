import pandas as pd
from pathlib import Path

# Sample names to search - using books as demo
data = {
    "Name": [
        "Sapiens",
        "The Great Gatsby",
        "Sharp Objects",
        "Tipping Point",
        "Atomic Habits",
        "Light in the Attic",
        "Messy",
        "Olio",
    ]
}

df = pd.DataFrame(data)
out = Path(__file__).parent / "sample_names.xlsx"
df.to_excel(out, index=False)
print(f"✓ Sample names file created: {out}")
print("  Load this file in Name Scraper to test it.")
print("  Use URL: https://books.toscrape.com")
