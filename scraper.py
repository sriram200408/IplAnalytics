import os
import re
import requests
import pandas as pd
from bs4 import BeautifulSoup
from urllib.parse import urljoin

BASE_URL = "https://www.cricinfo.com"
START_URL = "https://www.cricinfo.com/records/trophy/indian-premier-league-117"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
        " AppleWebKit/537.36 (KHTML, like Gecko)"
        " Chrome/126.0 Safari/537.36"
    )
}

os.makedirs("data/batting", exist_ok=True)
os.makedirs("data/bowling", exist_ok=True)


def clean_filename(name):
    name = name.lower()
    name = re.sub(r'[^a-z0-9]+', '_', name)
    return name.strip("_")


def get_soup(url):
    response = requests.get(url, headers=HEADERS, timeout=30)
    response.raise_for_status()
    return BeautifulSoup(response.text, "html.parser")


print("Opening IPL records page...")

soup = get_soup(START_URL)

batting_links = {}
bowling_links = {}

for a in soup.find_all("a", href=True):

    text = a.get_text(strip=True)

    href = a["href"]

    if "/records/" not in href:
        continue

    full = urljoin(BASE_URL, href)

    low = text.lower()

    if "batting" in low:
        batting_links[text] = full

    if "bowling" in low:
        bowling_links[text] = full


print("Batting Categories Found:")
for k in batting_links:
    print("   ", k)

print()

print("Bowling Categories Found:")
for k in bowling_links:
    print("   ", k)


def scrape_category(category_url, folder):

    print("\nOpening:", category_url)

    soup = get_soup(category_url)

    record_pages = {}

    for a in soup.find_all("a", href=True):

        text = a.get_text(strip=True)

        href = a.get("href")

        if not href:
            continue

        if "/records/" not in href:
            continue

        record_pages[text] = urljoin(BASE_URL, href)

    print("Found", len(record_pages), "record pages")

    for title, url in record_pages.items():

        print("Scraping:", title)

        try:

            tables = pd.read_html(url)

            if len(tables) == 0:
                continue

            writer = pd.ExcelWriter(
                f"{folder}/{clean_filename(title)}.xlsx",
                engine="openpyxl"
            )

            for i, table in enumerate(tables):
                table.to_excel(
                    writer,
                    sheet_name=f"Table_{i+1}",
                    index=False
                )

            writer.close()

        except Exception as e:
            print("Failed:", title)
            print(e)


for name, link in batting_links.items():
    scrape_category(link, "data/batting")


for name, link in bowling_links.items():
    scrape_category(link, "data/bowling")

print("\nFinished!")