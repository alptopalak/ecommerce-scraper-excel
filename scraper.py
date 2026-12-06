from datetime import datetime
from bs4 import BeautifulSoup
import pandas as pd
import requests

BASE_URL = "https://books.toscrape.com/catalogue/page-{}.html"

RATING_MAP = {
    "One": 1,
    "Two": 2,
    "Three": 3,
    "Four": 4,
    "Five": 5,
}


def scrape_books(pages: int = 3) -> list[dict]:
    results = []
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}

    for page in range(1, pages + 1):
        url = BASE_URL.format(page)
        print(f"Sayfa {page} taranıyor: {url}")

        response = requests.get(url, headers=headers, timeout=10)
        response.raise_for_status()
        response.encoding = "utf-8"

        soup = BeautifulSoup(response.text, "html.parser")
        articles = soup.select("article.product_pod")

        for item in articles:
            title = item.h3.a["title"].strip()

            raw_price = item.select_one("p.price_color").text.strip()
            clean_price = float(raw_price.replace("£", "").strip())

            availability = item.select_one("p.instock.availability").text.strip()

            rating_classes = item.select_one("p.star-rating")["class"]
            rating_word = next((c for c in rating_classes if c in RATING_MAP), "Zero")
            rating = RATING_MAP.get(rating_word, 0)

            results.append({
                "Product Title": title,
                "Price (£)": clean_price,
                "Rating (1-5)": rating,
                "Availability": availability,
                "Scraped Date": datetime.now().strftime("%Y-%m-%d %H:%M"),
            })

    return results


def save_to_excel(data: list[dict], filename: str) -> None:
    df = pd.DataFrame(data)

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Products")
        worksheet = writer.sheets["Products"]

        for column_cells in worksheet.columns:
            max_length = max(len(str(cell.value)) for cell in column_cells)
            col_letter = column_cells[0].column_letter
            worksheet.column_dimensions[col_letter].width = max_length + 4

    print(f"\nBaşarılı! Toplam {len(df)} ürün '{filename}' dosyasına kaydedildi.")


if __name__ == "__main__":
    scraped_data = scrape_books(pages=3)
    output_file = f"products_report_{datetime.now().strftime('%Y%m%d')}.xlsx"
    save_to_excel(scraped_data, output_file)