# -*- coding: utf-8 -*-
"""
Парсер каталога книг books.toscrape.com

Собирает данные обо всех книгах каталога (1000 книг, 50 страниц)
и сохраняет результат в CSV и Excel с листом сводки по категориям.

Использование:
    python parser.py
"""

import csv
import random
import re
import time
from collections import defaultdict
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

BASE_URL = "http://books.toscrape.com/"
CATALOGUE_URL = urljoin(BASE_URL, "catalogue/page-{}.html")

RATING_MAP = {
    "One": 1,
    "Two": 2,
    "Three": 3,
    "Four": 4,
    "Five": 5,
}

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36"
}

DELAY_RANGE = (0.3, 0.8)

CSV_PATH = Path(__file__).parent / "books.csv"
XLSX_PATH = Path(__file__).parent / "books_report.xlsx"


def fetch_page(url: str, session: requests.Session) -> str:
    """Загружает страницу с повторными попытками при сбоях сети."""
    for attempt in range(1, 6):
        try:
            response = session.get(url, timeout=30)
            response.raise_for_status()
            return response.text
        except requests.RequestException as exc:
            print(f"  Попытка {attempt}/5 не удалась ({url}): {exc}")
            session.close()
            if attempt == 5:
                raise
            time.sleep(min(5 * attempt, 20))
    return ""


def parse_book(html: str, book_url: str) -> dict:
    """Извлекает данные одной книги из HTML страницы товара."""
    soup = BeautifulSoup(html, "lxml")

    title = soup.select_one(".product_main h1").get_text(strip=True)

    price = soup.select_one(".price_color").get_text(strip=True)
    price_value = float(re.sub(r"[^\d.]", "", price))

    availability = soup.select_one(".availability").get_text(strip=True)
    in_stock = "In stock" in availability

    rating_class = soup.select_one("p.star-rating")["class"]
    rating = next(RATING_MAP[c] for c in rating_class if c in RATING_MAP)

    description_tag = soup.select_one("#product_description ~ p")
    description = (
        description_tag.get_text(strip=True) if description_tag else ""
    )

    breadcrumb = soup.select("ul.breadcrumb li a")
    category = breadcrumb[-1].get_text(strip=True) if len(breadcrumb) > 1 else ""

    return {
        "Название": title,
        "Категория": category,
        "Цена, £": price_value,
        "В наличии": "Да" if in_stock else "Нет",
        "Рейтинг": rating,
        "Описание": description[:300],
        "Ссылка": book_url,
    }


def parse_catalogue(session: requests.Session) -> list[dict]:
    """Обходит все страницы каталога и собирает список книг."""
    books = []
    page = 1

    while True:
        url = CATALOGUE_URL.format(page)
        print(f"Страница {page}: {url}")

        try:
            html = fetch_page(url, session)
        except requests.HTTPError as exc:
            if exc.response is not None and exc.response.status_code == 404:
                print(f"Страница {page} не найдена — каталог пройден полностью.")
                break
            raise

        soup = BeautifulSoup(html, "lxml")
        items = soup.select("article.product_pod")

        if not items:
            print(f"Страница {page} без товаров — каталог пройден полностью.")
            break

        for item in items:
            rel_url = item.select_one("h3 a")["href"]
            book_url = urljoin(url, rel_url)
            try:
                book_html = fetch_page(book_url, session)
            except requests.RequestException:
                print(f"  Книга пропущена (сервер недоступен): {book_url}")
                continue
            books.append(parse_book(book_html, book_url))
            time.sleep(random.uniform(*DELAY_RANGE))

        session.close()
        page += 1

    return books


def save_csv(books: list[dict]) -> None:
    """Сохраняет книги в CSV с BOM, чтобы Excel корректно открыл кириллицу."""
    if not books:
        return
    with open(CSV_PATH, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(books[0].keys()))
        writer.writeheader()
        writer.writerows(books)


def build_summary(books: list[dict]) -> dict:
    """Считает сводку: по каждой категории количество, среднюю цену, средний рейтинг."""
    stats = defaultdict(lambda: {"count": 0, "sum_price": 0.0, "sum_rating": 0})
    for b in books:
        s = stats[b["Категория"]]
        s["count"] += 1
        s["sum_price"] += b["Цена, £"]
        s["sum_rating"] += b["Рейтинг"]

    summary = []
    for category, s in sorted(stats.items()):
        summary.append(
            {
                "Категория": category,
                "Книг": s["count"],
                "Средняя цена, £": round(s["sum_price"] / s["count"], 2),
                "Средний рейтинг": round(s["sum_rating"] / s["count"], 2),
            }
        )
    return summary


def save_excel(books: list[dict], summary: list[dict]) -> None:
    """Сохраняет данные и сводку в Excel с простым оформлением."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    def style_sheet(ws):
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        for col_idx, column_cells in enumerate(ws.columns, start=1):
            max_len = max(len(str(c.value or "")) for c in column_cells)
            ws.column_dimensions[get_column_letter(col_idx)].width = min(
                max_len + 2, 60
            )
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "Книги"
    ws.append(list(books[0].keys()))
    for book in books:
        ws.append(list(book.values()))
    style_sheet(ws)

    ws2 = wb.create_sheet("Сводка по категориям")
    ws2.append(list(summary[0].keys()))
    for row in summary:
        ws2.append(list(row.values()))
    style_sheet(ws2)

    wb.save(XLSX_PATH)


def main() -> None:
    print("=" * 60)
    print("Парсер каталога books.toscrape.com")
    print("=" * 60)

    session = requests.Session()
    session.headers.update(HEADERS)

    books = parse_catalogue(session)

    if not books:
        print("Данные не собраны.")
        return

    print(f"\nСобрано книг: {len(books)}")

    save_csv(books)
    print(f"CSV сохранён: {CSV_PATH}")

    summary = build_summary(books)
    save_excel(books, summary)
    print(f"Excel сохранён: {XLSX_PATH}")

    print(f"Категорий: {len(summary)}")
    print("\nТоп-5 категорий по средней цене:")
    for row in sorted(summary, key=lambda r: r["Средняя цена, £"], reverse=True)[:5]:
        print(f"  {row['Категория']}: {row['Средняя цена, £']} £ (книг: {row['Книг']})")


if __name__ == "__main__":
    main()
