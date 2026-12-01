"""Парсер цен
Собирает название цену и наличие товаров с сайта каталога
Сохраняет результат в Excel с датой сбора
Пример работает на учебном сайте для практики парсинга
Запуск без аргументов собирает 3 страницы
Число в аргументе задает количество страниц
"""
import sys
import time
from datetime import datetime

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

BASE = "https://books.toscrape.com/catalogue/page-{}.html"
HEADERS = {"User-Agent": "Mozilla/5.0 (price-parser demo)"}


def parse_page(html: str) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    items = []
    for card in soup.select("article.product_pod"):
        items.append(
            {
                "title": card.h3.a["title"],
                "price": float(card.select_one(".price_color").text.replace("£", "").replace("Â", "")),
                "in_stock": "In stock" in card.select_one(".availability").text,
            }
        )
    return items


def save_excel(items: list[dict], path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Цены"
    ws.append(["Название", "Цена, £", "В наличии", "Дата сбора"])
    today = datetime.now().strftime("%d.%m.%Y")
    for it in items:
        ws.append([it["title"], it["price"], "да" if it["in_stock"] else "нет", today])
    ws.column_dimensions["A"].width = 60
    wb.save(path)


def main(pages: int = 3) -> None:
    items = []
    for n in range(1, pages + 1):
        r = requests.get(BASE.format(n), headers=HEADERS, timeout=15)
        r.raise_for_status()
        r.encoding = "utf-8"
        items += parse_page(r.text)
        print(f"Страница {n}: всего товаров {len(items)}")
        time.sleep(1)  # не нагружаем сайт
    path = f"prices_{datetime.now():%Y-%m-%d}.xlsx"
    save_excel(items, path)
    print(f"Готово: {path}")


if __name__ == "__main__":
    main(int(sys.argv[1]) if len(sys.argv) > 1 else 3)
