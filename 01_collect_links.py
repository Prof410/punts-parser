#!/usr/bin/env python3
# -*- coding: utf-8 -*-


# Шаг 1. Собираю ссылки на .xls за месяц со страницы АТС.

# На странице /results/market/svnc нет прямых ссылок на файлы. Месяц выбирается
# в <select>, а HTML со ссылками подгружается отдельным POST-запросом на /js-data.
# Скрипт повторяет этот запрос и сохраняет ссылки в links.txt.

from __future__ import annotations

import argparse
import html
import re
import sys
from pathlib import Path
from urllib.parse import urljoin

import requests
import urllib3

# У АТС в цепочке самоподписанный сертификат. Для публичной страницы проверку
# сертификата пришлось отключить, иначе запрос падает с CERTIFICATE_VERIFY_FAILED.
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

BASE_URL = "https://www.atsenergo.ru"
PAGE_URL = f"{BASE_URL}/results/market/svnc"
JS_DATA_URL = f"{BASE_URL}/js-data"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Referer": PAGE_URL,
    "X-Requested-With": "XMLHttpRequest",
    "Accept": "*/*",
}

OPTION_RE = re.compile(r"<option\b([^>]*)>([^<]+)</option>", re.IGNORECASE)
ATTR_RE = re.compile(r'([\w-]+)="([^"]*)"')
XLS_RE = re.compile(r'href="([^"]+\.xls)"', re.IGNORECASE)


# '08.26' -> '082026': такой value стоит у <option> на странице АТС.
def month_to_period(month: str) -> str:
    match = re.fullmatch(r"(\d{2})\.(\d{2})", month.strip())
    if not match:
        raise SystemExit("Месяц нужен в формате 08.26 (ММ.ГГ).")
    mm, yy = match.groups()
    return f"{mm}20{yy}"


# Достаю из <select> месяцы и их data-атрибуты:
# data-url           — раздел сайта (results/market/svnc);
# data-published     — дата публикации, она входит в id запроса;
# data-file-template-id, data-step — тоже часть id.
def parse_month_options(page_html: str) -> dict[str, dict[str, str]]:
    months: dict[str, dict[str, str]] = {}
    for attrs, label in OPTION_RE.findall(page_html):
        data = dict(ATTR_RE.findall(attrs))
        value = data.get("value", "")
        if not re.fullmatch(r"\d{6}", value):
            continue  # это option из другого select (например, "По участнику")
        data["label"] = html.unescape(label).strip()
        months[value] = data
    return months


def main() -> None:
    parser = argparse.ArgumentParser(description="Шаг 1. Собираю ссылки на .xls за месяц со страницы АТС.")
    parser.add_argument("month", help="месяц в формате 08.26")
    parser.add_argument(
        "--data-root",
        type=Path,
        default=Path("data/2026"),
        help="каталог, где лежат папки месяцев (по умолчанию data/2026)",
    )
    args = parser.parse_args()

    period = month_to_period(args.month)
    month_dir = args.data_root / args.month
    month_dir.mkdir(parents=True, exist_ok=True)

    session = requests.Session()
    session.headers.update(HEADERS)

    # Сначала забираю обычную страницу: из неё беру не только value месяца,
    # но и data-published — без него АТС не отдаст нужный месяц.
    page = session.get(PAGE_URL, timeout=90, verify=False)
    page.raise_for_status()
    months = parse_month_options(page.text)

    if period not in months:
        print("Такого месяца на странице нет. Доступны последние:", file=sys.stderr)
        for value in sorted(months)[-6:]:
            print(f"  {months[value]['label']} — {value}", file=sys.stderr)
        raise SystemExit(1)

    option = months[period]

    # Ровно тот запрос, который делает виджет выбора месяца в браузере.
    payload = {
        "data": option["data-url"],
        "id": (
            f"period={period}"
            f"&ftempl={option.get('data-file-template-id', '3')}"
            f"&step={option.get('data-step', '1')}"
            f"&published={option['data-published']}"
        ),
    }
    print(f"Запрашиваю ссылки за {option['label']} -> {payload['id']}")

    response = session.post(JS_DATA_URL, data=payload, timeout=120, verify=False)
    response.raise_for_status()

    # В ответе — HTML со ссылками на /dload/retail/.../файл.xls.
    # На всякий случай убираю дубли, сохраняя исходный порядок.
    links: list[str] = []
    seen: set[str] = set()
    for href in XLS_RE.findall(response.text):
        url = urljoin(PAGE_URL, html.unescape(href))
        if url not in seen:
            seen.add(url)
            links.append(url)

    if not links:
        raise SystemExit("В ответе нет ссылок .xls — видимо, изменилась разметка сайта.")

    links_file = month_dir / "links.txt"
    links_file.write_text("\n".join(links) + "\n", encoding="utf-8")
    print(f"Нашёл ссылок: {len(links)}. Сохранил в {links_file}")


if __name__ == "__main__":
    main()
