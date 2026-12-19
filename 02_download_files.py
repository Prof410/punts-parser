#!/usr/bin/env python3
# -*- coding: utf-8 -*-


# Шаг 2. Скачиваю все .xls месяца из links.txt в папку files/.

# Скачиваю последовательно с небольшой паузой: 134 запроса подряд без паузы —
# лишний риск получить блокировку. Уже скачанные файлы не трогаю.

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path
from urllib.parse import unquote, urlparse

import requests
import urllib3

# Та же история, что и в collect_links: самоподписанный сертификат в цепочке.
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Referer": "https://www.atsenergo.ru/results/market/svnc",
    "X-Requested-With": "XMLHttpRequest",
    "Accept": "*/*",
}

# Сигнатура старых книг Excel (OLE2). Нужна, чтобы не принять за .xls
# HTML-страницу с ошибкой, которую иногда отдаёт сайт.
XLS_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")
MIN_XLS_SIZE = 20_000


# Имя файла из URL — на АТС оно совпадает с именем в Content-Disposition.
def filename_from_url(url: str) -> str:
    return unquote(urlparse(url).path.rsplit("/", 1)[-1])


# Файл уже скачан полностью и это действительно .xls?
def is_ready_xls(path: Path) -> bool:
    if not path.exists() or path.stat().st_size < MIN_XLS_SIZE:
        return False
    with path.open("rb") as fh:
        return fh.read(8) == XLS_MAGIC


# Скачиваю один файл с повторами. Пишу через .part, чтобы не оставить битый файл.
def download_one(session: requests.Session, url: str, path: Path, retries: int = 4) -> bool:
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, timeout=120, verify=False)
            response.raise_for_status()
            data = response.content

            if len(data) < MIN_XLS_SIZE:
                raise ValueError(f"слишком маленький ответ — {len(data)} байт")
            if data[:8] != XLS_MAGIC:
                raise ValueError("ответ не похож на .xls (проверил сигнатуру)")

            tmp_path = path.with_name(path.name + ".part")
            tmp_path.write_bytes(data)
            tmp_path.replace(path)
            return True

        except Exception as exc:  # noqa: BLE001 — хочу видеть любую причину
            print(f"  попытка {attempt}/{retries}: {path.name}: {exc}", file=sys.stderr)
            if attempt < retries:
                time.sleep(2 + attempt * 2)

    return False


def main() -> None:
    parser = argparse.ArgumentParser(description="Шаг 2. Скачиваю все .xls месяца из links.txt в папку files/.")
    parser.add_argument("month_dir", type=Path, help="папка месяца, например data/2026/08.26")
    parser.add_argument("--delay", type=float, default=0.15, help="пауза между запросами, сек")
    args = parser.parse_args()

    links_file = args.month_dir / "links.txt"
    files_dir = args.month_dir / "files"
    files_dir.mkdir(parents=True, exist_ok=True)

    if not links_file.exists():
        raise SystemExit(f"Нет файла со ссылками: {links_file}. Сначала запусти 01_collect_links.py.")

    urls = [line.strip() for line in links_file.read_text(encoding="utf-8").splitlines()
            if line.strip().startswith("http")]
    if not urls:
        raise SystemExit(f"В {links_file} нет ссылок.")

    print(f"Ссылок: {len(urls)}. Качаю в {files_dir}")

    session = requests.Session()
    session.headers.update(HEADERS)

    downloaded = 0
    skipped = 0
    failed: list[str] = []

    for i, url in enumerate(urls, 1):
        name = filename_from_url(url)
        path = files_dir / name

        if is_ready_xls(path):
            skipped += 1
            continue

        if download_one(session, url, path):
            downloaded += 1
        else:
            failed.append(name)
            print(f"НЕ СКАЧАЛ: {url}", file=sys.stderr)

        time.sleep(args.delay)

        if i % 25 == 0 or i == len(urls):
            print(f"{i}/{len(urls)}: скачано {downloaded}, пропущено {skipped}, ошибок {len(failed)}")

    print(f"Готово. Скачано: {downloaded}, уже было: {skipped}, ошибок: {len(failed)}")
    if failed:
        print("Ошибки:", ", ".join(failed), file=sys.stderr)
        raise SystemExit(1)


if __name__ == "__main__":
    main()
