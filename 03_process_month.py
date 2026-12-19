#!/usr/bin/env python3
# -*- coding: utf-8 -*-


# Шаг 3. Чищу .xls и собираю месячную сводку combined_data_MM26.xlsx.

# В исходных файлах АТС ~811 строк, но для сводки нужны только 24 строки
# с ценами по зонам суток. Скрипт оставляет их, сохраняет каждый файл в .xlsx
# и склеивает значения всех участников в один широкий столбец-таблицу.

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd

# Формулировки строк, которые нужны в сводке. Список взят из старого скрипта
# (download_and_process.py); если АТС поменяет текст хотя бы одной строки,
# она молча выпадет — поэтому после фильтра проверяю количество строк.
KEYWORDS = [
    "за расчетный период",
    "для совокупности  ГТП",
    "для ГТП",
    "участника оптового рынка",
    "Дифференцированная по зонам суток расчетного периода средневзвешенная нерегулируемая цена на электрическую энергию (мощность) на оптовом рынке по трем зонам суток:",
    "Дифференцированная по зонам суток расчетного периода средневзвешенная нерегулируемая цена на электрическую энергию (мощность) на оптовом рынке по двум зонам суток:",
    "Средневзвешенная нерегулируемая цена на электрическую энергию на оптовом рынке, определяемая для соответствующей зоны суток:",
    "Ночная зона",
    "Дневная зона",
    "Полупиковая зона",
    "Пиковая зона",
    "Дифференцированная по зонам суток расчетного периода средневзвешенная нерегулируемая цена на электрическую энергию на оптовом рынке, определяемая по результатам конкурентного отбора ценовых заявок на сутки вперед по двум зонам суток:",
    "Средневзвешенная нерегулируемая цена на мощность на оптовом рынке, руб/МВт",
]

# В старом скрипте эти четыре строки выкидывались из общей сводки.
# Оставляю как есть, чтобы формат совпал с январём–апрелем.
# (В индивидуальных файлах они остаются — теряются только в combined/Sheet1.)
DROP_ROWS = [18, 19, 20, 21]

EXPECTED_ROWS = 24


# Оставляю только две колонки: название параметра и значение.
def clean_month_frame(df: pd.DataFrame):
    # Первая строка .xls пустая, поэтому pandas делает колонки Unnamed: 0..5.
    # Реально заполнены только первые две — остальные четыре просто выбрасываю.
    cols_to_drop = [c for c in ("Unnamed: 2", "Unnamed: 3", "Unnamed: 4", "Unnamed: 5")
                    if c in df.columns]
    df = df.drop(columns=cols_to_drop)
    df = df.replace("параметры за расчетный период", "за расчетный период")

    if "Unnamed: 0" not in df.columns or "Unnamed: 1" not in df.columns:
        raise ValueError("не нашёл колонки Unnamed: 0 / Unnamed: 1 — файл другого формата")

    df = df.dropna(subset=["Unnamed: 0"])
    df = df[df["Unnamed: 0"].isin(KEYWORDS)].reset_index(drop=True)
    return df


def main() -> None:
    parser = argparse.ArgumentParser(description="Шаг 3. Чищу .xls и собираю месячную сводку combined_data.")
    parser.add_argument("month_dir", type=Path, help="папка месяца, например data/2026/08.26")
    parser.add_argument("--keep-xls", action="store_true",
                        help="не удалять исходные .xls после конвертации")
    args = parser.parse_args()

    files_dir = args.month_dir / "files"
    if not files_dir.exists():
        raise SystemExit(f"Нет папки с файлами: {files_dir}")

    # Обычный путь — свежие .xls после скачивания. Если их уже сконвертировали,
    # пересобираю сводку по готовым .xlsx (полезно, если скрипт запустили повторно).
    source_files = sorted(files_dir.glob("*.xls"))
    only_xlsx = not source_files
    if only_xlsx:
        source_files = sorted(p for p in files_dir.glob("*.xlsx")
                              if not p.name.startswith("combined_data_"))

    if not source_files:
        raise SystemExit(f"В {files_dir} нет ни .xls, ни отдельных .xlsx")

    combined: dict[str, pd.Series] = {}
    failed: list[tuple[str, str]] = []

    for i, path in enumerate(source_files, 1):
        try:
            df = clean_month_frame(pd.read_excel(path))

            if len(df) != EXPECTED_ROWS:
                raise ValueError(f"после фильтра {len(df)} строк вместо {EXPECTED_ROWS}")
            if df.shape[1] < 2:
                raise ValueError(f"после чистки осталось колонок: {df.shape[1]}")

            if not only_xlsx:
                out_path = path.with_suffix(".xlsx")
                df.to_excel(out_path, index=False)
                combined[out_path.name] = df["Unnamed: 1"].reset_index(drop=True)
                if not args.keep_xls:
                    path.unlink()  # .xls своё дело сделал, больше он не нужен
            else:
                combined[path.name] = df["Unnamed: 1"].reset_index(drop=True)

            if i % 25 == 0 or i == len(source_files):
                print(f"{i}/{len(source_files)} обработано")

        except Exception as exc:  # noqa: BLE001 — хочу увидеть все проблемные файлы разом
            failed.append((path.name, str(exc)))
            print(f"ОШИБКА {path.name}: {exc}", file=sys.stderr)

    if failed:
        print(f"\nНе обработано файлов: {len(failed)}. Исправляю и запускаю заново.", file=sys.stderr)
        raise SystemExit(1)

    result = pd.DataFrame(combined)
    result = result.drop(index=DROP_ROWS, errors="ignore")

    month_code = args.month_dir.name.replace(".", "")  # 08.26 -> 0826
    out_file = files_dir / f"combined_data_{month_code}.xlsx"
    result.to_excel(out_file, index=False)

    print(f"\nСводка: {result.shape[0]} строк x {result.shape[1]} участников")
    print(f"Сохранил: {out_file}")


if __name__ == "__main__":
    main()
