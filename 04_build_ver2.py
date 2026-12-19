#!/usr/bin/env python3
# -*- coding: utf-8 -*-


# Шаг 4. Собираю итоговый NN_26_ver2.xlsx по шаблону предыдущего месяца.

# Беру:
#   * combined_data_MM26.xlsx — цены по участникам;
#   * koeff.xls — коэффициенты оплаты мощности;
#   * прошлый ver2.xlsx — как шаблон (оформление, ширины, формулы, лист Regions).
#
# Получаются 4 листа: Sheet1, Main, Coefficient, Regions.

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
import xlrd


def find_file(month_dir: Path, mask: str) -> Path:
    matches = sorted((month_dir / "files").glob(mask))
    if not matches:
        raise SystemExit(f"Не нашёл файл {mask} в {month_dir / 'files'}")
    return matches[0]


# Читаю combined_data без шапки (строка 1 — имена файлов-участников).
def read_combined(path: Path) -> list[list[object]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = [list(row) for row in ws.iter_rows(min_row=2, values_only=True)]
    wb.close()

    if len(rows) != 20:
        raise SystemExit(f"В combined_data {len(rows)} строк, ожидал 20")
    return rows


# Коэффициенты лежат в старом .xls: читаю через xlrd.
# В первых пяти строках шапка, дальше 267 строк данных. Номера ГТП — в колонке D
# (индекс 3), коэффициенты — в колонках H и I (индексы 7 и 8).
def read_koeff(path: Path) -> list[list[object]]:
    book = xlrd.open_workbook(str(path))
    sheet = book.sheet_by_index(0)

    rows: list[list[object]] = []
    for r in range(6, sheet.nrows):
        if str(sheet.cell_value(r, 3)).strip() == "":
            continue  # пустой хвост / строка-разделитель
        row = []
        for c in range(9):
            value = sheet.cell_value(r, c)
            row.append(None if isinstance(value, str) and value.strip() == "" else value)
        if isinstance(row[0], float):
            row[0] = int(row[0])
        rows.append(row)

    return rows


def clear_sheet(ws, max_row: int, max_col: int) -> None:
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            ws.cell(row=r, column=c).value = None


# Перезаполняю лист Coefficient, сохраняя объединённые ячейки из шаблона.
def fill_coefficient(co, krows: list[list[object]]) -> None:
    # В шаблоне уже есть объединения (например, субъект/участник на несколько ГТП).
    # openpyxl не даёт менять значение внутри MergedCell, поэтому сначала разъединяю,
    # потом чищу, пишу новые значения и возвращаю те же диапазоны.
    merges = [str(rng) for rng in co.merged_cells.ranges]
    for rng in merges:
        co.unmerge_cells(rng)

    clear_sheet(co, co.max_row, 9)

    for i, row in enumerate(krows, 1):
        for j, value in enumerate(row, 1):
            co.cell(row=i, column=j).value = value

    for rng in merges:
        co.merge_cells(rng)


def fill_ver2(combined: list[list[object]], koeff: list[list[object]], template: Path,
              out_path: Path) -> None:
    n = len(combined[0])  # 134 участника

    wb = openpyxl.load_workbook(template)
    expected = ["Sheet1", "Main", "Coefficient", "Regions"]
    if wb.sheetnames != expected:
        raise SystemExit(f"Не тот шаблон: листы {wb.sheetnames}, ожидал {expected}")

    s1, mn, co = wb["Sheet1"], wb["Main"], wb["Coefficient"]

    if (s1.max_row, s1.max_column) != (20, n):
        raise SystemExit(
            f"Шаблон не подходит: Sheet1 {s1.max_row}x{s1.max_column}, в сводке 20x{n}"
        )
    if mn.max_row != n + 1:
        raise SystemExit(f"Шаблон не подходит: Main {mn.max_row} строк, ожидал {n + 1}")

    # Sheet1 — та же широкая таблица, что combined_data, но без строки с именами файлов.
    for r in range(20):
        for c in range(n):
            s1.cell(row=r + 1, column=c + 1).value = combined[r][c]

    # Main — та же таблица, развёрнутая по участникам.
    for i in range(n):
        row = i + 2
        mn.cell(row=row, column=1).value = combined[0][i]                  # месяц
        mn.cell(row=row, column=2).value = str(combined[1][i]).split(",")[0].strip()
        mn.cell(row=row, column=3).value = combined[2][i]                  # участник
        mn.cell(row=row, column=4).value = None                            # субъект не заполняем
        for k, col in enumerate(range(5, 21)):
            mn.cell(row=row, column=col).value = combined[4 + k][i]
        # В MATCH — только первый ГТП: в B он один, а в Coefficient строки по каждому ГТП.
        mn.cell(row=row, column=22).value = (
            f"=INDEX(Coefficient!H:H, MATCH(Main!B{row},Coefficient!D:D, 0))"
        )
        mn.cell(row=row, column=23).value = (
            f"=INDEX(Coefficient!I:I, MATCH(Main!B{row},Coefficient!D:D, 0))"
        )

    # Coefficient — 267 строк коэффициентов; шапку и объединения беру из шаблона.
    fill_coefficient(co, koeff)
    # Regions не трогаю: этот справочник одинаковый для всех месяцев 2026 года.

    wb.calculation.fullCalcOnLoad = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("soffice.exe")
    if found:
        return found
    for candidate in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
    ):
        if Path(candidate).exists():
            return candidate
    return None


# openpyxl сохраняет формулы без кэша. Пересчитываю файл через LibreOffice,
# иначе при чтении через pandas data_only=True коэффициенты будут пустыми.
def recalc_with_libreoffice(path: Path) -> bool:
    soffice = find_soffice()
    if not soffice:
        print("LibreOffice не найден — оставляю без кэша (Excel пересчитает при открытии).")
        return False

    with tempfile.TemporaryDirectory() as tmp:
        out_dir = Path(tmp)
        cmd = [soffice, "--headless", "--norestore", "--convert-to", "xlsx",
               "--outdir", str(out_dir), str(path)]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        converted = out_dir / path.name
        if result.returncode != 0 or not converted.exists():
            raise RuntimeError("LibreOffice не смог пересчитать файл:\n" + result.stderr)
        shutil.copyfile(converted, path)

    return True


def main() -> None:
    parser = argparse.ArgumentParser(description="Шаг 4. Собираю итоговый NN_ver2.xlsx по шаблону предыдущего месяца.")
    parser.add_argument("month_dir", type=Path, help="папка месяца, например data/2026/08.26")
    parser.add_argument("--koeff", required=True, type=Path,
                        help="xls с коэффициентами, например 20260910_082026_koeff.xls")
    parser.add_argument("--template", required=True, type=Path,
                        help="прошлый ver2.xlsx — шаблон оформления и формул")
    parser.add_argument("--out", required=True, type=Path,
                        help="куда сохранить итог, например 08_26_ver2.xlsx")
    parser.add_argument("--no-recalc", action="store_true",
                        help="не запускать LibreOffice (формулы останутся без кэша)")
    args = parser.parse_args()

    combined_path = find_file(args.month_dir, "combined_data_*.xlsx")
    combined = read_combined(combined_path)
    koeff = read_koeff(args.koeff)

    print(f"combined: {combined_path.name} — {len(combined)}x{len(combined[0])}")
    print(f"коэффициенты: {args.koeff.name} — строк {len(koeff)}")
    print(f"шаблон: {args.template.name}")

    fill_ver2(combined, koeff, args.template, args.out)
    print(f"Собрал: {args.out}")

    if not args.no_recalc:
        if recalc_with_libreoffice(args.out):
            print("Пересчитал формулы через LibreOffice.")
    print("Готово.")


if __name__ == "__main__":
    main()
