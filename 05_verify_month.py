#!/usr/bin/env python3
# -*- coding: utf-8 -*-


# Шаг 5. Проверяю, что итоговый ver2.xlsx совпадает с исходными данными.

# Проверяю три вещи:
#   1) Sheet1 = combined_data (без строки с именами файлов);
#   2) Main = Sheet1, развёрнутый по участникам;
#   3) Coefficient = исходный koeff.xls.
# Плюс смотрю, что формулы на месте и в них есть закэшированные значения.

from __future__ import annotations

import argparse
import math
import sys
from pathlib import Path

import openpyxl
import xlrd


# Сравниваю с допуском для float: в таблицах бывают длинные хвосты.
def same(a: object, b: object) -> bool:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        if isinstance(a, bool) or isinstance(b, bool):
            return a == b
        if math.isnan(float(a)) and math.isnan(float(b)):
            return True
        return math.isclose(float(a), float(b), rel_tol=0.0, abs_tol=1e-9)
    if a is None or b is None:
        return a is None and b is None
    return str(a) == str(b)


# Так же, как в 04_build_ver2.py: читаю xls через xlrd, данные с 6-й строки.
def read_koeff(path: Path) -> list[list[object]]:
    sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
    rows = []
    for r in range(6, sheet.nrows):
        if str(sheet.cell_value(r, 3)).strip() == "":
            continue
        row = []
        for c in range(9):
            value = sheet.cell_value(r, c)
            row.append(None if isinstance(value, str) and value.strip() == "" else value)
        if isinstance(row[0], float):
            row[0] = int(row[0])
        rows.append(row)
    return rows


def main() -> None:
    parser = argparse.ArgumentParser(description="Шаг 5. Проверяю, что итоговый ver2.xlsx совпадает с исходными данными.")
    parser.add_argument("month_dir", type=Path)
    parser.add_argument("--ver2", required=True, type=Path)
    parser.add_argument("--koeff", required=True, type=Path)
    args = parser.parse_args()

    combined_path = sorted((args.month_dir / "files").glob("combined_data_*.xlsx"))[0]
    cg_wb = openpyxl.load_workbook(combined_path, read_only=True, data_only=True)
    cg = [list(r) for r in cg_wb.active.iter_rows(min_row=2, values_only=True)]
    cg_wb.close()

    n = len(cg[0])  # 134 участника

    wb = openpyxl.load_workbook(args.ver2)          # формулы
    wbd = openpyxl.load_workbook(args.ver2, data_only=True)  # вычисленные значения

    print(f"Файл: {args.ver2.name}")
    print(f"Листы: {wb.sheetnames}")
    print(f"Размеры: Sheet1 {wbd['Sheet1'].max_row}x{wbd['Sheet1'].max_column}, "
          f"Main {wbd['Main'].max_row}x{wbd['Main'].max_column}, "
          f"Coefficient {wbd['Coefficient'].max_row}x{wbd['Coefficient'].max_column}, "
          f"Regions {wbd['Regions'].max_row}x{wbd['Regions'].max_column}")

    failures = 0

    # 1. Sheet1 против combined_data.
    s1 = wbd["Sheet1"]
    diff_s1 = 0
    for r in range(20):
        for c in range(n):
            if not same(s1.cell(row=r + 1, column=c + 1).value, cg[r][c]):
                diff_s1 += 1

    # 2. Main против Sheet1: A/B/C/D + E..T.
    main_ws = wbd["Main"]
    diff_main = 0
    for i in range(n):
        row = i + 2
        expected = [
            cg[0][i],
            str(cg[1][i]).split(",")[0].strip(),
            cg[2][i],
            None,
            *[cg[4 + k][i] for k in range(16)],
        ]
        got = [main_ws.cell(row=row, column=c).value for c in range(1, 21)]
        for a, b in zip(got, expected):
            if not same(a, b):
                diff_main += 1

    # 3. Coefficient против koeff.xls.
    krows = read_koeff(args.koeff)
    co = wbd["Coefficient"]
    diff_co = 0
    if len(krows) != co.max_row:
        print(f"В koeff.xls {len(krows)} строк, в Coefficient {co.max_row}")
        failures += 1
    for i in range(min(len(krows), co.max_row)):
        for j in range(9):
            if not same(co.cell(row=i + 1, column=j + 1).value, krows[i][j]):
                diff_co += 1

    # Формулы должны остаться формулами, а их кэш — заполниться (после LibreOffice).
    formulas = sum(
        1
        for row in wb["Main"].iter_rows(min_row=2, min_col=22, max_col=23)
        for cell in row
        if isinstance(cell.value, str) and cell.value.startswith("=")
    )
    cached = sum(
        1
        for row in main_ws.iter_rows(min_row=2, min_col=22, max_col=23, values_only=True)
        for value in row
        if isinstance(value, (int, float))
    )
    merges = len(wb["Coefficient"].merged_cells.ranges)

    print(f"Sheet1 vs combined_data: расхождений {diff_s1}")
    print(f"Main vs Sheet1: расхождений {diff_main}")
    print(f"Coefficient vs koeff.xls: расхождений {diff_co}")
    print(f"Формул в Main: {formulas} (должно быть 268)")
    print(f"Заполненный кэш коэффициентов: {cached} (из 268)")
    print(f"Объединённых диапазонов в Coefficient: {merges}")

    if diff_s1 or diff_main or diff_co:
        failures += 1
    if formulas != 268:
        failures += 1
    if cached != 268:
        failures += 1

    if failures:
        print("\nЕСТЬ ПРОБЛЕМЫ — смотри выше.")
        raise SystemExit(1)

    print("\nOK: расхождений нет.")


if __name__ == "__main__":
    main()
