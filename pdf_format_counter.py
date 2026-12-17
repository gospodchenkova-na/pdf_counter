# -*- coding: utf-8 -*-
"""
pdf_format_counter.py
Классификация форматов PDF: A0..A4, 3×A4, 4×A4, 5×A4, прочее.
Логика — вписывание в стандартный лист (устойчиво к сканам/полям/масштабу).
Отчёт Excel: только имя файла, только встретившиеся форматы,
два итоговых столбца: «Всего листов» и «Условных листов A4».

Сборка: pyinstaller --onefile --console --name pdf_format_counter pdf_format_counter.py
"""

import os
import sys
from collections import Counter, defaultdict

try:
    import fitz
except ImportError:
    print("Ошибка: не установлен PyMuPDF. pip install pymupdf")
    sys.exit(1)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Ошибка: не установлен openpyxl. pip install openpyxl")
    sys.exit(1)

PT_TO_MM = 25.4 / 72.0

# Вес формата в условных листах A4
A4_WEIGHT = {
    "A4": 1,
    "3×A4": 3,
    "4×A4": 4,
    "5×A4": 5,
    "A3": 2,
    "A2": 4,
    "A1": 8,
    "A0": 16,
}

# Порядок столбцов в отчёте (только встретившиеся будут выведены)
FORMAT_ORDER = ["A0", "A1", "A2", "A3", "A4", "3×A4", "4×A4", "5×A4", "прочее"]


def mm(v_pt):
    return v_pt * PT_TO_MM


def classify_size(w_mm, h_mm):
    """
    Возвращает (формат, ориентация).
    Ориентация нужна только для консольной справки.
    """
    if abs(w_mm - h_mm) < 1.0:
        orientation = "квадратный"
    elif w_mm > h_mm:
        orientation = "альбомный"
    else:
        orientation = "книжный"

    w = min(w_mm, h_mm)
    h = max(w_mm, h_mm)

    # 1) Кратные A4 (проверяем первыми, узкая сторона 260–340)
    if 260.0 <= w <= 340.0:
        if 575.0 <= h <= 690.0:
            return "3×A4", orientation
        if 785.0 <= h <= 905.0:
            return "4×A4", orientation
        if 990.0 <= h <= 1120.0:
            return "5×A4", orientation

    # 2) Стандартные форматы по верхней границе
    if w <= 245.0 and h <= 335.0:
        return "A4", orientation
    if (w <= 340.0 and h <= 465.0) or (w <= 290.0 and h <= 375.0):
        return "A3", orientation
    if w <= 465.0 and h <= 650.0:
        return "A2", orientation
    if w <= 645.0 and h <= 905.0:
        return "A1", orientation
    if w <= 905.0 and h <= 1260.0:
        return "A0", orientation

    return "прочее", orientation


def analyze_pdf(path):
    results = []
    try:
        doc = fitz.open(path)
    except Exception as e:
        print(f"  [!] Не удалось открыть {path}: {e}")
        return results
    try:
        for page in doc:
            r = page.rect
            results.append(classify_size(mm(r.width), mm(r.height)))
    finally:
        doc.close()
    return results


def main():
    if len(sys.argv) > 1:
        root = sys.argv[1]
    elif getattr(sys, "frozen", False):
        root = os.path.dirname(sys.executable)
    else:
        root = os.path.dirname(os.path.abspath(__file__))

    print(f"Сканирую папку: {root}\n")

    file_rows = {}     # имя файла (basename) -> Counter по формату
    file_order = []
    total_counter = Counter()       # формат -> страниц
    orient_counter = Counter()      # (формат, ориентация) -> страниц (для консоли)
    other_sizes = Counter()
    bad_files = []
    name_conflicts = []

    # Чтобы в отчёте были только имена файлов, но без потери уникальности
    # при одинаковых именах в разных подпапках — добавим суффикс.
    seen_names = {}

    for dirpath, _, filenames in os.walk(root):
        for fn in sorted(filenames):
            if not fn.lower().endswith(".pdf"):
                continue
            full = os.path.join(dirpath, fn)
            res = analyze_pdf(full)
            if not res:
                bad_files.append(full)
                continue
            c = Counter()
            for fmt, orient in res:
                c[fmt] += 1
                total_counter[fmt] += 1
                orient_counter[(fmt, orient)] += 1
                if fmt == "прочее":
                    pass
                    # имя файла без пути
            base = fn
            if base in seen_names:
                seen_names[base] += 1
                base_out = f"{base} ({seen_names[base]})"
                name_conflicts.append(full)
            else:
                seen_names[base] = 1
                base_out = base
            file_rows[base_out] = c
            file_order.append(base_out)

    total_pages = sum(total_counter.values())
    total_a4_eq = sum(cnt * A4_WEIGHT.get(fmt, 0) for fmt, cnt in total_counter.items())

    # ---- Консоль ----
    print("=" * 60)
    print(f"Файлов PDF:           {len(file_order)}")
    print(f"Страниц всего:        {total_pages}")
    print(f"Условных листов A4:   {total_a4_eq}")
    print(f"Не открылись:         {len(bad_files)}")
    print("=" * 60)
    print("\nРаспределение по форматам (по страницам, всего):")
    print(f"{'Формат':<10}{'Страниц':>10}")
    print("-" * 22)
    for fmt in FORMAT_ORDER:
        if total_counter.get(fmt):
            print(f"{fmt:<10}{total_counter[fmt]:>10}")

    if any(fmt == "прочее" for fmt in total_counter):
        print("\n(справочно) «прочее» по ориентации:")
        for (fmt, orient), cnt in sorted(orient_counter.items()):
            if fmt == "прочее":
                print(f"  {orient:<12}{cnt:>8}")

    if bad_files:
        print("\nНе удалось обработать:")
        for f in bad_files:
            print("  " + f)

    # ---- Какие форматы реально встретились ----
    cols = [f for f in FORMAT_ORDER if total_counter.get(f, 0) > 0]

    # ---- Excel ----
    wb = Workbook()
    ws = wb.active
    ws.title = "Форматы PDF"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    total_fill = PatternFill("solid", fgColor="FFF2CC")

    ws.cell(row=1, column=1, value="Файл").font = header_font
    ws.cell(row=1, column=1).fill = header_fill
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="center")

    for i, fmt in enumerate(cols, start=2):
        c = ws.cell(row=1, column=i, value=fmt)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center")

    col_total = 2 + len(cols)
    col_a4eq = col_total + 1

    c = ws.cell(row=1, column=col_total, value="Всего листов")
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center")

    c = ws.cell(row=1, column=col_a4eq, value="Условных листов A4")
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center")

    r = 2
    for name in file_order:
        c_counter = file_rows[name]
        ws.cell(row=r, column=1, value=name)
        for i, fmt in enumerate(cols, start=2):
            v = c_counter.get(fmt, 0)
            cell = ws.cell(row=r, column=i, value=v if v else None)
            cell.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=col_total,
                value=sum(c_counter.values())).alignment = Alignment(horizontal="center")
        a4_eq = sum(cnt * A4_WEIGHT.get(fmt, 0) for fmt, cnt in c_counter.items())
        ws.cell(row=r, column=col_a4eq,
                value=a4_eq).alignment = Alignment(horizontal="center")
        r += 1

    # ИТОГО
    ws.cell(row=r, column=1, value="ИТОГО").font = Font(bold=True)
    for i, fmt in enumerate(cols, start=2):
        cell = ws.cell(row=r, column=i, value=total_counter.get(fmt, 0))
        cell.font = Font(bold=True)
        cell.fill = total_fill
        cell.alignment = Alignment(horizontal="center")
    cell = ws.cell(row=r, column=col_total, value=total_pages)
    cell.font = Font(bold=True)
    cell.fill = total_fill
    cell.alignment = Alignment(horizontal="center")
    cell = ws.cell(row=r, column=col_a4eq, value=total_a4_eq)
    cell.font = Font(bold=True)
    cell.fill = total_fill
    cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 55
    for i in range(2, col_a4eq + 1):
        ws.column_dimensions[get_column_letter(i)].width = 14
    ws.freeze_panes = "B2"

    # Лист «Ошибки»
    if bad_files:
        ws3 = wb.create_sheet("Ошибки")
        ws3.cell(row=1, column=1, value="Файл").font = header_font
        ws3.cell(row=1, column=1).fill = header_fill
        for i, f in enumerate(bad_files, start=2):
            ws3.cell(row=i, column=1, value=os.path.basename(f))
        ws3.column_dimensions["A"].width = 80

    # Лист «Дубли имён» (если одинаковые имена в разных папках)
    if name_conflicts:
        ws4 = wb.create_sheet("Дубли имён")
        ws4.cell(row=1, column=1, value="Полный путь").font = header_font
        ws4.cell(row=1, column=1).fill = header_fill
        for i, f in enumerate(name_conflicts, start=2):
            ws4.cell(row=i, column=1, value=os.path.relpath(f, root))
        ws4.column_dimensions["A"].width = 90

    out_xlsx = os.path.join(root, "pdf_formats_report.xlsx")
    try:
        wb.save(out_xlsx)
        print(f"\nExcel-отчёт сохранён: {out_xlsx}")
    except Exception as e:
        print(f"\n[!] Не удалось сохранить Excel: {e}")

    if getattr(sys, "frozen", False):
        input("\nНажмите Enter для выхода...")


if __name__ == "__main__":
    main()
