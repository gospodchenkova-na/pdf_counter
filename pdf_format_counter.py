# -*- coding: utf-8 -*-
"""
pdf_format_counter.py
Классификация форматов PDF (A0..A4, 3×A4, 4×A4, 5×A4, прочее)
по принципу вписывания в ближайший стандартный лист (устойчиво к сканам,
полям, масштабу 85–95%).
Отчёт: Excel (.xlsx) + CSV.

Сборка: pyinstaller --onefile --console --name pdf_format_counter pdf_format_counter.py
"""

import os
import sys
import csv
from collections import Counter, defaultdict

try:
    import fitz  # PyMuPDF
except ImportError:
    print("Ошибка: не установлен PyMuPDF. Выполните: pip install pymupdf")
    sys.exit(1)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Ошибка: не установлен openpyxl. Выполните: pip install openpyxl")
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
    # "прочее" — 0
}


def mm(v_pt):
    return v_pt * PT_TO_MM


def classify_size(w_mm, h_mm):
    """
    Классификация по вписыванию в стандартный лист.
    Возвращает (имя_формата, ориентация, (w, h)).
    """
    if abs(w_mm - h_mm) < 1.0:
        orientation = "квадратный"
    elif w_mm > h_mm:
        orientation = "альбомный"
    else:
        orientation = "книжный"

    w = min(w_mm, h_mm)
    h = max(w_mm, h_mm)

    # 1) Кратные A4 (проверяем первыми, когда узкая сторона в диапазоне 260–340)
    if 260.0 <= w <= 340.0:
        if 575.0 <= h <= 690.0:
            return "3×A4", orientation, (round(w_mm, 1), round(h_mm, 1))
        if 785.0 <= h <= 905.0:
            return "4×A4", orientation, (round(w_mm, 1), round(h_mm, 1))
        if 990.0 <= h <= 1120.0:
            return "5×A4", orientation, (round(w_mm, 1), round(h_mm, 1))

    # 2) Стандартные форматы по верхней границе (с запасом на поля/масштаб)
    # A4
    if w <= 245.0 and h <= 335.0:
        return "A4", orientation, (round(w_mm, 1), round(h_mm, 1))
    # A3 (включая скан 362.9×280.4 -> w=280.4, h=362.9)
    if (w <= 340.0 and h <= 465.0) or (w <= 290.0 and h <= 375.0):
        return "A3", orientation, (round(w_mm, 1), round(h_mm, 1))
    # A2
    if w <= 465.0 and h <= 650.0:
        return "A2", orientation, (round(w_mm, 1), round(h_mm, 1))
    # A1
    if w <= 645.0 and h <= 905.0:
        return "A1", orientation, (round(w_mm, 1), round(h_mm, 1))
    # A0
    if w <= 905.0 and h <= 1260.0:
        return "A0", orientation, (round(w_mm, 1), round(h_mm, 1))

    # 3) Всё остальное — прочее
    return "прочее", orientation, (round(w_mm, 1), round(h_mm, 1))


def analyze_pdf(path):
    results = []
    try:
        doc = fitz.open(path)
    except Exception as e:
        print(f"  [!] Не удалось открыть {path}: {e}")
        return results
    try:
        for page in doc:
            r = page.rect  # учитывает /Rotate
            w_mm = mm(r.width)
            h_mm = mm(r.height)
            results.append(classify_size(w_mm, h_mm))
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

    file_rows = {}
    file_order = []
    total_counter = Counter()
    other_sizes = Counter()
    bad_files = []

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
            for fmt, orient, dims in res:
                c[(fmt, orient)] += 1
                total_counter[(fmt, orient)] += 1
                if fmt == "прочее":
                    other_sizes[dims] += 1
            rel = os.path.relpath(full, root)
            file_rows[rel] = c
            file_order.append(rel)

    # ---- Консольный вывод ----
    total_pages = sum(total_counter.values())
    total_a4_eq = sum(
        cnt * A4_WEIGHT.get(fmt, 0) for (fmt, _), cnt in total_counter.items()
    )

    print("=" * 60)
    print(f"Файлов PDF:           {len(file_order)}")
    print(f"Страниц всего:        {total_pages}")
    print(f"Условных листов A4:   {total_a4_eq}")
    print(f"Не открылись:         {len(bad_files)}")
    print("=" * 60)
    print("\nРаспределение по форматам (по страницам):")
    print(f"{'Формат':<14}{'Ориентация':<14}{'Страниц':>10}{'Файлов':>10}")
    print("-" * 50)
    file_has = defaultdict(set)
    for rel, c in file_rows.items():
        for k in c:
            file_has[k].add(rel)

    for (fmt, orient), cnt in sorted(
        total_counter.items(), key=lambda x: (-x[1], x[0])
    ):
        print(f"{fmt:<14}{orient:<14}{cnt:>10}{len(file_has[(fmt, orient)]):>10}")

    if other_sizes:
        print("\nТоп «прочее» (мм × мм -> страниц):")
        for dims, cnt in other_sizes.most_common(20):
            print(f"  {dims[0]:>6.1f} × {dims[1]:<6.1f} -> {cnt}")

    if bad_files:
        print("\nНе удалось обработать:")
        for f in bad_files:
            print("  " + f)

    # ---- Excel ----
    def sort_key(k):
        fmt, orient = k
        order = {"A0": 0, "A1": 1, "A2": 2, "A3": 3, "A4": 4,
                 "3×A4": 5, "4×A4": 6, "5×A4": 7, "прочее": 8}
        o_idx = {"книжный": 0, "альбомный": 1, "квадратный": 2}.get(orient, 3)
        return (order.get(fmt, 99), o_idx, fmt)

    cols = sorted(total_counter.keys(), key=sort_key)
    col_titles = [f"{fmt} ({orient})" for fmt, orient in cols]

    wb = Workbook()
    ws = wb.active
    ws.title = "Форматы PDF"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    total_fill = PatternFill("solid", fgColor="FFF2CC")

    ws.cell(row=1, column=1, value="Файл").font = header_font
    ws.cell(row=1, column=1).fill = header_fill
    for i, title in enumerate(col_titles, start=2):
        c = ws.cell(row=1, column=i, value=title)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    col_total_pages = 2 + len(cols)
    col_a4_eq = col_total_pages + 1

    c = ws.cell(row=1, column=col_total_pages, value="Всего листов")
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", vertical="center")

    c = ws.cell(row=1, column=col_a4_eq, value="Условных листов A4")
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", vertical="center")

    r = 2
    for rel in file_order:
        c_counter = file_rows[rel]
        ws.cell(row=r, column=1, value=rel)
        for i, key in enumerate(cols, start=2):
            v = c_counter.get(key, 0)
            cell = ws.cell(row=r, column=i, value=v if v else None)
            cell.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=col_total_pages,
                value=sum(c_counter.values())).alignment = Alignment(horizontal="center")
        a4_eq = sum(
            cnt * A4_WEIGHT.get(fmt, 0)
            for (fmt, _), cnt in c_counter.items()
        )
        ws.cell(row=r, column=col_a4_eq,
                value=a4_eq).alignment = Alignment(horizontal="center")
        r += 1

    ws.cell(row=r, column=1, value="ИТОГО").font = Font(bold=True)
    for i, key in enumerate(cols, start=2):
        cell = ws.cell(row=r, column=i, value=total_counter.get(key, 0))
        cell.font = Font(bold=True)
        cell.fill = total_fill
        cell.alignment = Alignment(horizontal="center")
    cell = ws.cell(row=r, column=col_total_pages, value=total_pages)
    cell.font = Font(bold=True)
    cell.fill = total_fill
    cell.alignment = Alignment(horizontal="center")
    cell = ws.cell(row=r, column=col_a4_eq, value=total_a4_eq)
    cell.font = Font(bold=True)
    cell.fill = total_fill
    cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 55
    for i in range(2, col_a4_eq + 1):
        ws.column_dimensions[get_column_letter(i)].width = 14
    ws.freeze_panes = "B2"

    # Лист «Прочее»
    if other_sizes:
        ws2 = wb.create_sheet("Прочее (размеры)")
        ws2.cell(row=1, column=1, value="Ширина, мм").font = header_font
        ws2.cell(row=1, column=2, value="Высота, мм").font = header_font
        ws2.cell(row=1, column=3, value="Страниц").font = header_font
        for cc in range(1, 4):
            ws2.cell(row=1, column=cc).fill = header_fill
            ws2.cell(row=1, column=cc).alignment = Alignment(horizontal="center")
        rr = 2
        for (w_mm, h_mm), cnt in other_sizes.most_common():
            ws2.cell(row=rr, column=1, value=w_mm).alignment = Alignment(horizontal="center")
            ws2.cell(row=rr, column=2, value=h_mm).alignment = Alignment(horizontal="center")
            ws2.cell(row=rr, column=3, value=cnt).alignment = Alignment(horizontal="center")
            rr += 1
        ws2.column_dimensions["A"].width = 14
        ws2.column_dimensions["B"].width = 14
        ws2.column_dimensions["C"].width = 12

    # Лист «Ошибки»
    if bad_files:
        ws3 = wb.create_sheet("Ошибки")
        ws3.cell(row=1, column=1, value="Файл").font = header_font
        ws3.cell(row=1, column=1).fill = header_fill
        for i, f in enumerate(bad_files, start=2):
            ws3.cell(row=i, column=1, value=os.path.relpath(f, root))
        ws3.column_dimensions["A"].width = 80

    out_xlsx = os.path.join(root, "pdf_formats_report.xlsx")
    try:
        wb.save(out_xlsx)
        print(f"\nExcel-отчёт сохранён: {out_xlsx}")
    except Exception as e:
        print(f"\n[!] Не удалось сохранить Excel: {e}")

    # ---- CSV (дополнительно, с условными листами A4) ----
    out_csv = os.path.join(root, "pdf_formats_report.csv")
    try:
        with open(out_csv, "w", newline="", encoding="utf-8-sig") as f:
            w_csv = csv.writer(f, delimiter=";")
            header = ["Файл"] + col_titles + ["Всего листов", "Условных листов A4"]
            w_csv.writerow(header)
            for rel in file_order:
                c_counter = file_rows[rel]
                row = [rel]
                for key in cols:
                    row.append(c_counter.get(key, 0))
                row.append(sum(c_counter.values()))
                row.append(sum(
                    cnt * A4_WEIGHT.get(fmt, 0)
                    for (fmt, _), cnt in c_counter.items()
                ))
                w_csv.writerow(row)
            # итог
            total_row = ["ИТОГО"]
            for key in cols:
                total_row.append(total_counter.get(key, 0))
            total_row.append(total_pages)
            total_row.append(total_a4_eq)
            w_csv.writerow(total_row)
        print(f"CSV-отчёт сохранён:    {out_csv}")
    except Exception as e:
        print(f"\n[!] Не удалось сохранить CSV: {e}")

    if getattr(sys, "frozen", False):
        input("\nНажмите Enter для выхода...")


if __name__ == "__main__":
    main()
