# -*- coding: utf-8 -*-
"""
pdf_format_counter.py
Классификация форматов PDF: A0..A4 и кратные A4 (N×M×A4, N*M>=3).
Устойчиво к отклонениям (AutoCAD, сканы, поля): сравнение по площади,
соотношению сторон и относительному отклонению сторон.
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

PT_TO_MM = 25.4 / 72.0

# Стандарты A-серии (портрет: короткая, длинная, мм)
A_STD = {
    "A0": (841.0, 1189.0),
    "A1": (594.0, 841.0),
    "A2": (420.0, 594.0),
    "A3": (297.0, 420.0),
    "A4": (210.0, 297.0),
}

A4_SHORT = 210.0
A4_LONG = 297.0

# Пороги (относительные)
AREA_TOL = 0.12       # ±12% по площади
RATIO_TOL = 0.10      # ±10% по соотношению сторон
SIDE_TOL_REL = 0.12   # ±12% по каждой стороне (относительно целевой)
SIDE_TOL_ABS = 15.0   # и не более ±15 мм по стороне


def mm(v_pt):
    return v_pt * PT_TO_MM


def _candidates():
    """Список всех целевых прямоугольников: (имя, short, long)."""
    cands = []
    for name, (s, l) in A_STD.items():
        cands.append((name, s, l))
    # кратные A4: N*M >= 3, исключаем 2×A4
    for n in range(1, 11):
        for m in range(1, 11):
            if n * m < 3:
                continue
            ts = n * A4_SHORT
            tl = m * A4_LONG
            if ts > tl:
                ts, tl = tl, ts
            if m == 1:
                fmt = f"{n}×A4"
            elif n == 1:
                fmt = f"{m}×A4"
            else:
                fmt = f"{n}×{m}×A4"
            cands.append((fmt, ts, tl))
    return cands


CANDIDATES = _candidates()


def classify_size(w_mm, h_mm):
    """
    Возвращает (имя_формата, ориентация, (w, h)).
    """
    if abs(w_mm - h_mm) < 1.0:
        orientation = "квадратный"
    elif w_mm > h_mm:
        orientation = "альбомный"
    else:
        orientation = "книжный"

    short, long_ = (w_mm, h_mm) if w_mm <= h_mm else (h_mm, w_mm)
    area = short * long_
    ratio = long_ / short if short > 0 else 0

    best = None  # (error, name)
    for name, ts, tl in CANDIDATES:
        t_area = ts * tl
        t_ratio = tl / ts

        # Отклонение по площади
        d_area = abs(area - t_area) / t_area
        if d_area > AREA_TOL:
            continue

        # Отклонение по соотношению сторон
        d_ratio = abs(ratio - t_ratio) / t_ratio
        if d_ratio > RATIO_TOL:
            continue

        # Отклонение по каждой стороне (относительное и абсолютное)
        d_side_s = abs(short - ts)
        d_side_l = abs(long_ - tl)
        if d_side_s > max(ts * SIDE_TOL_REL, SIDE_TOL_ABS):
            continue
        if d_side_l > max(tl * SIDE_TOL_REL, SIDE_TOL_ABS):
            continue

        # Суммарная ошибка — чем меньше, тем лучше
        err = (d_area * 2.0
               + d_ratio * 2.0
               + (d_side_s / ts + d_side_l / tl) * 1.0)

        # Небольшой бонус стандартам A0..A4 перед кратными A4,
        # чтобы 297×420 всегда был A3, а не 2×A4
        if name in A_STD:
            err *= 0.9

        if best is None or err < best[0]:
            best = (err, name)

    if best is None:
        return "прочее", orientation, (round(w_mm, 1), round(h_mm, 1))
    return best[1], orientation, (round(w_mm, 1), round(h_mm, 1))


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
"09:10"
root = os.path.dirname(sys.executable)
    else:
        root = os.path.dirname(os.path.abspath(__file__))

    print(f"Сканирую папку: {root}\n")

    page_counter = Counter()
    file_has = defaultdict(set)
    total_files = 0
    total_pages = 0
    mixed_files = 0
    bad_files = []
    other_sizes = Counter()

    for dirpath, _, filenames in os.walk(root):
        for fn in filenames:
            if not fn.lower().endswith(".pdf"):
                continue
            full = os.path.join(dirpath, fn)
            res = analyze_pdf(full)
            if not res:
                bad_files.append(full)
                continue
            total_files += 1
            total_pages += len(res)
            formats_in_file = set()
            for fmt, orient, dims in res:
                key = (fmt, orient)
                page_counter[key] += 1
                file_has[key].add(full)
                formats_in_file.add(key)
                if fmt == "прочее":
                    other_sizes[dims] += 1
            if len(formats_in_file) > 1:
                mixed_files += 1

    print("=" * 60)
    print(f"Файлов PDF:           {total_files}")
    print(f"Страниц всего:        {total_pages}")
    print(f"Смешанных файлов:     {mixed_files}")
    print(f"Не открылись:         {len(bad_files)}")
    print("=" * 60)
    print("\nРаспределение по форматам (по страницам):\n")
    print(f"{'Формат':<14}{'Ориентация':<14}{'Страниц':>10}{'Файлов':>10}")
    print("-" * 50)
    for (fmt, orient), cnt in sorted(page_counter.items(), key=lambda x: (-x[1], x[0])):
        print(f"{fmt:<14}{orient:<14}{cnt:>10}{len(file_has[(fmt, orient)]):>10}")

    if other_sizes:
        print("\nРазмеры, не попавшие ни в A0–A4, ни в N×A4 (N≥3) (мм × мм -> страниц):")
        for dims, cnt in other_sizes.most_common(30):
            print(f"  {dims[0]:>6.1f} × {dims[1]:<6.1f} -> {cnt}")

    if bad_files:
        print("\nНе удалось обработать:")
        for f in bad_files:
            print("  " + f)

    out_csv = os.path.join(root, "pdf_formats_report.csv")
    try:
        with open(out_csv, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["Формат", "Ориентация", "Страниц", "Файлов"])
            for (fmt, orient), cnt in sorted(page_counter.items(), key=lambda x: (-x[1], x[0])):
                w.writerow([fmt, orient, cnt, len(file_has[(fmt, orient)])])
        print(f"\nОтчёт сохранён: {out_csv}")
    except Exception as e:
        print(f"\n[!] Не удалось сохранить CSV: {e}")

    if getattr(sys, "frozen", False):
        input("\nНажмите Enter для выхода...")


if __name__ == "__main__":
    main()
