"""
Заменяет слова из словаря REPLACEMENTS во всех .xlsx файлах
из папки input/ и сохраняет результат в output/.

Запуск:  python3 main.py
Словарь: правится в replacements.py
"""

import re
import sys
from pathlib import Path

from openpyxl import load_workbook

from replacements import CASE_SENSITIVE, REPLACEMENTS

BASE_DIR = Path(__file__).parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"


def replace_in_text(text: str) -> tuple[str, int]:
    """Возвращает (новый_текст, количество_замен)."""
    result = text
    total = 0
    if CASE_SENSITIVE:
        for old, new in REPLACEMENTS.items():
            if old and old in result:
                total += result.count(old)
                result = result.replace(old, new)
    else:
        for old, new in REPLACEMENTS.items():
            if not old:
                continue
            pattern = re.compile(re.escape(old), re.IGNORECASE)
            matches = pattern.findall(result)
            if matches:
                total += len(matches)
                result = pattern.sub(new, result)
    return result, total


def _coerce_back(original, new_text: str):
    """Если исходное значение было числом и результат снова парсится как число —
    возвращаем число того же типа. Иначе оставляем строкой."""
    if isinstance(original, bool):
        return new_text
    if isinstance(original, int):
        try:
            return int(new_text)
        except ValueError:
            return new_text
    if isinstance(original, float):
        try:
            return float(new_text)
        except ValueError:
            return new_text
    return new_text


def process_file(src: Path, dst: Path) -> tuple[int, int]:
    """Обрабатывает один файл. Возвращает (изменённых_ячеек, всего_замен)."""
    wb = load_workbook(src)
    cells_changed = 0
    replacements_made = 0

    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value
                if value is None or isinstance(value, bool):
                    continue
                if isinstance(value, str):
                    new_text, count = replace_in_text(value)
                    if count > 0:
                        cell.value = new_text
                        cells_changed += 1
                        replacements_made += count
                elif isinstance(value, (int, float)):
                    new_text, count = replace_in_text(str(value))
                    if count > 0:
                        cell.value = _coerce_back(value, new_text)
                        cells_changed += 1
                        replacements_made += count

    wb.save(dst)
    return cells_changed, replacements_made


def main() -> int:
    INPUT_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)

    if not REPLACEMENTS:
        print("WARN: словарь REPLACEMENTS пуст. Заполни replacements.py.")
        return 1

    files = sorted(
        p for p in INPUT_DIR.glob("*.xlsx")
        if not p.name.startswith("~$")  # пропускаем временные файлы Excel
    )
    if not files:
        print(f"В папке {INPUT_DIR} нет .xlsx файлов.")
        return 0

    print(f"Файлов на входе: {len(files)}")
    print(f"Записей в словаре: {len(REPLACEMENTS)}")
    print(f"Регистрозависимый поиск: {CASE_SENSITIVE}")
    print("-" * 50)

    total_cells = 0
    total_replacements = 0
    failed = 0

    for src in files:
        dst = OUTPUT_DIR / src.name
        try:
            cells, repls = process_file(src, dst)
            total_cells += cells
            total_replacements += repls
            print(f"[OK]   {src.name}: ячеек {cells}, замен {repls}")
        except Exception as e:
            failed += 1
            print(f"[FAIL] {src.name}: {e}")

    print("-" * 50)
    print(f"Итого: ячеек изменено {total_cells}, всего замен {total_replacements}")
    print(f"Результат: {OUTPUT_DIR}")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
