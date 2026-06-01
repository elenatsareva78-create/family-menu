#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Синхронизация полей ввода: Excel (жёлтые ячейки) ↔ txt (маркеры)."""

from __future__ import annotations

import re
import sys
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None  # type: ignore

FOLDER = Path(__file__).resolve().parent
INPUT_XLSX = FOLDER / "1-ввести-данные.xlsx"
MENU_XLSX = FOLDER / "4-меню-на-неделю.xlsx"
SHEET = "Ввод"

FILES = {
    "ostatki": FOLDER / "_sync-остатки.txt",
    "gemini_req": FOLDER / "2-скопировать-запрос-для-ии.txt",
    "gemini_rep": FOLDER / "_sync-gemini-ответ.txt",
}

_PATH_MIGRATIONS: tuple[tuple[Path, Path], ...] = (
    (FOLDER / "0-ввод-данных.xlsx", INPUT_XLSX),
    (FOLDER / "1-ввод-данных.xlsx", INPUT_XLSX),
    (FOLDER / "3-gemini-app-запрос.txt", FILES["gemini_req"]),
    (FOLDER / "3-создать-запрос-для-ии.txt", FILES["gemini_req"]),
    (FOLDER / "Меню на неделю.xlsx", MENU_XLSX),
    (FOLDER / "Меню на неделю.xlsx.bak", MENU_XLSX.with_suffix(".xlsx.bak")),
    (FOLDER / "МЕНЮ НА НЕДЕЛЮ ИТОГ.xlsx", MENU_XLSX),
    (FOLDER / "3-меню-на-неделю.xlsx", MENU_XLSX),
    (FOLDER / "3-меню-на-неделю.xlsx.bak", MENU_XLSX.with_suffix(".xlsx.bak")),
    (FOLDER / "МЕНЮ НА НЕДЕЛЮ ИТОГ.xlsx.bak", MENU_XLSX.with_suffix(".xlsx.bak")),
    (FOLDER / "записать-меню.bat", FOLDER / "3-записать-меню.bat"),
    (FOLDER / "4-записать-меню-в-excel.bat", FOLDER / "3-записать-меню.bat"),
    (FOLDER / "4-составить-список-покупок.bat", FOLDER / "5-составить-список-покупок.bat"),
    (FOLDER / "НОМЕРА.txt", FOLDER / "ПОРЯДОК-ДЕЙСТВИЙ.txt"),
    (FOLDER / "ОБРАБОТЧИКИ.txt", FOLDER / "ХЭНДЛЕРС.txt"),
)

FIELDS = {
    "OSTATKI": {"title": "ОСТАТКИ", "hint": "Текст из Telegram / Max"},
    "DNI": {
        "title": "ДНИ И СТРОКИ",
        "hint": "Заполняется автоматически (файл 2 или 3-записать-меню.bat)",
    },
    "BLUDA": {
        "title": "ПРЕДЫДУЩИЕ БЛЮДА",
        "hint": "3–5 последних блюд (можно оставить пустым — подставится само)",
    },
    "JSON": {
        "title": "JSON ИЗ ЧАТА",
        "hint": "Вставьте ответ → 3-записать-меню.bat → откройте файл 4",
    },
}

# Ячейки Excel: метка | жёлтое поле (merged)
EXCEL_ROWS = {
    "OSTATKI": 3,
    "DNI": 12,
    "BLUDA": 21,
    "JSON": 30,
}
EXCEL_HEIGHT = {"OSTATKI": 8, "DNI": 7, "BLUDA": 5, "JSON": 14}

YELLOW = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
LABEL_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
TITLE_FONT = Font(bold=True, size=14, color="1F4E79")
LABEL_FONT = Font(bold=True, size=11, color="C00000")
HINT_FONT = Font(italic=True, size=10, color="666666")
WRAP = Alignment(wrap_text=True, vertical="top")

MARKER_RE = re.compile(
    r"###FILL:START:(?P<name>[A-Z]+)###\s*(?P<body>.*?)\s*###FILL:END:\1###",
    re.DOTALL,
)

GEMINI_TEMPLATE = """Составь меню на 7 дней для семьи: Елена, муж Сергей, сын Егор.

Ответ — ТОЛЬКО JSON-массив из 7 объектов, без markdown:
[
  {{"cook": "...", "prep": "...", "ingredients": "..."}},
  ...
]

=== ФОРМАТ cook (ОБЯЗАТЕЛЬНО) ===

Колонка cook = что ПРИГОТОВИТЬ в этот день. Только названия блюд через запятую.

ПРАВИЛЬНО:
- "Пюре с котлетами, морковь по-корейски"
- "Суп куриный с макарошками, плов"
- "Борщ, макароны с тефтелями"

НЕЛЬЗЯ:
- "Завтрак: ... Обед: ... Ужин: ..."
- кто что ест, остатки, «доели», расписание по времени суток

Если только доедание без готовки — cook: ""

Поля:
- prep — разморозить, подготовить накануне. Не нужно: ""
- ingredients — только докупить для новых блюд. Доедание: ""

Правила семьи (учитывай мысленно, в cook не расписывай):
- Суп 1 раз на 2–3 дня.
- На ужин — второе блюдо, не только суп.
- Сергей: суп на завтрак в будни; на работу — второе с подливой.
- Егор: без рыбы, грибов, яиц отдельно, крупных кусков. Рыба не общее блюдо.
- Утренней готовки нет.
- Блюда из семейного списка: борщ, куриный суп, суп с фрикадельками, макароны по-флотски, плов, котлеты с пюре, рис с куриной подливкой, гречка с тефтелями/гуляшом, бефстроганов и т.д.

ДНИ ДЛЯ ЗАПОЛНЕНИЯ (7 строк, в этом порядке):
{dni}

ОСТАТКИ (использовать в первую очередь):
{ostatki}

ПРЕДЫДУЩИЕ БЛЮДА В ТАБЛИЦЕ (не повторять подряд):
{bluda}
"""


def _need_openpyxl() -> None:
    if openpyxl is None:
        print("Установите openpyxl: py -3 -m pip install openpyxl")
        sys.exit(1)


_JUNK_MARKERS: dict[str, tuple[str, ...]] = {
    "BLUDA": (
        "Составь меню",
        "JSON-массив",
        "ДНИ ДЛЯ ЗАПОЛНЕНИЯ",
        "ОСТАТКИ (использовать",
        "=== ФОРМАТ cook",
        "ПРАВИЛЬНО:",
        "Файл 2 —",
        "Файл 3 —",
    ),
    "OSTATKI": (
        "Составь меню",
        "JSON-массив",
        "ДНИ ДЛЯ ЗАПОЛНЕНИЯ",
    ),
}


def field_is_valid(name: str, value: str) -> bool:
    if not value or not value.strip():
        return False
    if value.startswith("<<") and value.endswith(">>"):
        return False
    for marker in _JUNK_MARKERS.get(name, ()):
        if marker in value:
            return False
    if name == "BLUDA" and len(value) > 350:
        return False
    return True


def sanitize_field(name: str, value: str) -> str:
    return value.strip() if field_is_valid(name, value) else ""


def extract_field(text: str, name: str) -> str:
    if not text:
        return ""
    for m in MARKER_RE.finditer(text):
        if m.group("name") == name:
            body = m.group("body").strip()
            if body.startswith("<<") and body.endswith(">>"):
                return ""
            return body
    # Старый файл без маркеров — весь текст (кроме декора)
    lines = []
    for ln in text.splitlines():
        s = ln.strip()
        if s.startswith("╔") or s.startswith("╚") or s.startswith("║"):
            continue
        if s.startswith("═") or s.startswith("🟡"):
            continue
        if s.startswith("<<") and s.endswith(">>"):
            continue
        lines.append(ln)
    cleaned = "\n".join(lines).strip()
    if name == "JSON" and "[" in cleaned:
        start, end = cleaned.find("["), cleaned.rfind("]")
        if start != -1 and end != -1:
            return cleaned[start : end + 1].strip()
    return cleaned


def extract_all_fields(text: str) -> dict[str, str]:
    found = {m.group("name"): m.group("body").strip() for m in MARKER_RE.finditer(text)}
    if found:
        return found
    return {}


def wrap_field(name: str, body: str) -> str:
    meta = FIELDS[name]
    body = body.strip()
    if not body:
        body = f"<< {meta['hint']} >>"
    box_top = "╔" + "═" * 54 + "╗"
    box_mid = f"║  🟡 {meta['title']:<49} ║"
    box_bot = "╚" + "═" * 54 + "╝"
    return (
        f"{box_top}\n"
        f"{box_mid}\n"
        f"║  {meta['hint']:<52} ║\n"
        f"{box_bot}\n"
        f"###FILL:START:{name}###\n"
        f"{body}\n"
        f"###FILL:END:{name}###\n"
    )


def read_field_from_file(path: Path, name: str) -> str:
    if not path.exists():
        return ""
    return extract_field(path.read_text(encoding="utf-8"), name)


def load_fields_from_txt() -> dict[str, str]:
    ostatki_raw = (
        FILES["ostatki"].read_text(encoding="utf-8") if FILES["ostatki"].exists() else ""
    )
    if "###FILL:START:OSTATKI###" in ostatki_raw:
        ostatki = extract_field(ostatki_raw, "OSTATKI")
    else:
        ostatki = ostatki_raw.strip()

    req = FILES["gemini_req"].read_text(encoding="utf-8") if FILES["gemini_req"].exists() else ""
    rep = FILES["gemini_rep"].read_text(encoding="utf-8") if FILES["gemini_rep"].exists() else ""

    return {
        "OSTATKI": ostatki,
        "DNI": read_field_from_file(FILES["gemini_req"], "DNI")
        or _extract_legacy(req, "ДНИ ДЛЯ ЗАПОЛНЕНИЯ", "ОСТАТКИ"),
        "BLUDA": read_field_from_file(FILES["gemini_req"], "BLUDA")
        or _extract_legacy(req, "ПРЕДЫДУЩИЕ БЛЮДА", None),
        "JSON": read_field_from_file(FILES["gemini_rep"], "JSON") or rep.strip(),
    }


def _extract_legacy(text: str, start_hdr: str, end_hdr: str | None) -> str:
    if start_hdr not in text:
        return ""
    part = text.split(start_hdr, 1)[1]
    if end_hdr and end_hdr in part:
        part = part.split(end_hdr, 1)[0]
    lines = []
    for ln in part.splitlines():
        s = ln.strip()
        if s.startswith("<<") or s.startswith("Пример:"):
            continue
        if re.match(r"^\d+\.\s+\d{2}\.\d{2}", s) and "строка" in s and not lines:
            continue
        lines.append(ln)
    return "\n".join(lines).strip()


def write_txt_files(data: dict[str, str]) -> None:
    FILES["ostatki"].write_text(
        wrap_field("OSTATKI", data.get("OSTATKI", "")) + "\n",
        encoding="utf-8",
    )

    gemini = GEMINI_TEMPLATE.format(
        dni=data.get("DNI") or "<< даты подставятся автоматически >>",
        ostatki=data.get("OSTATKI") or "<< вставьте остатки в файл 1, жёлтая ячейка ОСТАТКИ >>",
        bluda=data.get("BLUDA") or "<< подставится из файла 3 при шаге 2 >>",
    )
    header = (
        "══════════════════════════════════════════════════════\n"
        "  Файл 2 — скопируйте ВЕСЬ текст ниже в чат с ИИ\n"
        "  (данные из 1-ввести-данные.xlsx)\n"
        "══════════════════════════════════════════════════════\n\n"
    )
    FILES["gemini_req"].write_text(header + gemini, encoding="utf-8")

    json_body = data.get("JSON", "").strip()
    if json_body and not json_body.startswith("["):
        json_body = ""
    if json_body:
        try:
            import json as _json

            probe = json_body if json_body.rstrip().endswith("]") else json_body.rstrip().rstrip(",") + "\n]"
            start = probe.find("[")
            _json.loads(probe[start:])
        except Exception:
            print(
                "ВНИМАНИЕ: JSON в Excel некорректен. "
                "Проверьте жёлтую ячейку — нужны 7 объектов и закрывающая ]."
            )
    FILES["gemini_rep"].write_text(wrap_field("JSON", json_body) + "\n", encoding="utf-8")


def _cell_value(ws, row: int) -> str:
    val = ws.cell(row=row, column=2).value
    if val is None:
        return ""
    return str(val).strip()


def _set_cell_value(ws, row: int, height: int, value: str) -> None:
    end_row = row + height - 1
    merge = f"B{row}:B{end_row}"
    for rng in list(ws.merged_cells.ranges):
        if str(rng) == merge or str(rng).startswith(f"B{row}:B"):
            ws.unmerge_cells(str(rng))
    ws.merge_cells(merge)
    cell = ws.cell(row=row, column=2, value=value)
    cell.fill = YELLOW
    cell.font = Font(size=11)
    cell.alignment = WRAP


def create_workbook(initial: dict[str, str] | None = None) -> None:
    _need_openpyxl()
    initial = initial or load_fields_from_txt()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 72

    ws["A1"] = "Редактируйте только ЖЁЛТЫЕ ячейки (колонка B)"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:B1")

    for key in ("OSTATKI", "DNI", "BLUDA", "JSON"):
        meta = FIELDS[key]
        data_row = EXCEL_ROWS[key]
        height = EXCEL_HEIGHT[key]
        ws.cell(row=data_row - 2, column=1, value=meta["title"]).font = LABEL_FONT
        ws.cell(row=data_row - 2, column=1).fill = LABEL_FILL
        ws.cell(row=data_row - 1, column=1, value=meta["hint"]).font = HINT_FONT
        _set_cell_value(ws, data_row, height, initial.get(key, ""))

    wb.save(INPUT_XLSX)
    print(f"Создан {INPUT_XLSX.name}")


def read_workbook_fields() -> dict[str, str]:
    _need_openpyxl()
    if not INPUT_XLSX.exists():
        return load_fields_from_txt()
    wb = openpyxl.load_workbook(INPUT_XLSX, data_only=True)
    ws = wb[SHEET]
    data = {key: _cell_value(ws, EXCEL_ROWS[key]) for key in FIELDS}
    wb.close()
    for key, val in data.items():
        if val.startswith("<<") and val.endswith(">>"):
            data[key] = ""
        else:
            data[key] = sanitize_field(key, val)
    if not data.get("OSTATKI") and FILES["ostatki"].exists():
        data["OSTATKI"] = sanitize_field(
            "OSTATKI", extract_field(FILES["ostatki"].read_text(encoding="utf-8"), "OSTATKI")
        )
    return data


def pull() -> None:
    """txt → Excel (если правили txt)."""
    _need_openpyxl()
    data = load_fields_from_txt()
    if INPUT_XLSX.exists():
        wb = openpyxl.load_workbook(INPUT_XLSX)
        ws = wb[SHEET]
        for key, row in EXCEL_ROWS.items():
            height = EXCEL_HEIGHT[key]
            val = data.get(key, "")
            _set_cell_value(ws, row, height, val)
        wb.save(INPUT_XLSX)
        wb.close()
        print("Excel обновлён из txt.")
    else:
        create_workbook(data)


def update_dates_from_menu() -> None:
    """Подставить даты (и при необходимости прошлые блюда) в 1-ввести-данные.xlsx."""
    _need_openpyxl()
    migrate_paths()
    if not MENU_XLSX.exists():
        print(f"Не найден {MENU_XLSX.name}")
        print("Скачайте таблицу из Google Drive и сохраните под этим именем.")
        sys.exit(1)
    if not INPUT_XLSX.exists():
        create_workbook()

    from menu_generator import analyze_excel, bluda_from_recent_menu, format_dni_text

    start_row, last_filled, slots, recent_menu = analyze_excel(MENU_XLSX)
    dni_text = format_dni_text(start_row, last_filled, slots)

    wb = openpyxl.load_workbook(INPUT_XLSX)
    ws = wb[SHEET]
    _set_cell_value(ws, EXCEL_ROWS["DNI"], EXCEL_HEIGHT["DNI"], dni_text)

    current_bluda = _cell_value(ws, EXCEL_ROWS["BLUDA"])
    bluda = bluda_from_recent_menu(recent_menu)
    if not bluda:
        bluda = "(нет предыдущих записей в таблице)"
    if not field_is_valid("BLUDA", current_bluda) or bluda != current_bluda:
        _set_cell_value(ws, EXCEL_ROWS["BLUDA"], EXCEL_HEIGHT["BLUDA"], bluda)
        if not field_is_valid("BLUDA", current_bluda):
            print("Ячейка «ПРЕДЫДУЩИЕ БЛЮДА» была с ошибкой — подставлено из файла 3.")

    try:
        wb.save(INPUT_XLSX)
    except PermissionError:
        wb.close()
        print(f"Закройте Excel: {INPUT_XLSX.name} — файл открыт, сохранить даты не удалось.")
        sys.exit(1)
    wb.close()
    print(f"Даты записаны в {INPUT_XLSX.name} (строка {start_row}, дней: {len(slots)})")


def sync() -> None:
    """Excel → txt (перед запуском скриптов)."""
    migrate_paths()
    if not INPUT_XLSX.exists():
        create_workbook()
    data = read_workbook_fields()
    write_txt_files(data)
    print(f"Обновлён {FILES['gemini_req'].name} из Excel.")


def prepare_request() -> None:
    """Даты из меню → Excel → txt для копирования в чат."""
    update_dates_from_menu()
    sync()


def migrate_paths() -> None:
    for old, new in _PATH_MIGRATIONS:
        if not old.exists() or old.resolve() == new.resolve():
            continue
        if new.exists():
            print(f"Удаляю старое имя: {old.name}")
            old.unlink()
        else:
            print(f"Переименовываю: {old.name} → {new.name}")
            old.rename(new)


def ensure() -> None:
    migrate_paths()
    old_ostatki = FOLDER / "1-остатки-диктовка.txt"
    if old_ostatki.exists() and not FILES["ostatki"].exists():
        old_ostatki.rename(FILES["ostatki"])
    old_json = FOLDER / "4-gemini-ответ.txt"
    if old_json.exists() and not FILES["gemini_rep"].exists():
        old_json.rename(FILES["gemini_rep"])
    if not INPUT_XLSX.exists():
        create_workbook()


def main() -> None:
    if len(sys.argv) < 2:
        print(
            "Использование: input_sync.py ensure | sync | pull | create | "
            "update-dates | prepare-request"
        )
        sys.exit(1)
    cmd = sys.argv[1].lower()
    if cmd == "ensure":
        ensure()
    elif cmd == "sync":
        sync()
    elif cmd == "pull":
        pull()
    elif cmd == "create":
        create_workbook()
    elif cmd == "update-dates":
        update_dates_from_menu()
    elif cmd == "prepare-request":
        prepare_request()
    else:
        print(f"Неизвестная команда: {cmd}")
        sys.exit(1)


if __name__ == "__main__":
    main()
