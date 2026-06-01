#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Генератор семейного меню через Gemini API.
Записывает меню в Excel «4-меню-на-неделю.xlsx», продолжая с последней заполненной строки.

Запуск: run-menu.bat (API) или 3-записать-меню.bat
Список покупок: 5-составить-список-покупок.bat
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import time
import urllib.error
import urllib.request
from copy import copy
from datetime import date, datetime
from pathlib import Path

try:
    import openpyxl
    from openpyxl.worksheet.worksheet import Worksheet
except ImportError:
    openpyxl = None  # type: ignore
    Worksheet = None  # type: ignore

NAMES = {
    "prompt": "prompt.txt",
    "format": "format-output.txt",
    "leftovers": "_sync-остатки.txt",
    "excel": "4-меню-на-неделю.xlsx",
    "menu_out": "меню-результат.txt",
    "shopping_out": "список-покупок.txt",
    "gemini_reply": "_sync-gemini-ответ.txt",
    "journal": "журнал-запусков.txt",
}

MENU_SHEET = "Меню на неделю"
REF_SHEETS = ("Рецепты и ингредиенты",)
COL_DATE, COL_DAY, COL_COOK, COL_PREP, COL_ING = 1, 2, 3, 4, 5
DAYS_TO_FILL = 7
SCAN_MAX_ROW = 600

TEMPLATE_MARKERS = (
    "вставьте сюда текст",
    "пример:",
    "борщ три порции",
    "# вставьте",
)


def load_config(folder: Path) -> dict:
    cfg_path = folder / "config.json"
    if not cfg_path.exists():
        print(f"Создайте config.json (скопируйте из config.json.example)")
        print(f"Путь: {cfg_path}")
        sys.exit(1)
    with cfg_path.open(encoding="utf-8") as f:
        cfg = json.load(f)
    key = cfg.get("gemini_api_key", "").strip()
    if not key or key == "ВСТАВЬТЕ_КЛЮЧ_СЮДА":
        print("В config.json укажите gemini_api_key")
        print("Ключ: https://aistudio.google.com/apikey")
        sys.exit(1)
    return cfg


def read_text(path: Path) -> str:
    if not path.exists():
        return ""
    return path.read_text(encoding="utf-8").strip()


def read_user_input(path: Path, field: str | None = None) -> str:
    raw = read_text(path)
    if not raw or not field or "###FILL:START:" not in raw:
        return raw
    try:
        from input_sync import extract_field

        return extract_field(raw, field)
    except ImportError:
        return raw


def leftovers_is_empty(text: str) -> bool:
    if not text:
        return True
    lines = [
        ln.strip()
        for ln in text.splitlines()
        if ln.strip() and not ln.strip().startswith("#")
    ]
    if not lines:
        return True
    joined = " ".join(lines).lower()
    if joined.startswith("<<") and joined.endswith(">>"):
        return True
    return any(m in joined for m in TEMPLATE_MARKERS) and len(lines) <= 3


def format_cell_date(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    return str(value).strip()


def excel_reference_text(path: Path, max_rows: int = 40) -> str:
    if openpyxl is None or not path.exists():
        return ""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    parts: list[str] = []
    for sheet_name in REF_SHEETS:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        parts.append(f"\n=== {sheet_name} ===")
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= max_rows:
                parts.append("...")
                break
            cells = ["" if c is None else str(c) for c in row]
            if any(cells):
                parts.append(" | ".join(cells))
    wb.close()
    return "\n".join(parts)


def get_menu_worksheet(wb):
    if MENU_SHEET in wb.sheetnames:
        return wb[MENU_SHEET]
    return wb[wb.sheetnames[0]]


def cell_has_text(value) -> bool:
    return value is not None and str(value).strip() != ""


def scan_limit(ws: Worksheet) -> int:
    """До какой строки смотреть (даты в A или текст в C)."""
    limit = ws.max_row or 1
    for row in range(2, SCAN_MAX_ROW + 1):
        if cell_has_text(ws.cell(row=row, column=COL_DATE).value) or cell_has_text(
            ws.cell(row=row, column=COL_COOK).value
        ):
            limit = row
    return min(max(limit + 30, ws.max_row or 1), SCAN_MAX_ROW)


def find_start_row(ws: Worksheet) -> tuple[int, int]:
    """
    Первая свободная строка в колонке C (что готовим).
    Ищем ПОСЛЕ последней заполненной C — не первую дыру в середине таблицы.
    Возвращает (start_row, last_filled_row).
    """
    end = scan_limit(ws)
    last_filled = 1
    for row in range(2, end + 1):
        if cell_has_text(ws.cell(row=row, column=COL_COOK).value):
            last_filled = row

    start = last_filled + 1
    while start <= end and cell_has_text(ws.cell(row=start, column=COL_COOK).value):
        start += 1

    return start, last_filled


def get_week_slots(ws: Worksheet, start_row: int, count: int = DAYS_TO_FILL) -> list[dict]:
    slots: list[dict] = []
    row = start_row
    while len(slots) < count and row <= ws.max_row + 20:
        date_val = ws.cell(row=row, column=COL_DATE).value
        day_val = ws.cell(row=row, column=COL_DAY).value
        cook = ws.cell(row=row, column=COL_COOK).value
        if cook and str(cook).strip():
            row += 1
            continue
        if date_val or day_val or len(slots) > 0:
            slots.append(
                {
                    "row": row,
                    "date": format_cell_date(date_val),
                    "day": "" if day_val is None else str(day_val).strip(),
                }
            )
        row += 1
    return slots


def get_recent_menu(ws: Worksheet, before_row: int, count: int = 5) -> str:
    rows: list[str] = []
    for row in range(before_row - 1, 1, -1):
        cook = ws.cell(row=row, column=COL_COOK).value
        if not cook or not str(cook).strip():
            continue
        date_s = format_cell_date(ws.cell(row=row, column=COL_DATE).value)
        day_s = ws.cell(row=row, column=COL_DAY).value or ""
        prep = ws.cell(row=row, column=COL_PREP).value or ""
        ing = ws.cell(row=row, column=COL_ING).value or ""
        rows.append(f"{date_s} {day_s}: {cook} | {prep} | {ing}")
        if len(rows) >= count:
            break
    rows.reverse()
    return "\n".join(rows) if rows else "(нет предыдущих записей)"


def copy_row_style(ws: Worksheet, src_row: int, dst_row: int) -> None:
    for col in (COL_COOK, COL_PREP, COL_ING):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)
        if src.has_style:
            dst.font = copy(src.font)
            dst.border = copy(src.border)
            dst.fill = copy(src.fill)
            dst.number_format = copy(src.number_format)
            dst.protection = copy(src.protection)
            dst.alignment = copy(src.alignment)


def write_menu_to_excel(path: Path, slots: list[dict], items: list[dict]) -> None:
    if openpyxl is None:
        raise RuntimeError("Установите openpyxl: pip install openpyxl")

    backup = path.with_suffix(".xlsx.bak")
    shutil.copy2(path, backup)
    print(f"Резервная копия: {backup}")

    wb = openpyxl.load_workbook(path)
    ws = get_menu_worksheet(wb)
    style_row = max(2, slots[0]["row"] - 1)

    for slot, item in zip(slots, items):
        row = slot["row"]
        copy_row_style(ws, style_row, row)
        ws.cell(row=row, column=COL_COOK, value=item.get("cook", ""))
        ws.cell(row=row, column=COL_PREP, value=item.get("prep", ""))
        ws.cell(row=row, column=COL_ING, value=item.get("ingredients", ""))
        print(
            f"  строка {row}: {slot.get('date', '')} {slot.get('day', '')} — "
            f"{item.get('cook', '')[:50]}"
        )

    wb.save(path)
    wb.close()
    print(f"Excel обновлён: {path}")


def parse_menu_json(text: str, expected: int) -> list[dict]:
    cleaned = text.strip()
    fence = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", cleaned)
    if fence:
        cleaned = fence.group(1).strip()
    start = cleaned.find("[")
    if start == -1:
        raise RuntimeError(
            "В ответе нет JSON-массива (нет символа [). "
            "Вставьте в файл 1 только массив из 7 объектов {cook, prep, ingredients}."
        )
    end = cleaned.rfind("]")
    payload = cleaned[start : end + 1] if end != -1 and end > start else cleaned[start:].strip()
    if not payload.endswith("]"):
        payload = payload.rstrip(",").rstrip() + "\n]"
    try:
        data = json.loads(payload)
    except json.JSONDecodeError as exc:
        raise RuntimeError(
            f"JSON не читается ({exc}). Проверьте жёлтую ячейку JSON в файле 1: "
            "должно быть ровно 7 объектов и закрывающая скобка ]."
        ) from exc
    if not isinstance(data, list) or len(data) < expected:
        raise RuntimeError(
            f"Ожидалось {expected} дней, получено {len(data) if isinstance(data, list) else 0}"
        )
    return data[:expected]


def call_gemini_once(model_name: str, api_key: str, system: str, user: str) -> str:
    url = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        f"{model_name}:generateContent?key={api_key}"
    )
    body = {
        "system_instruction": {"parts": [{"text": system}]},
        "contents": [{"role": "user", "parts": [{"text": user}]}],
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=120) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        err = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"HTTP {exc.code}: {err}") from exc

    try:
        return data["candidates"][0]["content"]["parts"][0]["text"].strip()
    except (KeyError, IndexError) as exc:
        raise RuntimeError(f"Неожиданный ответ Gemini: {data}") from exc


def is_quota_error(msg: str) -> bool:
    low = msg.lower()
    return any(
        x in low
        for x in ("429", "quota", "resource_exhausted", "rate limit", "limit: 0")
    )


def is_bad_model_error(msg: str) -> bool:
    low = msg.lower()
    return any(
        x in low
        for x in (
            "404",
            "not found",
            "not_found",
            "is not supported",
            "location is not supported",
            "failed_precondition",
        )
    )


def extract_retry_seconds(msg: str) -> int:
    for pattern in (
        r'"seconds":\s*(\d+)',
        r"retry in (\d+(?:\.\d+)?)s",
        r"retryDelay.*?(\d+)",
    ):
        m = re.search(pattern, msg, re.I)
        if m:
            return int(float(m.group(1))) + 5
    return 45


def call_gemini(cfg: dict, system: str, user: str) -> str:
    api_key = cfg["gemini_api_key"]
    models = [cfg.get("model", "gemini-2.0-flash-lite")]
    models.extend(cfg.get("fallback_models", []))
    seen: set[str] = set()
    unique_models = []
    for m in models:
        if m and m not in seen:
            seen.add(m)
            unique_models.append(m)

    errors: list[str] = []
    for model_name in unique_models:
        print(f"Модель: {model_name}")
        for attempt in range(3):
            try:
                return call_gemini_once(model_name, api_key, system, user)
            except RuntimeError as exc:
                msg = str(exc)
                errors.append(f"{model_name}: {msg[:300]}")
                if is_bad_model_error(msg):
                    print(f"  модель {model_name} недоступна, пробую другую...")
                    break
                if is_quota_error(msg):
                    if "limit: 0" in msg:
                        print(f"  лимит исчерпан для {model_name}, пробую другую...")
                        break
                    wait = extract_retry_seconds(msg)
                    print(f"  лимит запросов, жду {wait} сек... ({attempt + 1}/3)")
                    time.sleep(wait)
                    continue
                raise

    location_blocked = any("location is not supported" in e.lower() for e in errors)

    if location_blocked:
        hint = (
            "API Gemini недоступен из вашего региона (User location is not supported).\n"
            "Приложение Gemini при этом работает — используйте:\n"
            "  1. Откройте 2-скопировать-запрос-для-ии.txt\n"
            "  2. Скопируйте в чат (Gemini, Qwen, DeepSeek…)\n"
            "  3. JSON → жёлтая ячейка в 1-ввести-данные.xlsx\n"
            "  4. 3-записать-меню.bat\n"
        )
    else:
        hint = (
            "Что делать:\n"
            "1. 3-записать-меню.bat (меню через чат, без API)\n"
            "2. Или подождите и повторите run-menu.bat\n"
        )

    raise RuntimeError(
        "Gemini API не ответил.\n\n" + hint + "\n" + "\n".join(errors[-4:])
    )


def shorten_prompt(text: str, max_chars: int = 3500) -> str:
    if len(text) <= max_chars:
        return text
    return text[:max_chars] + "\n...(правила сокращены для API)"


def build_menu_prompt(
    prompt_rules: str,
    format_rules: str,
    leftovers: str,
    excel_ref: str,
    recent_menu: str,
    slots: list[dict],
) -> tuple[str, str]:
    days_list = "\n".join(
        f"{i + 1}. {s['date']} ({s['day']}) — строка {s['row']}"
        for i, s in enumerate(slots)
    )
    system = (
        "Ты домашний помощник по планированию меню для семьи из 3 человек. "
        "Отвечай ТОЛЬКО валидным JSON-массивом, без markdown и пояснений."
    )
    user = f"""{shorten_prompt(prompt_rules)}

ФОРМАТ ОТВЕТА:
{format_rules}

ПРЕДЫДУЩИЕ ДНИ (продолжай, не повторяй блюда):
{recent_menu}

ДНИ ДЛЯ ЗАПОЛНЕНИЯ ({len(slots)} объектов JSON):
{days_list}

ОСТАТКИ:
{leftovers}

РЕЦЕПТЫ (кратко):
{excel_ref[:2500]}
"""
    return system, user


def build_shopping_prompt(
    prompt_rules: str, leftovers: str, excel_ref: str, menu: str
) -> tuple[str, str]:
    system = (
        "Ты составляешь список покупок для семьи. "
        "По-русски, по категориям, с количеством."
    )
    user = f"""{prompt_rules}

ОСТАТКИ:
{leftovers}

СПРАВОЧНИК:
{excel_ref}

МЕНЮ:
{menu}

Формат: | Категория | Продукт | Количество | Примечание |
"""
    return system, user


def save_output(path: Path, title: str, body: str) -> None:
    header = f"# {title}\n# {datetime.now().strftime('%Y-%m-%d %H:%M')}\n\n"
    path.write_text(header + body + "\n", encoding="utf-8")


def append_journal(folder: Path, message: str) -> None:
    """Журнал запусков — чтобы не терять историю."""
    path = folder / NAMES["journal"]
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}\n"
    with path.open("a", encoding="utf-8") as f:
        f.write(line)


def analyze_excel(excel_path: Path) -> tuple[int, int, list[dict], str]:
    """Прочитать Excel: откуда писать, 7 слотов, последние блюда."""
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws = get_menu_worksheet(wb)
    start_row, last_filled = find_start_row(ws)
    slots = get_week_slots(ws, start_row, DAYS_TO_FILL)
    recent_menu = get_recent_menu(ws, start_row)
    wb.close()
    return start_row, last_filled, slots, recent_menu


def format_dni_text(start_row: int, last_filled: int, slots: list[dict]) -> str:
    if not slots:
        return (
            f"Последняя заполненная строка (колонка C): {last_filled}\n"
            f"Запись начнётся со строки: {start_row}\n\n"
            "Нет свободных строк для 7 дней — скачайте актуальный 4-меню-на-неделю.xlsx "
            "из Google Drive (Файл → Скачать → Excel)."
        )
    lines = [
        f"Последняя заполненная строка (колонка C): {last_filled}",
        f"Запись начнётся со строки: {start_row}",
        "",
        f"Будет заполнено {len(slots)} строк:",
        "",
    ]
    for s in slots:
        lines.append(f"  строка {s['row']:>3}  |  {s['date']}  {s['day']}")
    return "\n".join(lines)


def bluda_from_recent_menu(recent_menu: str) -> str:
    if not recent_menu or recent_menu.startswith("("):
        return ""
    dishes: list[str] = []
    for line in recent_menu.splitlines():
        if ":" not in line:
            continue
        cook = line.split(":", 1)[1].split("|", 1)[0].strip()
        if cook:
            dishes.append(cook)
    return "; ".join(dishes)


def print_excel_plan(excel_path: Path, start_row: int, last_filled: int, slots: list[dict]) -> None:
    print(f"Файл: {excel_path}")
    print(format_dni_text(start_row, last_filled, slots))
    if slots:
        print(
            "\nЕсли строка не та — скачайте свежий «4-меню-на-неделю.xlsx» "
            "из Google Drive (Файл → Скачать → Excel)."
        )


def read_menu_from_excel(path: Path, slots: list[dict]) -> str:
    if openpyxl is None:
        return ""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = get_menu_worksheet(wb)
    lines: list[str] = []
    for slot in slots:
        row = slot["row"]
        lines.append(
            f"{slot['date']} {slot['day']}: "
            f"{ws.cell(row=row, column=COL_COOK).value or ''} | "
            f"{ws.cell(row=row, column=COL_PREP).value or ''} | "
            f"{ws.cell(row=row, column=COL_ING).value or ''}"
        )
    wb.close()
    return "\n".join(lines)


def main() -> None:
    if openpyxl is None:
        print("Установите openpyxl: pip install openpyxl")
        sys.exit(1)

    parser = argparse.ArgumentParser(description="Генератор семейного меню (Gemini)")
    parser.add_argument(
        "--pokupki",
        action="store_true",
        help="Сгенерировать список покупок",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Только показать, с какой строки Excel будет запись (без Gemini)",
    )
    parser.add_argument(
        "--from-file",
        nargs="?",
        const=NAMES["gemini_reply"],
        metavar="PATH",
        help=f"Записать в Excel JSON из файла (по умолчанию: {NAMES['gemini_reply']})",
    )
    args = parser.parse_args()

    script_dir = Path(__file__).resolve().parent

    if args.dry_run:
        folder = script_dir
    else:
        cfg = load_config(script_dir)
        folder = Path(cfg.get("folder", script_dir))

    excel_path = folder / NAMES["excel"]

    if not excel_path.exists():
        print(f"Не найден {excel_path}")
        append_journal(folder, f"ОШИБКА: нет файла {NAMES['excel']}")
        sys.exit(1)

    start_row, last_filled, slots, recent_menu = analyze_excel(excel_path)

    if args.dry_run:
        print("=== ТЕСТ: куда запишется меню (Gemini не вызывается) ===\n")
        print_excel_plan(excel_path, start_row, last_filled, slots)
        append_journal(
            folder,
            f"DRY-RUN: последняя C={last_filled}, запись с {start_row}, слотов={len(slots)}",
        )
        return

    if args.from_file is not None:
        src = folder / args.from_file if not Path(args.from_file).is_absolute() else Path(args.from_file)
        if not src.exists():
            print(f"Файл не найден: {src}")
            append_journal(folder, f"ОШИБКА: нет {src.name}")
            sys.exit(1)
        if not slots:
            print("Нет свободных строк в Excel.")
            sys.exit(1)
        try:
            text = read_user_input(src, "JSON")
            items = parse_menu_json(text, len(slots))
            print(f"Запись из {src.name} в Excel (строка {start_row})...")
            write_menu_to_excel(excel_path, slots, items)
            append_journal(
                folder,
                f"FROM-FILE OK: {src.name} → строки {start_row}-{slots[-1]['row']}",
            )
            print("Готово!")
        except Exception as exc:
            append_journal(folder, f"FROM-FILE ОШИБКА: {exc}")
            raise
        return

    cfg = load_config(script_dir)
    folder = Path(cfg.get("folder", script_dir))
    excel_path = folder / NAMES["excel"]

    prompt_rules = read_text(folder / NAMES["prompt"])
    format_rules = read_text(folder / NAMES["format"])
    leftovers = read_user_input(folder / NAMES["leftovers"], "OSTATKI")
    excel_ref = excel_reference_text(excel_path)

    if not prompt_rules:
        print(f"Не найден {NAMES['prompt']}")
        sys.exit(1)

    if leftovers_is_empty(leftovers):
        print(f"Файл {NAMES['leftovers']} пуст. Вставьте текст и сохраните.")
        sys.exit(1)

    if not slots:
        print("Не найдены пустые строки для меню в Excel.")
        sys.exit(1)

    print(f"Последняя заполненная строка: {last_filled}")
    print(f"Заполнение с строки {start_row} ({slots[0]['date']} {slots[0]['day']})")
    print(f"Дней: {len(slots)}")

    if args.pokupki:
        menu = read_menu_from_excel(excel_path, slots)
        if not menu.strip():
            menu = read_text(folder / NAMES["menu_out"])
        system, user = build_shopping_prompt(
            prompt_rules, leftovers, excel_ref, menu
        )
        print("Отправляю запрос в Gemini (список покупок)...")
        try:
            result = call_gemini(cfg, system, user)
            save_output(folder / NAMES["shopping_out"], "Список покупок", result)
            append_journal(folder, "POKUPKI OK")
            print(f"Сохранено: {folder / NAMES['shopping_out']}")
            print("\n" + result)
        except Exception as exc:
            append_journal(folder, f"POKUPKI ОШИБКА: {exc}")
            raise
        return

    system, user = build_menu_prompt(
        prompt_rules, format_rules, leftovers, excel_ref, recent_menu, slots
    )
    print("Отправляю запрос в Gemini...")
    try:
        result = call_gemini(cfg, system, user)
        save_output(folder / NAMES["menu_out"], "Меню (сырой ответ)", result)
        items = parse_menu_json(result, len(slots))
        print("\nЗаписываю в Excel...")
        write_menu_to_excel(excel_path, slots, items)
        append_journal(
            folder,
            f"MENU OK: API → строки {start_row}-{slots[-1]['row']}",
        )
        print("\nГотово! Откройте «4-меню-на-неделю.xlsx»")
        print("Если всё ок — запустите 5-составить-список-покупок.bat для списка покупок.")
    except Exception as exc:
        append_journal(folder, f"MENU ОШИБКА: {exc}")
        raise


if __name__ == "__main__":
    main()
