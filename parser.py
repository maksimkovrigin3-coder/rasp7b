import glob
import json
import os
import re
import time
from datetime import datetime
from openpyxl import load_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOADS_DIR = os.path.expandvars(r"%USERPROFILE%\Downloads")
OUTPUT_JS = os.path.join(BASE_DIR, "schedule_data.js")

WEEK_SCHEDULE = {
    "1": {
        "name": "Пн",
        "fullName": "понедельник",
        "lessons": [
            {"number": 1, "subject": "Разговоры о важном", "room": "302", "is_replaced": False},
            {"number": 2, "subject": "Музыка", "room": "311", "is_replaced": True},
            {"number": 3, "subject": "Иностранный язык", "room": "115/401", "is_replaced": False},
            {"number": 4, "subject": "Труд", "room": "107/114", "is_replaced": False},
            {"number": 5, "subject": "Труд", "room": "107/114", "is_replaced": False},
            {"number": 6, "subject": "Алгебра", "room": "204", "is_replaced": False},
            {"number": 7, "subject": "Русский язык", "room": "302", "is_replaced": False},
        ],
    },
    "2": {
        "name": "Вт",
        "fullName": "вторник",
        "lessons": [
            {"number": 1, "subject": "Физика", "room": "217", "is_replaced": False},
            {"number": 2, "subject": "Русский язык", "room": "302", "is_replaced": False},
            {"number": 3, "subject": "Геометрия", "room": "204", "is_replaced": False},
            {"number": 4, "subject": "Информатика", "room": "207/308", "is_replaced": False},
            {"number": 5, "subject": "Черчение", "room": "107", "is_replaced": False},
            {"number": 6, "subject": "Литература", "room": "302", "is_replaced": False},
            {"number": 7, "subject": "Вероятность", "room": "204", "is_replaced": False},
        ],
    },
    "3": {
        "name": "Ср",
        "fullName": "среду",
        "lessons": [
            {"number": 1, "subject": "Русский язык", "room": "302", "is_replaced": False},
            {"number": 2, "subject": "Алгебра", "room": "204", "is_replaced": False},
            {"number": 3, "subject": "Иностранный язык", "room": "115/401", "is_replaced": False},
            {"number": 4, "subject": "Физическая культура", "room": "СП 2", "is_replaced": False},
            {"number": 5, "subject": "География", "room": "215", "is_replaced": False},
            {"number": 6, "subject": "История", "room": "106", "is_replaced": False},
            {"number": 7, "subject": "Программирование", "room": "207/308", "is_replaced": False},
        ],
    },
    "4": {
        "name": "Чт",
        "fullName": "четверг",
        "lessons": [
            {"number": 1, "subject": "Алгебра", "room": "204", "is_replaced": False},
            {"number": 2, "subject": "Физическая культура", "room": "СП 2", "is_replaced": False},
            {"number": 3, "subject": "Геометрия", "room": "204", "is_replaced": False},
            {"number": 4, "subject": "ИЗО", "room": "116", "is_replaced": False},
            {"number": 5, "subject": "Русский язык", "room": "302", "is_replaced": False},
            {"number": 6, "subject": "История", "room": "106", "is_replaced": False},
            {"number": 7, "subject": "Проф. минимум", "room": "302", "is_replaced": False},
            {"number": 8, "subject": "Проф. минимум", "room": "302", "is_replaced": False},
        ],
    },
    "5": {
        "name": "Пт",
        "fullName": "пятницу",
        "lessons": [
            {"number": 1, "subject": "Литература", "room": "302", "is_replaced": False},
            {"number": 2, "subject": "Биология", "room": "116", "is_replaced": False},
            {"number": 3, "subject": "Иностранный язык", "room": "115/401", "is_replaced": False},
            {"number": 4, "subject": "История", "room": "106", "is_replaced": False},
            {"number": 5, "subject": "Физика", "room": "217", "is_replaced": False},
            {"number": 6, "subject": "География", "room": "215", "is_replaced": False},
        ],
    },
}


def wait_for_downloaded_excel():
    start_time = time.time()
    print("Жду скачивания таблицы .xlsx из открытой вкладки браузера...")

    while True:
        files = glob.glob(os.path.join(DOWNLOADS_DIR, "*.xlsx"))
        for f in files:
            if os.path.basename(f).startswith("~$"):
                continue
            if os.path.getmtime(f) >= start_time - 5:
                time.sleep(1.5)
                return f
        time.sleep(1)


def detect_day_key(sheet, header_row):
    days_map = {
        "понедельник": "1",
        "вторник": "2",
        "среда": "3",
        "четверг": "4",
        "пятница": "5",
    }
    search_rows = list(range(max(1, header_row - 10), header_row + 1)) + list(range(1, 15))
    for r in search_rows:
        for c in range(1, min(15, sheet.max_column + 1)):
            val = sheet.cell(row=r, column=c).value
            if val:
                low = str(val).lower()
                for word, key in days_map.items():
                    if word in low:
                        return key
    today = str(datetime.now().isoweekday())
    return today if today in WEEK_SCHEDULE else "1"


def parse_lesson(raw_text, base_lesson=None):
    text = " ".join(str(raw_text).split()).strip()

    if "библ" in text.lower():
        return {"subject": "Музыка", "room": "311", "is_replaced": True}

    match = re.search(r"^(.*?)\s+((?:\d+(?:/\d+)?)|(?:СП\s*\d+))$", text, re.IGNORECASE)
    if match:
        subj = match.group(1).strip()
        subj = subj[0].upper() + subj[1:] if subj else subj
        room = match.group(2).strip()
    else:
        subj = text[0].upper() + text[1:] if text else text
        room = "—"

    is_rep = False
    if base_lesson:
        if subj.lower() != base_lesson["subject"].lower() or room.lower() != base_lesson["room"].lower():
            is_rep = True

    return {"subject": subj, "room": room, "is_replaced": is_rep}


def update_schedule(xlsx_path):
    wb = load_workbook(xlsx_path, data_only=True)
    sheet = wb.active

    target_col = None
    header_row = None

    for r in range(1, sheet.max_row + 1):
        for c in range(1, sheet.max_column + 1):
            val = sheet.cell(row=r, column=c).value
            if val:
                clean = str(val).strip().lower().replace(" ", "")
                if clean in ("7б", "7b"):
                    target_col = c
                    header_row = r
                    break
        if target_col:
            break

    if not target_col:
        raise ValueError("Столбец 7б не найден в таблице!")

    print(f"Нашёл 7Б на строке {header_row}, столбец {target_col}!")
    day_key = detect_day_key(sheet, header_row)
    base_lessons = WEEK_SCHEDULE[day_key]["lessons"]
    new_lessons = []

    for offset in range(1, 10):
        val = sheet.cell(row=header_row + offset, column=target_col).value
        if val is None or str(val).strip() == "":
            if len(new_lessons) > 0:
                break
            continue

        clean_val = str(val).strip().lower().replace(" ", "")
        if re.match(r"^\d+[а-яa-z]$", clean_val):
            break

        idx = len(new_lessons)
        base_les = base_lessons[idx] if idx < len(base_lessons) else None
        parsed = parse_lesson(val, base_les)
        parsed["number"] = idx + 1
        new_lessons.append(parsed)

    if new_lessons:
        WEEK_SCHEDULE[day_key]["lessons"] = new_lessons

    js_content = (
        "window.LIVE_SCHEDULE = "
        + json.dumps(WEEK_SCHEDULE, ensure_ascii=False, indent=2)
        + ";\nwindow.LAST_UPDATED = '"
        + datetime.now().strftime("%d.%m %H:%M")
        + "';\n"
    )

    with open(OUTPUT_JS, "w", encoding="utf-8") as f:
        f.write(js_content)

    try:
        os.remove(xlsx_path)
    except Exception:
        pass

    print(f"Готово! Расписание на {WEEK_SCHEDULE[day_key]['fullName']} обновлено ({len(new_lessons)} уроков).")


if __name__ == "__main__":
    print("Слежу за папкой Загрузки. Скачай таблицу — и я сразу обновлю расписание!")
    while True:
        try:
            downloaded_file = wait_for_downloaded_excel()
            update_schedule(downloaded_file)
        except Exception as e:
            print("Ошибка:", e)
        time.sleep(2)
