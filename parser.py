import json
import os
import re
from datetime import datetime, timedelta, timezone
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

PUBLIC_URL = "https://yandex.ru"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMP_XLSX = os.path.join(BASE_DIR, "temp_schedule.xlsx")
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


def download_from_yandex_disk():
    print("Открываю публичную ссылку Яндекс Диска...")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            accept_downloads=True,
            locale="ru-RU",
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        )
        page = context.new_page()
        page.goto(PUBLIC_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(4000)
        print("Открыт URL:", page.url)

        btn = page.locator("button:has-text('Скачать'), [aria-label*='Скачать'], [title*='Скачать']").first
        btn.wait_for(state="visible", timeout=30000)

        with page.expect_download(timeout=30000) as download_info:
            btn.click()

        download = download_info.value
        download.save_as(TEMP_XLSX)
        browser.close()
    print("Файл успешно скачан!")


def get_ekb_now():
    return datetime.now(timezone(timedelta(hours=5)))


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
    today = str(get_ekb_now().isoweekday())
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


def update_schedule():
    wb = load_workbook(TEMP_XLSX, data_only=True)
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
        + get_ekb_now().strftime("%d.%m %H:%M")
        + "';\n"
    )

    with open(OUTPUT_JS, "w", encoding="utf-8") as f:
        f.write(js_content)

    if os.path.exists(TEMP_XLSX):
        os.remove(TEMP_XLSX)
    print(f"Расписание на {WEEK_SCHEDULE[day_key]['fullName']} обновлено!")


if __name__ == "__main__":
    download_from_yandex_disk()
    update_schedule()
