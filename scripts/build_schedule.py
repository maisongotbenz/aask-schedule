
import os
import json
import re
import requests
import pandas as pd

from datetime import datetime
from io import BytesIO


# ==============================
# НАСТРОЙКИ
# ==============================

FILE_NAME = "212.xls"
DATE_KEY = "2026-12-02"

BASE_RAW_URL = (
    "https://raw.githubusercontent.com/"
    "maisongotbenz/aask-schedule/main/"
)

OUTPUT_FILE = "schedule.json"


# ==============================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ==============================

def cell_text(value):
    """Безопасно преобразует ячейку Excel в текст."""
    if pd.isna(value):
        return ""

    text = str(value)
    text = re.sub(r"[\x00-\x1F\x7F-\x9F]", "", text)

    return " ".join(text.split()).strip()


def get_pair_number(value):
    """Распознаёт номера пар: 1, 1.0, '1' и '1.0'."""
    number = pd.to_numeric(value, errors="coerce")

    if pd.isna(number):
        return None

    number = float(number)

    if not number.is_integer():
        return None

    number = int(number)

    if 1 <= number <= 7:
        return number

    return None


def get_week_and_weekday(df):
    """Получает номер недели и день недели из заголовка таблицы."""

    title = ""

    for i in range(min(15, len(df))):
        row = " ".join(
            cell_text(x) for x in df.iloc[i].values
            if cell_text(x)
        )

        if "недел" in row.lower():
            title = row
            break

    week_match = re.search(
        r"(\d+)\s*недел",
        title.lower()
    )

    week = int(week_match.group(1)) if week_match else 2

    weekdays = [
        "понедельник",
        "вторник",
        "среда",
        "четверг",
        "пятница",
        "суббота",
        "воскресенье"
    ]

    weekday = None

    for day in weekdays:
        if day in title.lower():
            weekday = day
            break

    # Если день не найден в заголовке, определяем его по дате.
    if not weekday:
        date = datetime.strptime(DATE_KEY, "%Y-%m-%d")
        weekday = weekdays[date.weekday()]

    return week, weekday


# ==============================
# СКАЧИВАНИЕ EXCEL
# ==============================

def download_file():

    url = f"{BASE_RAW_URL}{FILE_NAME}"

    headers = {
        "User-Agent": "Mozilla/5.0"
    }

    print(f"Скачивание файла: {url}")

    try:
        response = requests.get(
            url,
            headers=headers,
            timeout=30
        )

        response.raise_for_status()

        if not response.content:
            raise ValueError("Скачанный файл пустой")

        print(
            f"Файл скачан успешно. "
            f"Размер: {len(response.content)} байт"
        )

        return BytesIO(response.content)

    except Exception as error:
        print(f"ОШИБКА СКАЧИВАНИЯ: {error}")
        return None


# ==============================
# ПАРСИНГ EXCEL
# ==============================

def parse_dataframe(df):

    try:

        week, weekday = get_week_and_weekday(df)

        groups = {}

        # Находим начало каждого блока с группами.
        block_starts = []

        for row_index in range(len(df)):

            first_cell = cell_text(df.iloc[row_index, 0])

            if first_cell.lower().replace(" ", "") in (
                "№пары",
                "номерпары"
            ):
                block_starts.append(row_index)

        if not block_starts:
            raise ValueError(
                "Не найдены заголовки '№ пары'. "
                "Проверь структуру Excel."
            )

        print(f"Найдено блоков с группами: {len(block_starts)}")

        # Обрабатываем каждый блок отдельно.
        for block_index, start in enumerate(block_starts):

            if block_index + 1 < len(block_starts):
                end = block_starts[block_index + 1]
            else:
                end = len(df)

            # Получаем названия групп и номера колонок.
            columns = []

            for col_index in range(1, len(df.columns)):

                group_name = cell_text(df.iloc[start, col_index])

                if group_name:
                    columns.append(
                        (col_index, group_name)
                    )

                    if group_name not in groups:
                        groups[group_name] = []

            # Обрабатываем пары.
            row_index = start + 1

            while row_index < end:

                pair_number = get_pair_number(
                    df.iloc[row_index, 0]
                )

                if pair_number is None:
                    row_index += 1
                    continue

                # Следующая строка содержит преподавателя и кабинет.
                teacher_row = row_index + 1

                if teacher_row >= end:
                    break

                for col_index, group_name in columns:

                    subject = cell_text(
                        df.iloc[row_index, col_index]
                    )

                    teacher_info = cell_text(
                        df.iloc[teacher_row, col_index]
                    )

                    if not subject and not teacher_info:
                        continue

                    teacher = teacher_info
                    room = ""
                    subgroup = None

                    # Подгруппа.
                    if (
                        "(п/п)" in teacher.lower()
                        or "подгруппа" in teacher.lower()
                    ):
                        subgroup = 1

                    # Извлекаем номер кабинета в конце строки.
                    room_match = re.search(
                        r"(\d{1,3}[а-яА-Я]?)\s*(?:\([^)]*\))?$",
                        teacher
                    )

                    if room_match:
                        room = room_match.group(1)

                        teacher = (
                            teacher[:room_match.start()]
                            .strip()
                        )

                    teacher = teacher.replace(
                        "(п/п)", ""
                    ).replace(
                        "(подгруппа)", ""
                    ).strip()

                    lesson = {
                        "n": pair_number,
                        "s": subject,
                        "t": teacher,
                        "r": room
                    }

                    if subgroup:
                        lesson["p"] = subgroup

                    # Не добавляем одинаковые пары повторно.
                    duplicate = any(
                        item["n"] == lesson["n"]
                        and item["s"] == lesson["s"]
                        and item["t"] == lesson["t"]
                        for item in groups[group_name]
                    )

                    if not duplicate:
                        groups[group_name].append(lesson)

                # Переходим к следующей паре.
                row_index += 2

        # Сортируем пары по номеру.
        for group_name in groups:
            groups[group_name].sort(
                key=lambda item: item["n"]
            )

        return {
            "weekday": weekday,
            "week": week,
            "groups": groups
        }

    except Exception as error:
        print(f"ОШИБКА ПАРСИНГА: {error}")
        return None


# ==============================
# СОХРАНЕНИЕ SCHEDULE.JSON
# ==============================

def save_schedule(day_data):

    # Загружаем существующий schedule.json.
    if os.path.exists(OUTPUT_FILE):

        try:
            with open(
                OUTPUT_FILE,
                "r",
                encoding="utf-8"
            ) as file:
                result = json.load(file)

        except Exception as error:
            print(
                f"Не удалось прочитать старый schedule.json: {error}"
            )
            result = {}

    else:
        result = {}

    # Сохраняем старые даты и добавляем новую.
    if not isinstance(result.get("days"), dict):
        result["days"] = {}

    result["days"][DATE_KEY] = day_data

    # Объединяем список групп.
    all_groups = set(result.get("groups", []))

    all_groups.update(day_data["groups"].keys())

    result["groups"] = sorted(all_groups)

    # Обновляем дату изменения.
    result["updated"] = datetime.now().astimezone().isoformat(
        timespec="minutes"
    )

    # Сохраняем новости.
    if not isinstance(result.get("news"), list):
        result["news"] = []

    news_item = {
        "date": datetime.now().strftime("%Y-%m-%d"),
        "text": "Расписание на 2 декабря загружено."
    }

    if news_item not in result["news"]:
        result["news"].insert(0, news_item)

    # Записываем JSON.
    with open(
        OUTPUT_FILE,
        "w",
        encoding="utf-8"
    ) as file:

        json.dump(
            result,
            file,
            ensure_ascii=False,
            indent=2
        )

    print("schedule.json успешно обновлён!")

    print(
        f"Доступные даты: {', '.join(result['days'].keys())}"
    )

    print(
        f"Всего групп: {len(result['groups'])}"
    )


# ==============================
# ОСНОВНАЯ ФУНКЦИЯ
# ==============================

def main():

    print("=" * 45)
    print("ОБНОВЛЕНИЕ РАСПИСАНИЯ")
    print(f"Дата: {DATE_KEY}")
    print(f"Файл: {FILE_NAME}")
    print("=" * 45)

    excel_file = download_file()

    if excel_file is None:
        raise RuntimeError(
            "Не удалось скачать Excel-файл"
        )

    try:
        df = pd.read_excel(
            excel_file,
            header=None,
            engine="xlrd"
        )

        print(
            f"Excel прочитан: "
            f"{len(df)} строк, {len(df.columns)} колонок"
        )

    except Exception as error:
        raise RuntimeError(
            f"Не удалось прочитать Excel: {error}"
        )

    day_data = parse_dataframe(df)

    if not day_data:
        raise RuntimeError(
            "Не удалось обработать расписание"
        )

    if not day_data["groups"]:
        raise RuntimeError(
            "Не найдено ни одной группы"
        )

    # Проверяем конкретно ЗУ-31.
    zu31 = day_data["groups"].get("ЗУ-31")

    if zu31 is not None:
        print("\nРасписание ЗУ-31:")

        for lesson in zu31:
            print(
                f"Пара {lesson['n']}: "
                f"{lesson['s']} | "
                f"{lesson['t']} | "
                f"{lesson['r']}"
            )
    else:
        print(
            "\nВНИМАНИЕ: группа ЗУ-31 "
            "не найдена в Excel!"
        )

    save_schedule(day_data)

    print("\nОБНОВЛЕНИЕ ЗАВЕРШЕНО УСПЕШНО")


if __name__ == "__main__":
    main()
