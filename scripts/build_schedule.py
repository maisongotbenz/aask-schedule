import os
import json
import re
import requests
import pandas as pd
from datetime import datetime, timedelta
from io import BytesIO

# Базовый URL сайта колледжа (только сайт, без GitHub)
BASE_URL = "https://www.altask.ru/images/raspisanie/DO/"

# Заголовки браузера, чтобы попытаться обойти блокировку
HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
    'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
    'Referer': 'https://www.altask.ru/',
}

def download_file(date_str):
    url = f"{BASE_URL}{date_str}.xls"
    print(f"Пытаемся скачать с сайта: {url}")
    try:
        r = requests.get(url, headers=HEADERS, timeout=20)
        if r.status_code == 200:
            file_data = BytesIO(r.content)
            # Проверяем, что это Excel
            header = file_data.read(4)
            if header.startswith(b'\xd0\xcf') or header.startswith(b'PK'):
                file_data.seek(0)
                print(f"Файл {date_str}.xls успешно скачан с сайта.")
                return file_data
            else:
                print(f"Файл {date_str} скачан, но это не Excel.")
        else:
            print(f"Файл {date_str} не найден (Статус: {r.status_code})")
    except Exception as e:
        print(f"Ошибка при скачивании {date_str}: {e}")
    return None

def parse_dataframe(df, date_key):
    try:
        # День недели берем из реальной даты (чтобы не было ошибок)
        date_obj = datetime.strptime(date_key, '%Y-%m-%d')
        weekdays_ru = ["понедельник", "вторник", "среда", "четверг", "пятница", "суббота", "воскресенье"]
        weekday = weekdays_ru[date_obj.weekday()]

        # Неделю берем из заголовка (если есть)
        week = 1
        title = ""
        for i in range(min(10, len(df))):
            row_str = " ".join([str(x) for x in df.iloc[i].values if not pd.isna(x)])
            if "неделя" in row_str.lower():
                title = row_str
                break
        week_match = re.search(r'(\d+)\s*неделя', title)
        if week_match:
            week = int(week_match.group(1))

        groups = {}
        block_starts = [r for r in range(len(df)) if str(df.iloc[r, 0]).strip() == "№ пары"]

        for i, start in enumerate(block_starts):
            end = block_starts[i+1] if i+1 < len(block_starts) else len(df)
            cols = []
            for c in range(1, len(df.columns)):
                val = df.iloc[start, c]
                if not pd.isna(val):
                    gname = str(val).strip()
                    if gname and gname != "nan":
                        cols.append((c, gname))

            r = start + 1
            while r < end - 1:
                num_str = str(df.iloc[r, 0]).strip()
                if num_str.isdigit() and 1 <= int(num_str) <= 7:
                    num = int(num_str)
                    for c, gname in cols:
                        subj = str(df.iloc[r, c]).strip() if not pd.isna(df.iloc[r, c]) else ""
                        t_info = str(df.iloc[r+1, c]).strip() if not pd.isna(df.iloc[r+1, c]) else ""
                        subj = " ".join(subj.split())
                        t_info = " ".join(t_info.split())
                        if subj or t_info:
                            t = t_info
                            rm = ""
                            p = None
                            if "(п/п)" in t or "подгруппа" in t.lower(): p = 1
                            room_match = re.search(r'(\d+[а-яА-Я]?)\s*(?:\(|$)', t)
                            if room_match:
                                rm = room_match.group(1)
                                t = t.replace(room_match.group(0), '').strip()
                            t = t.replace('(п/п)', '').replace('(подгруппа)', '').strip()
                            item = {"n": num, "s": subj, "t": t, "r": rm}
                            if p: item["p"] = p
                            if gname not in groups: groups[gname] = []
                            if not any(x["n"] == num and x["s"] == subj for x in groups[gname]):
                                groups[gname].append(item)
                    r += 2
                else:
                    r += 1

        return {"weekday": weekday, "week": week, "groups": groups}
    except Exception as e:
        print(f"Ошибка парсинга {date_key}: {e}")
        return None

def main():
    # Читаем текущий schedule.json, чтобы сохранить старые дни
    old_data = {}
    if os.path.exists('schedule.json'):
        try:
            with open('schedule.json', 'r', encoding='utf-8') as f:
                old_data = json.load(f)
        except: pass

    if 'days' not in old_data: old_data['days'] = {}
    if 'groups' not in old_data: old_data['groups'] = []
    all_groups = set(old_data['groups'])

    now = datetime.now()
    # Пробуем скачать на 3 дня вперед (сегодня, завтра, послезавтра)
    for i in range(3):
        target = now + timedelta(days=i)
        date_str = target.strftime("%d%m")
        date_key = target.strftime("%Y-%m-%d")

        print(f"\n--- Пробуем {date_str} ({date_key}) ---")
        file_data = download_file(date_str)

        if file_data:
            try:
                df = pd.read_excel(file_data, header=None)
                day_data = parse_dataframe(df, date_key)
            except Exception as e:
                print(f"Не удалось прочитать {date_str}: {e}")
                day_data = None

            if day_data and day_data['groups']:
                old_data['days'][date_key] = day_data
                all_groups.update(day_data['groups'].keys())
                print(f"  -> Успешно добавлен день {date_key} ({day_data['weekday']})")
            else:
                print(f"  -> Не удалось распарсить {date_str}")

    old_data['groups'] = sorted(list(all_groups))
    old_data['updated'] = datetime.now().astimezone().isoformat(timespec='minutes')

    # Умные новости (без дубликатов)
    current_news = old_data.get('news', [])
    new_news = []
    news_texts = [
        "Появилось расписание на декабрь! Проверьте свои группы.",
        "С началом зимы! ❄️ Пусть этот семестр будет лёгким, а пары — интересными."
    ]
    for text in news_texts:
        if not any(n.get('text') == text for n in current_news):
            new_news.append({"date": datetime.now().strftime('%Y-%m-%d'), "text": text})

    old_data['news'] = new_news + current_news
    old_data['news'] = old_data['news'][:10]

    # Принудительно исправляем день недели для всех дат
    for date_key in old_data['days'].keys():
        try:
            date_obj = datetime.strptime(date_key, '%Y-%m-%d')
            weekdays_ru = ["понедельник", "вторник", "среда", "четверг", "пятница", "суббота", "воскресенье"]
            old_data['days'][date_key]['weekday'] = weekdays_ru[date_obj.weekday()]
        except: pass

    with open('schedule.json', 'w', encoding='utf-8') as f:
        json.dump(old_data, f, ensure_ascii=False, indent=2)
    print(f"\nГотово! В файле дней: {len(old_data['days'])}")

if __name__ == "__main__":
    main()
