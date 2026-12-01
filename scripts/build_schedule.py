import os
import json
import re
import requests
import pandas as pd
from datetime import datetime, timedelta
from io import BytesIO

# Базовый URL для файлов
BASE_URL = "https://www.altask.ru/images/raspisanie/DO/"

# Заголовки, чтобы сайт думал, что мы обычный браузер
HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8',
    'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
    'Referer': 'https://www.altask.ru/',
    'Connection': 'keep-alive'
}

def download_file(date_str):
    """Пытается скачать файл с сайта по дате (ДДММ)"""
    url = f"{BASE_URL}{date_str}.xls"
    print(f"Пытаемся скачать с сайта: {url}")
    
    try:
        session = requests.Session()
        response = session.get(url, headers=HEADERS, timeout=15, stream=True)
        
        if response.status_code == 200:
            file_data = BytesIO(response.content)
            # Проверяем, что это действительно Excel (начинается с сигнатуры)
            if file_data.read(2) == b'\xd0\xcf': # Сигнатура старых Excel
                file_data.seek(0)
                return file_data
            elif file_data.read(4) == b'PK\x03\x04': # Сигнатура новых Excel (xlsx)
                file_data.seek(0)
                return file_data
            else:
                print(f"Файл за {date_str} скачан, но это не Excel (возможно, HTML).")
                return None
        else:
            print(f"Файл за {date_str} не найден (Статус: {response.status_code})")
    except Exception as e:
        print(f"Ошибка при скачивании {date_str}: {e}")
    
    return None

def parse_excel(file_data, date_key):
    """Парсит Excel и возвращает данные для одного дня"""
    try:
        df = pd.read_excel(file_data, header=None)
        
        title = ""
        for i in range(min(10, len(df))):
            row_str = " ".join([str(x) for x in df.iloc[i].values if not pd.isna(x)])
            if "неделя" in row_str.lower():
                title = row_str
                break
        
        week = int(re.search(r'(\d+)\s*неделя', title).group(1)) if re.search(r'(\d+)\s*неделя', title) else 1
        weekday = "четверг"
        for d in ['понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота']:
            if d in title.lower(): weekday = d; break
        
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
        print(f"Ошибка парсинга Excel: {e}")
        return None

def main():
    # Загружаем текущий schedule.json, чтобы не потерять данные
    old_data = {}
    if os.path.exists('schedule.json'):
        try:
            with open('schedule.json', 'r', encoding='utf-8') as f:
                old_data = json.load(f)
        except: pass

    all_days = old_data.get('days', {})
    all_groups = set(old_data.get('groups', []))
    news = old_data.get('news', [])
    
    now = datetime.now()
    new_data_found = False

    # Пробуем скачать расписание на сегодня, завтра и послезавтра (3 дня)
    for i in range(3):
        target = now + timedelta(days=i)
        date_str = target.strftime("%d%m")
        date_key = target.strftime("%Y-%m-%d")
        
        print(f"\n--- Пробуем {date_str} ({date_key}) ---")
        
        # Если этот день уже есть и это не сегодня, пропускаем
        if date_key in all_days and date_key != now.strftime("%Y-%m-%d"):
            print(f"День {date_key} уже есть в файле. Пропускаем.")
            continue

        file_data = download_file(date_str)
        
        if file_data:
            day_data = parse_excel(file_data, date_key)
            if day_data and day_data['groups']:
                all_days[date_key] = day_data
                all_groups.update(day_data['groups'].keys())
                new_data_found = True
                print(f"  -> Успешно добавлен день {date_key} (групп: {len(day_data['groups'])})")
                
                # Добавляем новость
                date_obj = datetime.strptime(date_key, '%Y-%m-%d')
                news.insert(0, {
                    "date": datetime.now().strftime('%Y-%m-%d'),
                    "text": f"Появилось расписание на {date_obj.strftime('%d.%m')} ({day_data['weekday']})."
                })
            else:
                print(f"  -> Не удалось распарсить данные из файла {date_str}.xls")
        else:
            print(f"  -> Файл за {date_str}.xls не скачан.")

    if not new_data_found:
        print("\n!!! Новых данных нет. Расписание не изменилось.")
    else:
        print(f"\nОбновляем schedule.json.")

    # Ограничиваем новости до 10
    news = news[:10]
    
    res = {
        "updated": datetime.now().astimezone().isoformat(timespec='minutes'),
        "groups": sorted(list(all_groups)),
        "days": all_days,
        "news": news
    }
    
    with open('schedule.json', 'w', encoding='utf-8') as f:
        json.dump(res, f, ensure_ascii=False, indent=2)
    print(f"Готово! В файле дней: {len(all_days)}")

if __name__ == "__main__":
    main()
