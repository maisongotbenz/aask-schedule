import os
import json
import re
import requests
import pandas as pd
from datetime import datetime, timedelta
from io import BytesIO

# Ваш прокси (без слэша на конце)
PROXY_URL = "https://aask-proxy.aask-schedule-api.workers.dev"
BASE_URL_TEMPLATE = f"{PROXY_URL}?url=https://www.altask.ru/images/raspisanie/DO/{{date}}.xls"

def download_file(date_str):
    url = BASE_URL_TEMPLATE.format(date=date_str)
    print(f"Пытаемся скачать через прокси: {url}")
    
    try:
        r = requests.get(url, timeout=30)
        if r.status_code == 200:
            file_data = BytesIO(r.content)
            header = file_data.read(4)
            if header.startswith(b'\xd0\xcf') or header.startswith(b'PK'):
                file_data.seek(0)
                print(f"Файл {date_str} успешно скачан.")
                return file_data
            else:
                print(f"Файл {date_str} скачан, но это не Excel.")
        else:
            print(f"Прокси не нашел файл {date_str} (Статус: {r.status_code})")
    except Exception as e:
        print(f"Ошибка при скачивании {date_str}: {e}")
    return None

def parse_dataframe(df, date_key):
    try:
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
        print(f"Ошибка парсинга {date_key}: {e}")
        return None

def main():
    # Читаем текущий schedule.json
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
    # Пробуем скачать на сегодня, завтра и послезавтра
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
                print(f"  -> Успешно добавлен день {date_key}")
            else:
                print(f"  -> Не удалось распарсить {date_str}")

    old_data['groups'] = sorted(list(all_groups))
    old_data['updated'] = datetime.now().astimezone().isoformat(timespec='minutes')

    # Обновляем новости (только если появились новые дни)
    if len(old_data['days']) > 0:
        old_data['news'] = [
            {"date": datetime.now().strftime('%Y-%m-%d'), "text": "Появилось расписание на декабрь! Проверьте свои группы."},
            {"date": datetime.now().strftime('%Y-%m-%d'), "text": "С началом зимы! ❄️ Пусть этот семестр будет лёгким, а пары — интересными."}
        ]

    with open('schedule.json', 'w', encoding='utf-8') as f:
        json.dump(old_data, f, ensure_ascii=False, indent=2)
    print(f"\nГотово! В файле дней: {len(old_data['days'])}")

if __name__ == "__main__":
    main()
