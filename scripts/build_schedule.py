import os
import json
import re
import requests
import pandas as pd
from datetime import datetime, timedelta
from io import BytesIO
from bs4 import BeautifulSoup

# Базовый URL страницы с расписанием
CALENDAR_URL = "https://www.altask.ru/index.php/staff"

def find_file_urls(target_date):
    """Ищет ссылки на файлы расписания на странице календаря"""
    # Формируем URL страницы с датой (как в логах, которые вы показывали ранее)
    # Пример: https://www.altask.ru/index.php/staff/1564-12-11-2026?date=2026-11-12-00-00
    # Но проще поискать по календарю. Сайт обычно имеет структуру ссылок.
    
    # Для простоты и надежности, мы будем использовать прямую ссылку на файл,
    # которую нашли ранее в логах: /images/raspisanie/DO/DDMM.xls
    # Но если она не работает, попробуем спарсить страницу.
    
    date_str = target_date.strftime("%d%m")
    # Прямая ссылка (как в прошлых логах)
    direct_url = f"https://www.altask.ru/images/raspisanie/DO/{date_str}.xls"
    
    # Проверяем, работает ли прямая ссылка
    try:
        r = requests.head(direct_url, timeout=5)
        if r.status_code == 200:
            return [direct_url]
    except:
        pass
        
    # Если прямая не работает, парсим страницу
    print(f"Прямая ссылка не работает, ищем на странице...")
    try:
        # Получаем страницу с расписанием на нужную дату
        # Формат URL может меняться, но попробуем найти ссылки по паттерну
        # Обычно сайт имеет страницу типа /index.php/staff/...
        # Мы можем просто поискать все ссылки .xls на главной странице расписания
        
        page_url = "https://www.altask.ru/index.php/staff"
        r = requests.get(page_url, timeout=10)
        soup = BeautifulSoup(r.text, 'html.parser')
        
        # Ищем ссылки, содержащие дату в формате DDMM
        for a in soup.find_all('a', href=True):
            href = a['href']
            if date_str in href and href.endswith('.xls'):
                if href.startswith('/'):
                    return [f"https://www.altask.ru{href}"]
                return [href]
    except Exception as e:
        print(f"Ошибка парсинга страницы: {e}")
        
    return []

def download_file(url):
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
    try:
        r = requests.get(url, headers=headers, timeout=15)
        if r.status_code == 200:
            return BytesIO(r.content)
    except Exception as e:
        print(f"Ошибка скачивания {url}: {e}")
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
        print(f"Ошибка парсинга: {e}")
        return None

def main():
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

    # Пробуем скачать на 7 дней вперед
    for i in range(7):
        target = now + timedelta(days=i)
        date_str = target.strftime("%d%m")
        date_key = target.strftime("%Y-%m-%d")
        
        print(f"\n--- Ищем расписание на {date_key} ---")
        
        # 1. Ищем ссылки
        urls = find_file_urls(target)
        if not urls:
            print(f"  -> Ссылки на файлы для {date_key} не найдены.")
            continue
            
        print(f"  -> Найдены файлы: {urls}")
        
        # 2. Скачиваем и парсим (берем первый файл, обычно это DO)
        for url in urls:
            file_data = download_file(url)
            if file_data:
                try:
                    df = pd.read_excel(file_data, header=None)
                    day_data = parse_dataframe(df, date_key)
                    
                    if day_data and day_data['groups']:
                        all_days[date_key] = day_data
                        all_groups.update(day_data['groups'].keys())
                        new_data_found = True
                        print(f"  -> Успешно добавлен день {date_key} (групп: {len(day_data['groups'])})")
                        
                        if date_key not in old_data.get('days', {}):
                            date_obj = datetime.strptime(date_key, '%Y-%m-%d')
                            news.insert(0, {
                                "date": datetime.now().strftime('%Y-%m-%d'),
                                "text": f"Появилось расписание на {date_obj.strftime('%d.%m')} ({day_data['weekday']})."
                            })
                        break # Если нашли и распарсили, переходим к следующему дню
                except Exception as e:
                    print(f"  -> Не удалось прочитать файл {url}: {e}")

    if not new_data_found:
        print("\n!!! Новых данных нет. Расписание не изменилось.")
        if not news:
            news.append({"date": datetime.now().strftime('%Y-%m-%d'), "text": "Добро пожаловать! Расписание загружено."})
    else:
        print(f"\nОбновляем schedule.json.")

    news = news[:10]
    
    res = {
        "updated": datetime.now().astimezone().isoformat(timespec='minutes'),
        "groups": sorted(list(all_groups)),
        "days": all_days,
        "news": news
    }
    
    with open('schedule.json', 'w', encoding='utf-8') as f:
        json.dump(res, f, ensure_ascii=False, indent=2)
    print(f"Готово! Записано: schedule.json (в корне)")

if __name__ == "__main__":
    main()
