import os
import json
import re
import requests
import pandas as pd
from datetime import datetime, timedelta
from io import BytesIO
from bs4 import BeautifulSoup

BASE_URL = "https://www.altask.ru"

def get_excel_links():
    """Парсит страницу расписания и возвращает список ссылок на xls-файлы"""
    url = f"{BASE_URL}/index.php/staff"
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
    
    try:
        r = requests.get(url, headers=headers, timeout=15)
        soup = BeautifulSoup(r.text, 'html.parser')
        
        links = []
        for a in soup.find_all('a', href=True):
            href = a['href']
            if '.xls' in href:
                if href.startswith('/'):
                    links.append(f"{BASE_URL}{href}")
                elif href.startswith('http'):
                    links.append(href)
                else:
                    links.append(f"{BASE_URL}/{href}")
        return list(set(links)) # Убираем дубликаты
    except Exception as e:
        print(f"Ошибка при парсинге страницы: {e}")
        return []

def download_and_parse(url):
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
    try:
        r = requests.get(url, headers=headers, timeout=15)
        if r.status_code != 200:
            print(f"Не удалось скачать {url} (Статус: {r.status_code})")
            return None
            
        print(f"Скачан: {url} ({len(r.content)} байт)")
        
        # Пытаемся прочитать как Excel
        try:
            df = pd.read_excel(BytesIO(r.content), header=None)
            return df
        except Exception as e:
            print(f"Не удалось прочитать как Excel: {e}")
            return None
    except Exception as e:
        print(f"Ошибка скачивания {url}: {e}")
        return None

def parse_dataframe(df):
    try:
        title = ""
        for i in range(min(10, len(df))):
            row_str = " ".join([str(x) for x in df.iloc[i].values if not pd.isna(x)])
            if "неделя" in row_str.lower():
                title = row_str
                break
        
        # Определяем дату из заголовка (например, "Расписание на 12 ноября четверг")
        # Это упрощенная логика, в реальности дата может быть в имени файла
        # Но мы пока просто соберем данные, а дату подставим позже
        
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
    print("Ищем файлы на сайте...")
    links = get_excel_links()
    
    if not links:
        print("Не найдено ни одной ссылки на Excel. Возможно, сайт блокирует запросы.")
        return

    print(f"Найдено {len(links)} файлов.")
    
    all_days = {}
    all_groups = set()
    news = []

    # Берем последние 5 файлов (самые свежие)
    for link in links[-5:]:
        print(f"\n--- Обрабатываем: {link} ---")
        
        # Пытаемся вытащить дату из имени файла (например, 0212.xls -> 2026-12-02)
        match = re.search(r'(\d{2})(\d{2})\.xls', link)
        if match:
            day, month = match.groups()
            # Предполагаем 2026 год (или текущий)
            year = datetime.now().year
            try:
                date_key = f"{year}-{month}-{day}"
            except:
                date_key = datetime.now().strftime("%Y-%m-%d")
        else:
            date_key = datetime.now().strftime("%Y-%m-%d")
            
        df = download_and_parse(link)
        if df is not None:
            day_data = parse_dataframe(df)
            if day_data and day_data['groups']:
                all_days[date_key] = day_data
                all_groups.update(day_data['groups'].keys())
                print(f"  -> Успешно добавлен день {date_key} (групп: {len(day_data['groups'])})")

    if not all_days:
        print("\n!!! Не удалось собрать данные. Проверьте лог.")
        return

    # Добавляем новость
    news.append({"date": datetime.now().strftime('%Y-%m-%d'), "text": "Расписание успешно обновлено с сайта колледжа."})

    res = {
        "updated": datetime.now().astimezone().isoformat(timespec='minutes'),
        "groups": sorted(list(all_groups)),
        "days": all_days,
        "news": news[:10]
    }
    
    with open('schedule.json', 'w', encoding='utf-8') as f:
        json.dump(res, f, ensure_ascii=False, indent=2)
    print(f"\nГотово! Сохранено дней: {len(all_days)}")

if __name__ == "__main__":
    main()
