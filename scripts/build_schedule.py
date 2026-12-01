import os
import json
import re
import requests
from io import BytesIO

FILE_NAME = "2dec.txt"
DATE_KEY = "2026-12-02"
BASE_RAW_URL = "https://raw.githubusercontent.com/maisongotbenz/aask-schedule/main/"

def download_file():
    url = f"{BASE_RAW_URL}{FILE_NAME}"
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
    print(f"Пытаемся скачать: {url}")
    try:
        r = requests.get(url, headers=headers, timeout=15)
        if r.status_code == 200:
            return r.text
        else:
            print(f"Файл не найден (Статус: {r.status_code})")
    except Exception as e:
        print(f"Ошибка скачивания: {e}")
    return None

def parse_text(text):
    lines = text.strip().split('\n')
    groups = {}
    current_groups = []
    
    for line in lines:
        parts = line.split('\t')
        if not parts: continue
        
        first = parts[0].strip()
        if first == "№ пары":
            current_groups = [p.strip() for p in parts[1:] if p.strip()]
            for g in current_groups:
                if g not in groups:
                    groups[g] = []
            continue
        
        if first.isdigit() and current_groups:
            num = int(first)
            subjects = [p.strip() for p in parts[1:]]
            for i, g in enumerate(current_groups):
                if i < len(subjects) and subjects[i]:
                    groups[g].append({
                        "n": num,
                        "s": subjects[i],
                        "t": "",
                        "r": ""
                    })
    
    return {"weekday": "среда", "week": 2, "groups": groups}

def main():
    print("--- Загрузка расписания на 2 декабря ---")
    text = download_file()
    if not text:
        print("Не удалось загрузить файл.")
        return

    day_data = parse_text(text)

    old_data = {}
    if os.path.exists('schedule.json'):
        try:
            with open('schedule.json', 'r', encoding='utf-8') as f:
                old_data = json.load(f)
        except: pass

    if 'days' not in old_data:
        old_data['days'] = {}
    
    old_data['days'][DATE_KEY] = day_data
    
    all_groups = set(old_data.get('groups', []))
    all_groups.update(day_data['groups'].keys())
    old_data['groups'] = sorted(list(all_groups))
    old_data['updated'] = "2026-12-02T12:00+07:00"

    with open('schedule.json', 'w', encoding='utf-8') as f:
        json.dump(old_data, f, ensure_ascii=False, indent=2)
    print(f"Готово! Добавлено групп: {len(day_data['groups'])}")

if __name__ == "__main__":
    main()
