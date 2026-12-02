import os
import json
from datetime import datetime

def main():
    # Читаем текущий schedule.json
    if not os.path.exists('schedule.json'):
        print("Файл schedule.json не найден.")
        return

    try:
        with open('schedule.json', 'r', encoding='utf-8') as f:
            data = json.load(f)
    except Exception as e:
        print(f"Ошибка чтения JSON: {e}")
        return

    # Очищаем старые новости и добавляем новые
    data['news'] = [
        {
            "date": datetime.now().strftime('%Y-%m-%d'),
            "text": "Появилось расписание на декабрь! Проверьте свои группы."
        },
        {
            "date": datetime.now().strftime('%Y-%m-%d'),
            "text": "С началом зимы! ❄️ Пусть этот семестр будет лёгким, а пары — интересными."
        }
    ]

    # Обновляем дату
    data['updated'] = datetime.now().astimezone().isoformat(timespec='minutes')

    # Сохраняем обратно
    with open('schedule.json', 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    
    print("Новости обновлены: старые удалены, добавлены новые.")

if __name__ == "__main__":
    main()
