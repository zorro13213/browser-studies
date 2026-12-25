#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Скрипт конвертации официального реестра образовательных организаций
(Рособрнадзор / data.gov.ru) в формат institutions.json и cities.json
для сайта Search Studies.

Поддерживает файлы .csv (разделители ; или ,) и .xlsx (требуется openpyxl).
Использование:
    python import_registry.py registry.csv
    python import_registry.py registry.xlsx --limit 10000
"""

import argparse
import csv
import json
import os
import re
import sys
from collections import Counter

# Координаты 83 крупных городов России (используются как резервные для маркеров на карте)
DEFAULT_COORDS = {
    "Москва": [55.7558, 37.6173],
    "Санкт-Петербург": [59.9343, 30.3351],
    "Новосибирск": [55.0084, 82.9357],
    "Екатеринбург": [56.8389, 60.6057],
    "Казань": [55.7887, 49.1221],
    "Нижний Новгород": [56.2965, 43.9361],
    "Челябинск": [55.1644, 61.4368],
    "Самара": [53.2001, 50.1500],
    "Омск": [54.9885, 73.3242],
    "Ростов-на-Дону": [47.2357, 39.7015],
    "Уфа": [54.7388, 55.9721],
    "Красноярск": [56.0184, 92.8672],
    "Воронеж": [51.6720, 39.1843],
    "Пермь": [58.0105, 56.2502],
    "Волгоград": [48.7080, 44.5133],
    "Краснодар": [45.0355, 38.9753],
    "Саратов": [51.5924, 46.0348],
    "Тюмень": [57.1522, 65.5272],
    "Тольятти": [53.5078, 49.4204],
    "Ижевск": [56.8519, 53.2114],
    "Барнаул": [53.3606, 83.7636],
    "Ульяновск": [54.3142, 48.4031],
    "Иркутск": [52.2978, 104.2964],
    "Хабаровск": [48.4827, 135.0838],
    "Ярославль": [57.6261, 39.8845],
    "Владивосток": [43.1198, 131.8869],
    "Махачкала": [42.9849, 47.5047],
    "Томск": [56.4977, 84.9744],
    "Оренбург": [51.7727, 55.0988],
    "Кемерово": [55.3333, 86.0833],
    "Новокузнецк": [53.7575, 87.1360],
    "Рязань": [54.6269, 39.6916],
    "Астрахань": [46.3497, 48.0408],
    "Набережные Челны": [55.7436, 52.3958],
    "Пенза": [53.2001, 45.0000],
    "Липецк": [52.6031, 39.5708],
    "Киров": [58.6035, 49.6679],
    "Чебоксары": [56.1463, 47.2511],
    "Тула": [54.1961, 37.6182],
    "Калининград": [54.7104, 20.4522],
    "Курск": [51.7373, 36.1873],
    "Ставрополь": [45.0428, 41.9734],
    "Улан-Удэ": [51.8335, 107.5841],
    "Тверь": [56.8587, 35.9176],
    "Магнитогорск": [53.4186, 58.9703],
    "Сочи": [43.5855, 39.7231],
    "Иваново": [57.0004, 40.9739],
    "Брянск": [53.2436, 34.3634],
    "Белгород": [50.5977, 36.5871],
    "Сургут": [61.2418, 73.3930],
    "Владикавказ": [43.0246, 44.6818],
    "Архангельск": [64.5401, 40.5433],
    "Чита": [52.0339, 113.4994],
    "Калуга": [54.5138, 36.2612],
    "Смоленск": [54.7826, 32.0453],
    "Волжский": [48.7858, 44.7750],
    "Якутск": [62.0355, 129.6755],
    "Саранск": [54.1874, 45.1839],
    "Череповец": [59.1267, 37.9094],
    "Курган": [55.4410, 65.3411],
    "Вологда": [59.2205, 39.8915],
    "Орёл": [52.9707, 36.0643],
    "Грозный": [43.3178, 45.6982],
    "Тамбов": [52.7212, 41.4523],
    "Мурманск": [68.9707, 33.0749],
    "Петрозаводск": [61.7876, 34.3516],
    "Кострома": [57.7679, 40.9269],
    "Нижневартовск": [60.9385, 76.5589],
    "Новороссийск": [44.7239, 37.7689],
    "Йошкар-Ола": [56.6316, 47.8862],
    "Химки": [55.8944, 37.4608],
    "Балашиха": [55.8094, 37.9581],
    "Нижний Тагил": [57.9101, 59.9813],
    "Стерлитамак": [53.6304, 55.9308],
    "Братск": [56.1514, 101.6342],
    "Ангарск": [52.5444, 103.8882],
    "Дзержинск": [56.2389, 43.4619],
    "Орск": [51.2294, 58.4752],
    "Псков": [57.8193, 28.3318],
    "Благовещенск": [50.2907, 127.5272],
    "Сыктывкар": [61.6688, 50.8365],
    "Нальчик": [43.4853, 43.6071],
}


def detect_type(name: str) -> tuple[str, str]:
    """Определяет тип учебного заведения и иконку по названию."""
    low = name.lower()
    if any(k in low for k in ["университет", "институт", "академия", "консерватория", "впо", "вуз"]):
        return "university", "🏛️"
    if any(k in low for k in ["колледж", "техникум", "училище", "спо", "лицей", "пту"]):
        return "college", "🔧"
    return "university", "🎓"


def extract_city(address: str, fallback: str = "") -> str:
    """Пытается извлечь название города из строки адреса."""
    if fallback:
        return fallback.strip()
    if not address:
        return "Москва"
    # Ищем шаблон "г. Город" или "город Город"
    m = re.search(r'(?:г\.?|город)\s+([А-ЯЁ][а-яё\-]+(?:\s+[А-ЯЁ][а-яё\-]+)?)', address)
    if m:
        return m.group(1).strip().rstrip(',.;')
    for city in DEFAULT_COORDS:
        if city.lower() in address.lower():
            return city
    return "Другой город"


def normalize_url(url: str) -> str:
    url = (url or "").strip()
    if not url or url.lower() in ("нет", "-", "none", "null"):
        return ""
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    return url


def read_rows(path: str) -> list[dict]:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            sample = f.read(4096)
            f.seek(0)
            dialect = csv.Sniffer().sniff(sample, delimiters=";,\t")
            return list(csv.DictReader(f, dialect=dialect))
    elif ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []
        headers = [str(h or "").strip() for h in rows[0]]
        return [dict(zip(headers, r)) for r in rows[1:]]
    else:
        raise ValueError(f"Неподдерживаемый формат файла: {ext}. Используйте .csv или .xlsx")


def find_col(row: dict, candidates: list[str]) -> str:
    """Находит значение по одному из возможных названий столбца."""
    for key in row:
        kl = key.lower()
        for c in candidates:
            if c in kl:
                val = row[key]
                return "" if val is None else str(val).strip()
    return ""


def main():
    parser = argparse.ArgumentParser(description="Конвертация реестра вузов/колледжей в JSON для Search Studies")
    parser.add_argument("input", help="Путь к файлу реестра (.csv или .xlsx)")
    parser.add_argument("--out-inst", default="institutions.json", help="Выходной файл заведений")
    parser.add_argument("--out-cities", default="cities.json", help="Выходной файл городов")
    parser.add_argument("--limit", type=int, default=10000, help="Максимум записей (по умолчанию 10000)")
    args = parser.parse_args()

    print(f"Чтение файла: {args.input} ...")
    rows = read_rows(args.input)
    print(f"Найдено строк: {len(rows)}")

    institutions = []
    seen = set()
    city_counter = Counter()

    for row in rows:
        name = find_col(row, ["сокращенное", "краткое", "наименование", "название", "name", "title"])
        if not name or len(name) < 3:
            continue

        address = find_col(row, ["адрес", "местонахождение", "address"])
        city_col = find_col(row, ["город", "населенный пункт", "city"])
        city = extract_city(address, city_col)

        key = (name.lower().strip(), city.lower().strip())
        if key in seen:
            continue
        seen.add(key)

        website = normalize_url(find_col(row, ["сайт", "веб", "url", "website", "http"]))
        inst_type, icon = detect_type(name)
        coords = DEFAULT_COORDS.get(city, [55.7558, 37.6173])

        institutions.append({
            "id": len(institutions) + 1,
            "name": name,
            "icon": icon,
            "type": inst_type,
            "city": city,
            "website": website,
            "description": f"Образовательная организация ({city})." + (f" Адрес: {address}" if address else ""),
            "specialties": [],
            "coords": coords,
        })
        city_counter[city] += 1

        if len(institutions) >= args.limit:
            break

    with open(args.out_inst, "w", encoding="utf-8") as f:
        json.dump(institutions, f, ensure_ascii=False, indent=2)

    cities_out = [{"ru": c, "en": c} for c in sorted(city_counter.keys())]
    with open(args.out_cities, "w", encoding="utf-8") as f:
        json.dump(cities_out, f, ensure_ascii=False, indent=2)

    print(f"Готово! Сохранено заведений: {len(institutions)} -> {args.out_inst}")
    print(f"Уникальных городов: {len(cities_out)} -> {args.out_cities}")


if __name__ == "__main__":
    main()
