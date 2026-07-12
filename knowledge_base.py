import json
import os
import re
from pathlib import Path

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
PDF_DIR = os.path.join(BASE_DIR, '')

# ============================================
# АВТОМАТИЧЕСКАЯ ЗАГРУЗКА УК РФ
# ============================================

def load_uk_rf():
    """Загружает УК РФ из JSON, если нет - парсит PDF"""
    
    # Сначала пробуем загрузить из JSON
    json_path = os.path.join(DATA_DIR, 'uk_rf_full.json')
    if os.path.exists(json_path):
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                content = f.read().strip()
                if content:
                    data = json.loads(content)
                    if data and len(data) > 5:
                        print(f"📚 Загружено {len(data)} статей из JSON")
                        return data
        except Exception as e:
            print(f"⚠️ Ошибка загрузки JSON: {e}")
    
    # Если JSON нет или он пустой, ищем PDF
    print("🔍 JSON не найден. Ищем PDF-файл...")
    pdf_files = list(Path(BASE_DIR).glob('*.pdf'))
    
    if pdf_files:
        pdf_path = str(pdf_files[0])
        print(f"📄 Найден PDF: {pdf_path}")
        print("⏳ Запуск парсинга... Это может занять несколько минут.")
        
        try:
            from pdf_parser import parse_uk_rf_from_pdf
            data = parse_uk_rf_from_pdf(pdf_path, json_path)
            if data and len(data) > 5:
                print(f"✅ Загружено {len(data)} статей из PDF")
                return data
        except ImportError:
            print("⚠️ Модуль pdf_parser не найден. Использую минимальную базу.")
        except Exception as e:
            print(f"⚠️ Ошибка парсинга: {e}")
    
    # Если ничего не работает - минимальная база
    print("⚠️ Использую минимальную базу УК РФ")
    return get_minimal_uk_rf()

def get_minimal_uk_rf():
    """Минимальная база УК РФ на случай, если парсинг не работает"""
    return {
        "105": {
            "title": "Убийство",
            "text": "Умышленное причинение смерти другому человеку.",
            "parts": ["Лишение свободы от 6 до 15 лет", "При отягчающих - до 20 лет или пожизненно"],
            "notes": "Преступление против жизни",
            "section": "Особенная часть"
        },
        "109": {
            "title": "Причинение смерти по неосторожности",
            "text": "Причинение смерти по неосторожности.",
            "parts": ["До 2 лет ограничения свободы", "Причинение смерти двум лицам - до 4 лет"],
            "notes": "Преступление против жизни",
            "section": "Особенная часть"
        },
        "111": {
            "title": "Умышленное причинение тяжкого вреда здоровью",
            "text": "Умышленное причинение тяжкого вреда здоровью, опасного для жизни.",
            "parts": ["Лишение свободы до 8 лет", "С отягчающими - до 10 лет"],
            "notes": "Преступление против здоровья",
            "section": "Особенная часть"
        },
        "112": {
            "title": "Умышленное причинение средней тяжести вреда здоровью",
            "text": "Умышленное причинение вреда здоровью средней тяжести.",
            "parts": ["До 3 лет лишения свободы"],
            "notes": "Преступление против здоровья",
            "section": "Особенная часть"
        },
        "115": {
            "title": "Умышленное причинение легкого вреда здоровью",
            "text": "Умышленное причинение легкого вреда здоровью.",
            "parts": ["Штраф до 40 000 руб.", "Обязательные работы до 480 часов"],
            "notes": "Преступление против здоровья",
            "section": "Особенная часть"
        },
        "116": {
            "title": "Побои",
            "text": "Нанесение побоев, причинивших физическую боль.",
            "parts": ["Штраф до 40 000 руб.", "Обязательные работы до 360 часов"],
            "notes": "Преступление против здоровья",
            "section": "Особенная часть"
        },
        "158": {
            "title": "Кража",
            "text": "Тайное хищение чужого имущества.",
            "parts": ["До 2 лет лишения свободы", "С проникновением - до 5 лет", "В крупном размере - до 6 лет"],
            "notes": "Преступление против собственности",
            "section": "Особенная часть"
        },
        "161": {
            "title": "Грабеж",
            "text": "Открытое хищение чужого имущества.",
            "parts": ["До 4 лет лишения свободы", "С насилием - до 7 лет", "В крупном размере - до 12 лет"],
            "notes": "Преступление против собственности",
            "section": "Особенная часть"
        },
        "162": {
            "title": "Разбой",
            "text": "Нападение с целью хищения с применением насилия, опасного для жизни.",
            "parts": ["До 8 лет лишения свободы", "С оружием - до 10 лет", "В крупном размере - до 15 лет"],
            "notes": "Преступление против собственности",
            "section": "Особенная часть"
        },
        "163": {
            "title": "Вымогательство",
            "text": "Требование передачи чужого имущества под угрозой.",
            "parts": ["До 4 лет лишения свободы", "С насилием - до 7 лет"],
            "notes": "Преступление против собственности",
            "section": "Особенная часть"
        }
    }

# ============================================
# ФУНКЦИИ ПОИСКА
# ============================================

UK_RF = load_uk_rf()

def search_uk_rf(query):
    """Поиск по УК РФ"""
    results = []
    query_lower = query.lower()
    
    for num, data in UK_RF.items():
        # Поиск по номеру
        if query_lower in num:
            results.append({
                'type': 'УК РФ',
                'number': num,
                'title': data.get('title', ''),
                'text': data.get('text', ''),
                'parts': data.get('parts', []),
                'notes': data.get('notes', ''),
                'section': data.get('section', '')
            })
            continue
        
        # Поиск по названию
        if query_lower in data.get('title', '').lower():
            results.append({
                'type': 'УК РФ',
                'number': num,
                'title': data.get('title', ''),
                'text': data.get('text', ''),
                'parts': data.get('parts', []),
                'notes': data.get('notes', ''),
                'section': data.get('section', '')
            })
            continue
        
        # Поиск по тексту
        if query_lower in data.get('text', '').lower():
            results.append({
                'type': 'УК РФ',
                'number': num,
                'title': data.get('title', ''),
                'text': data.get('text', '')[:200] + '...',
                'parts': data.get('parts', []),
                'notes': data.get('notes', ''),
                'section': data.get('section', '')
            })
    
    return results

def get_article_by_number(number):
    """Получить статью по номеру"""
    return UK_RF.get(str(number), None)

def get_all_articles():
    """Получить все статьи"""
    return UK_RF

# ============================================
# ЗАГРУЗКА ПЛЕНУМА И ПРАКТИКИ (заглушка)
# ============================================

PLENUM = {}
PRACTICE = {}

def search_all(query):
    """Поиск по всей базе знаний"""
    results = []
    results.extend(search_uk_rf(query))
    return results[:30]