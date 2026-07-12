import PyPDF2
import json
import re
import os
from pathlib import Path

class UKRF_Parser:
    def __init__(self, pdf_path):
        self.pdf_path = pdf_path
        self.articles = {}
        self.current_article = None
        self.current_title = None
        self.current_text = []
        self.current_section = 'Общая часть'
        
    def parse(self):
        """Основной метод парсинга"""
        print("📖 Начинаем парсинг УК РФ...")
        print(f"📁 Файл: {self.pdf_path}")
        
        try:
            with open(self.pdf_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                total_pages = len(reader.pages)
                print(f"📄 Всего страниц: {total_pages}")
                
                for page_num, page in enumerate(reader.pages, 1):
                    text = page.extract_text()
                    if text:
                        self._process_page(text, page_num)
                    
                    # Прогресс
                    if page_num % 50 == 0:
                        print(f"⏳ Обработано {page_num}/{total_pages} страниц...")
                
                # Сохраняем последнюю статью
                self._save_current_article()
                
        except Exception as e:
            print(f"❌ Ошибка при чтении PDF: {e}")
            return None
        
        print(f"✅ Парсинг завершен! Найдено статей: {len(self.articles)}")
        return self.articles
    
    def _process_page(self, text, page_num):
        """Обрабатывает одну страницу текста"""
        lines = text.split('\n')
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
            
            # Пропускаем номера страниц и служебную информацию
            if re.match(r'^\d+$', line) or 'Страница' in line or 'Кодекс РФ' in line:
                continue
            
            # Пропускаем список изменений
            if 'Федеральным законом' in line and ('N' in line or '№' in line):
                continue
            
            # Проверяем, является ли строка заголовком статьи
            article_match = re.match(r'^Статья\s+(\d+(?:[._]\d+)?)\.?\s*(.*?)(?:\s*[—-]|\s*$)', line, re.IGNORECASE)
            if article_match:
                # Сохраняем предыдущую статью
                self._save_current_article()
                
                # Начинаем новую статью
                article_num = article_match.group(1).replace('_', '.')
                title = article_match.group(2).strip()
                
                # Если заголовок пустой, ищем в следующей строке
                if not title and len(lines) > 1:
                    next_line = lines[1].strip()
                    if next_line and not re.match(r'^Статья', next_line):
                        title = next_line
                
                # Определяем раздел
                base_article_num = int(article_num.split('.')[0])
                if base_article_num <= 104:
                    section = 'Общая часть'
                else:
                    section = 'Особенная часть'
                
                self.current_article = article_num
                self.current_title = title
                self.current_text = []
                self.current_section = section
                
            elif self.current_article:
                # Добавляем текст к текущей статье
                # Пропускаем служебные строки
                if not re.match(r'^Комментарий к статье|^Примечание|^Страница', line):
                    # Очищаем от номеров страниц в тексте
                    clean_line = re.sub(r'^\d+\s*', '', line)
                    if clean_line and len(clean_line) > 5:
                        self.current_text.append(clean_line)
    
    def _save_current_article(self):
        """Сохраняет текущую статью в словарь"""
        if self.current_article and self.current_title:
            text = '\n'.join(self.current_text).strip()
            
            # Извлекаем части статьи (если есть)
            parts = []
            part_patterns = [
                r'наказывается\s+([^.]+\.)',
                r'наказываются\s+([^.]+\.)',
                r'-\s+([^.]+\.)'
            ]
            
            for pattern in part_patterns:
                matches = re.findall(pattern, text, re.IGNORECASE)
                if matches:
                    parts.extend([m.strip() for m in matches[:3]])
                    break
            
            # Если частей нет, добавляем краткое описание наказания
            if not parts:
                punishment_match = re.search(r'наказывается?\s+([^.]+\.)', text, re.IGNORECASE)
                if punishment_match:
                    parts.append(punishment_match.group(1).strip())
            
            # Добавляем статью
            self.articles[self.current_article] = {
                'title': self.current_title,
                'text': text[:3000],  # Ограничиваем длину
                'parts': parts,
                'notes': '',
                'section': self.current_section
            }
            
            # Сброс
            self.current_article = None
            self.current_title = None
            self.current_text = []

def parse_uk_rf_from_pdf(pdf_path, output_path=None):
    """Основная функция для парсинга УК РФ из PDF"""
    
    if not os.path.exists(pdf_path):
        print(f"❌ Файл не найден: {pdf_path}")
        return None
    
    parser = UKRF_Parser(pdf_path)
    articles = parser.parse()
    
    if articles and output_path:
        # Сохраняем в JSON
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(articles, f, ensure_ascii=False, indent=2)
        print(f"💾 Файл сохранен: {output_path}")
        print(f"📊 Сохранено статей: {len(articles)}")
    
    return articles

def create_minimal_uk_rf():
    """Создает минимальную базу УК РФ (если парсинг не удался)"""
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
            "text": "Нападение с целью хищения с применением насилия.",
            "parts": ["До 8 лет лишения свободы", "С оружием - до 10 лет", "В крупном размере - до 15 лет"],
            "notes": "Преступление против собственности",
            "section": "Особенная часть"
        }
    }

if __name__ == '__main__':
    # Путь к вашему PDF-файлу
    pdf_path = 'Kodex_ot_13_06_1996_N_63-FZ_Ugolovnyy_kodex_Rossiyskoy_Federatsii_s_izmeneniyami_na_20_fevralya..._Text.pdf'
    
    # Путь для сохранения JSON
    json_path = 'uk_rf_full.json'
    
    # Парсим
    articles = parse_uk_rf_from_pdf(pdf_path, json_path)
    
    if not articles or len(articles) < 10:
        print("⚠️ Парсинг не дал результата. Использую минимальную базу.")
        articles = create_minimal_uk_rf()
        with open('uk_rf_full.json', 'w', encoding='utf-8') as f:
            json.dump(articles, f, ensure_ascii=False, indent=2)
        print(f"💾 Создан минимальный файл: uk_rf_full.json")
        print(f"📊 Сохранено статей: {len(articles)}")
