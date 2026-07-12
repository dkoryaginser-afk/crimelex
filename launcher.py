import sys
import os
import threading
import webbrowser
import time

# Добавляем папку с проектом в путь
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# Импортируем Flask-приложение
from app import app

def open_browser():
    """Открывает браузер через 2 секунды"""
    time.sleep(2)
    webbrowser.open('http://127.0.0.1:5000')

def run_app():
    """Запускает Flask-приложение в отдельном потоке"""
    # Запускаем браузер в отдельном потоке
    threading.Thread(target=open_browser, daemon=True).start()
    
    # Запускаем сервер
    app.run(debug=False, host='127.0.0.1', port=5000)

if __name__ == '__main__':
    print("⚖️ Запуск Уголовного Бота...")
    print("📱 Приложение откроется автоматически")
    print("⏳ Подождите несколько секунд...")
    run_app()