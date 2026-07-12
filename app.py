from __future__ import annotations

import copy
import io
import json
import os
import random
import re
import secrets
import sqlite3
from datetime import datetime, timedelta
from difflib import SequenceMatcher
from functools import wraps
from pathlib import Path
from typing import Any

from flask import Flask, flash, jsonify, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

try:
    from openai import OpenAI
except ImportError:
    OpenAI = None

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

try:
    from docx import Document
except ImportError:
    Document = None

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
except ImportError:
    A4 = None
    pdfmetrics = None
    TTFont = None
    canvas = None


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.getenv("UGOLOVNY_BOT_DATA_DIR", str(BASE_DIR / "data"))).resolve()
USERS_PATH = DATA_DIR / "users.json"
TASKS_PATH = DATA_DIR / "tasks.json"
TESTS_PATH = DATA_DIR / "tests.json"
LEGACY_TESTS_PATH = DATA_DIR / "test.json"
RESULTS_PATH = DATA_DIR / "results.json"
CRIMES_PATH = DATA_DIR / "crimes.json"
TOPICS_PATH = DATA_DIR / "topics.json"
PLENUMS_PATH = DATA_DIR / "plenums.json"
SECRET_KEY_PATH = DATA_DIR / "flask_secret_key.txt"
GROUPS_PATH = DATA_DIR / "groups.json"
ASSIGNMENTS_PATH = DATA_DIR / "assignments.json"
PRACTICE_CASES_PATH = DATA_DIR / "practice_cases.json"
ARTICLE_OVERRIDES_PATH = DATA_DIR / "article_overrides.json"
SQLITE_PATH = Path(os.getenv("UGOLOVNY_BOT_SQLITE_PATH", str(DATA_DIR / "crimlex.sqlite3"))).resolve()

UK_RF_SOURCE_URL = "https://pravo.gov.ru/proxy/ips/?docbody=&nd=102041891"
DEFAULT_OPENAI_MODEL = os.getenv("OPENAI_MODEL", "gpt-5.4-mini")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "").strip()

ROLE_LABELS = {
    "student": "Ученик",
    "teacher": "Преподаватель",
    "admin": "Администратор",
}

LEVEL_LABELS = {
    "easy": "Базовый",
    "medium": "Средний",
    "hard": "Сложный",
}

REVIEW_CRITERIA = [
    ("qualification", "Квалификация"),
    ("composition", "Элементы состава"),
    ("guilt", "Форма вины"),
    ("argumentation", "Аргументация"),
    ("references", "Ссылки на нормы"),
]

DEFAULT_USERS = {
    "admin": {
        "password": "715XopC715",
        "role": "admin",
        "name": "Администратор",
        "registered_at": "2026-01-01T00:00:00",
    },
    "teacher": {
        "password": "teacher123",
        "role": "teacher",
        "name": "Преподаватель",
        "registered_at": "2026-01-01T00:00:00",
    },
    "student": {
        "password": "student123",
        "role": "student",
        "name": "Студент",
        "registered_at": "2026-01-01T00:00:00",
    },
}

HASH_PREFIXES = ("pbkdf2:", "scrypt:")


def load_or_create_secret_key() -> str:
    env_key = os.getenv("FLASK_SECRET_KEY", "").strip()
    if env_key:
        return env_key

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    if SECRET_KEY_PATH.exists():
        stored_key = SECRET_KEY_PATH.read_text(encoding="utf-8").strip()
        if stored_key:
            return stored_key

    generated_key = secrets.token_urlsafe(48)
    SECRET_KEY_PATH.write_text(generated_key, encoding="utf-8")
    return generated_key


app = Flask(__name__)
app.secret_key = load_or_create_secret_key()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.getenv("FLASK_SECURE_COOKIES", "0") == "1",
    PERMANENT_SESSION_LIFETIME=timedelta(days=7),
)

DEFAULT_TOPICS = {
    "property": {
        "title": "Преступления против собственности",
        "summary": "Ключевые вопросы: тайность или открытость хищения, насилие, размер ущерба и стадия совершения.",
        "keywords": ["кража", "грабеж", "разбой", "вымогательство", "мошенничество"],
        "focus_articles": ["158", "159", "161", "162", "163"],
        "plenum_ids": ["property"],
        "common_errors": [
            "Путают тайное и открытое хищение.",
            "Не выделяют момент окончания разбоя.",
            "Не анализируют способ завладения имуществом.",
        ],
        "exam_tips": [
            "Сначала определите форму изъятия имущества.",
            "Проверьте, было ли насилие и насколько оно опасно.",
            "Отдельно оцените признаки квалифицированного состава.",
        ],
    },
    "life": {
        "title": "Преступления против жизни и здоровья",
        "summary": "В этой теме главное различать форму вины, тяжесть последствий и причинную связь.",
        "keywords": ["убийство", "неосторожность", "вред здоровью", "побои"],
        "focus_articles": ["105", "109", "111", "112", "115", "116"],
        "plenum_ids": ["murder"],
        "common_errors": [
            "Подменяют анализ умысла оценкой одного только результата.",
            "Не раскрывают тяжесть вреда здоровью.",
            "Пропускают причинную связь между действием и смертью.",
        ],
        "exam_tips": [
            "Отдельно опишите объективную и субъективную стороны.",
            "Проверьте, был ли умысел на причинение смерти.",
            "Сопоставьте обстоятельства дела с признаками статьи.",
        ],
    },
    "complicity": {
        "title": "Соучастие и роли участников",
        "summary": "Тема о распределении ролей: исполнитель, организатор, подстрекатель, пособник, а также форма соучастия.",
        "keywords": ["соучастие", "группа лиц", "организатор", "пособник"],
        "focus_articles": ["33", "35"],
        "plenum_ids": ["property"],
        "common_errors": [
            "Не раскрывают вклад каждого участника.",
            "Смешивают пособничество и соисполнительство.",
            "Не указывают ссылку на ст. 33 УК РФ.",
        ],
        "exam_tips": [
            "Сначала назовите всех участников и их действия.",
            "Определите, было ли распределение ролей заранее.",
            "Проверьте, есть ли признаки группы по предварительному сговору.",
        ],
    },
    "stages": {
        "title": "Стадии совершения преступления",
        "summary": "Важно отличать приготовление, покушение и оконченное преступление по степени реализации умысла.",
        "keywords": ["приготовление", "покушение", "оконченное преступление"],
        "focus_articles": ["29", "30"],
        "plenum_ids": ["property"],
        "common_errors": [
            "Называют покушение оконченным преступлением.",
            "Не раскрывают, почему преступление не доведено до конца.",
            "Не указывают ссылку на ст. 30 УК РФ.",
        ],
        "exam_tips": [
            "Опишите, что именно успел сделать виновный.",
            "Проверьте, зависело ли окончание от его воли.",
            "Соотнесите стадию с конкретным составом.",
        ],
    },
    "self_defense": {
        "title": "Обстоятельства, исключающие преступность деяния",
        "summary": "Чаще всего здесь анализируют необходимую оборону, задержание лица и пределы допустимого вреда.",
        "keywords": ["необходимая оборона", "крайняя необходимость", "задержание"],
        "focus_articles": ["37", "38", "39"],
        "plenum_ids": ["defense"],
        "common_errors": [
            "Не оценивают характер и опасность посягательства.",
            "Не анализируют превышение пределов обороны.",
            "Подменяют необходимую оборону аффектом или местью.",
        ],
        "exam_tips": [
            "Сначала установите факт общественно опасного посягательства.",
            "Сравните защиту и характер угрозы.",
            "Проверьте момент начала и окончания посягательства.",
        ],
    },
    "sentencing": {
        "title": "Назначение наказания",
        "summary": "Тема про общие начала назначения наказания, смягчающие и отягчающие обстоятельства, индивидуализацию ответственности.",
        "keywords": ["наказание", "смягчающие", "отягчающие", "рецидив"],
        "focus_articles": ["60", "61", "63", "68"],
        "plenum_ids": ["sentencing"],
        "common_errors": [
            "Перечисляют обстоятельства без связи с санкцией.",
            "Не различают общие начала и специальные правила.",
            "Не объясняют влияние смягчающих и отягчающих факторов.",
        ],
        "exam_tips": [
            "Отдельно выпишите смягчающие и отягчающие обстоятельства.",
            "Сопоставьте выводы с санкцией конкретной статьи.",
            "Покажите, почему выбранный вид наказания соразмерен.",
        ],
    },
}

DEFAULT_PLENUMS = {
    "murder": {
        "id": "murder",
        "title": "Постановление Пленума ВС РФ от 27 января 1999 г. № 1",
        "theme": "Убийство",
        "summary": "Разъясняет квалификацию убийства, оценку умысла, мотивов, причинной связи и квалифицирующих признаков.",
        "positions": [
            "Форма вины устанавливается по совокупности обстоятельств дела.",
            "Квалифицирующие признаки нужно доказывать отдельно, а не выводить автоматически из последствий.",
            "При разграничении убийства и причинения смерти по неосторожности решающим остается отношение виновного к смерти потерпевшего.",
        ],
        "source_url": "https://www.vsrf.ru/documents/own/7794/",
    },
    "property": {
        "id": "property",
        "title": "Постановление Пленума ВС РФ от 27 декабря 2002 г. № 29",
        "theme": "Хищения",
        "summary": "Содержит ориентиры по кражам, грабежам и разбоям: момент окончания, разграничение форм хищения, насилие и размер ущерба.",
        "positions": [
            "Кража остается тайным хищением, если виновный рассчитывал действовать незаметно.",
            "Грабеж отличается открытым способом изъятия имущества.",
            "Разбой считается оконченным с момента нападения, сопряженного с опасным насилием или угрозой такого насилия.",
        ],
        "source_url": "https://www.vsrf.ru/files/10242/",
    },
    "defense": {
        "id": "defense",
        "title": "Постановление Пленума ВС РФ от 27 сентября 2012 г. № 19",
        "theme": "Необходимая оборона",
        "summary": "Поясняет пределы необходимой обороны, момент наличия посягательства и оценку действий защищающегося.",
        "positions": [
            "Право на оборону возникает при реальном общественно опасном посягательстве.",
            "Сам факт причинения вреда нападающему не означает превышения пределов обороны.",
            "Суду важно учитывать внезапность посягательства и обстановку, в которой действовало обороняющееся лицо.",
        ],
        "source_url": "https://www.vsrf.ru/documents/own/8266/",
    },
    "sentencing": {
        "id": "sentencing",
        "title": "Постановление Пленума ВС РФ от 22 декабря 2015 г. № 58",
        "theme": "Назначение наказания",
        "summary": "Ориентирует суды на индивидуализацию наказания, учет личности виновного и влияние смягчающих и отягчающих обстоятельств.",
        "positions": [
            "Наказание должно быть справедливым и соразмерным общественной опасности содеянного.",
            "Смягчающие и отягчающие обстоятельства оцениваются в системе, а не изолированно.",
            "Мотивировка приговора должна объяснять выбор конкретного вида и размера наказания.",
        ],
        "source_url": "https://www.vsrf.ru/documents/own/8457/",
    },
}

DEFAULT_TASKS = {
    "1": {
        "id": 1,
        "level": "easy",
        "level_name": "Базовый",
        "theme_key": "property",
        "theme": "Преступления против собственности",
        "title": "Тайное хищение телефона из квартиры",
        "text": "Гражданин С., находясь в гостях, дождался, пока хозяин выйдет на кухню, незаметно взял со стола телефон стоимостью 15 000 рублей и покинул квартиру.",
        "questions": [
            {
                "question": "Квалифицируйте действия С. и назовите ключевые признаки состава.",
                "keywords": ["кража", "158", "тайное", "хищение"],
                "correct_answers": [
                    "Кража по статье 158 УК РФ, поскольку имущество изъято тайно.",
                    "Действия образуют состав кражи: тайное хищение чужого имущества по ст. 158 УК РФ.",
                ],
                "explanation": "Деяние совершено тайно, без насилия, с целью незаконного безвозмездного изъятия имущества.",
            }
        ],
        "references": ["ст. 158 УК РФ", "ПП ВС РФ № 29 от 27.12.2002"],
        "hint": "Начните с ответа на вопрос: видел ли потерпевший момент изъятия имущества?",
        "author": "system",
        "visibility": "public",
        "status": "published",
        "source": "seed",
        "created_at": "2026-06-01T12:00:00",
    },
    "2": {
        "id": 2,
        "level": "medium",
        "level_name": "Средний",
        "theme_key": "life",
        "theme": "Преступления против жизни и здоровья",
        "title": "Смерть после конфликта во дворе",
        "text": "Иванов во время ссоры сильно толкнул Петрова. Петров упал, ударился головой о бордюр и скончался в больнице. Иванов хотел прекратить конфликт, но смертельного исхода не желал.",
        "questions": [
            {
                "question": "Определите форму вины и квалификацию содеянного.",
                "keywords": ["109", "неосторожность", "смерть", "причинение смерти"],
                "correct_answers": [
                    "Причинение смерти по неосторожности по статье 109 УК РФ.",
                    "Следует рассматривать ст. 109 УК РФ, поскольку умысел на лишение жизни не установлен.",
                ],
                "explanation": "При отсутствии умысла на смерть и наличии причинной связи следует анализировать неосторожную форму вины.",
            }
        ],
        "references": ["ст. 109 УК РФ", "ПП ВС РФ № 1 от 27.01.1999"],
        "hint": "Ключевой вопрос здесь не только результат, а отношение виновного к наступлению смерти.",
        "author": "system",
        "visibility": "public",
        "status": "published",
        "source": "seed",
        "created_at": "2026-06-02T12:00:00",
    },
    "3": {
        "id": 3,
        "level": "hard",
        "level_name": "Сложный",
        "theme_key": "self_defense",
        "theme": "Обстоятельства, исключающие преступность деяния",
        "title": "Ночная защита от нападения",
        "text": "Ночью К. услышал шум в прихожей, увидел незнакомого человека с металлическим прутом и, опасаясь удара, нанес ему ножевое ранение. Нападавший выжил и получил тяжкий вред здоровью.",
        "questions": [
            {
                "question": "Есть ли основания для необходимой обороны? Какие обстоятельства нужно установить?",
                "keywords": ["необходимая оборона", "37", "посягательство", "пределы"],
                "correct_answers": [
                    "Нужно оценить наличие необходимой обороны по статье 37 УК РФ и реальность опасного посягательства.",
                    "Следует проверить условия необходимой обороны и отсутствие превышения ее пределов по ст. 37 УК РФ.",
                ],
                "explanation": "Необходимо установить реальность посягательства, опасность угрозы, момент защиты и соразмерность причиненного вреда.",
            }
        ],
        "references": ["ст. 37 УК РФ", "ПП ВС РФ № 19 от 27.09.2012"],
        "hint": "Разберите ситуацию по шагам: было ли посягательство, была ли опасность и когда именно действовал обороняющийся.",
        "author": "system",
        "visibility": "public",
        "status": "published",
        "source": "seed",
        "created_at": "2026-06-03T12:00:00",
    },
}

DEFAULT_TESTS = {
    "1": {
        "id": 1,
        "name": "Базовый тест по общей части",
        "description": "Проверка по составу преступления, вине и возрасту уголовной ответственности.",
        "topic": "Общая часть",
        "questions": [
            {
                "question": "Какой элемент состава преступления включает общественные отношения, на которые посягает преступление?",
                "options": ["Объект", "Объективная сторона", "Субъект", "Субъективная сторона"],
                "correct": 0,
                "explanation": "Объект преступления выражает охраняемые уголовным законом общественные отношения.",
            },
            {
                "question": "Какая форма вины характерна для кражи?",
                "options": ["Неосторожность", "Прямой умысел", "Небрежность", "Легкомыслие"],
                "correct": 1,
                "explanation": "Кража совершается умышленно, как правило с прямым умыслом и корыстной целью.",
            },
            {
                "question": "С какого возраста наступает уголовная ответственность за убийство?",
                "options": ["14 лет", "15 лет", "16 лет", "18 лет"],
                "correct": 0,
                "explanation": "За убийство ответственность наступает с 14 лет.",
            },
        ],
        "created_by": "admin",
        "visibility": "public",
        "created_at": "2026-06-01T12:00:00",
    },
    "2": {
        "id": 2,
        "name": "Хищения: сравнение составов",
        "description": "Мини-тест по разграничению кражи, грабежа и разбоя.",
        "topic": "Преступления против собственности",
        "questions": [
            {
                "question": "Какой признак отличает кражу от грабежа?",
                "options": ["Размер ущерба", "Тайность или открытость хищения", "Возраст виновного", "Наличие рецидива"],
                "correct": 1,
                "explanation": "Кража тайная, а грабеж открытый по способу изъятия имущества.",
            },
            {
                "question": "Когда разбой считается оконченным?",
                "options": ["После распоряжения имуществом", "После причинения тяжкого вреда", "С момента нападения", "После ухода с места преступления"],
                "correct": 2,
                "explanation": "Разбой считается оконченным с момента нападения, сопряженного с опасным насилием или угрозой.",
            },
        ],
        "created_by": "teacher",
        "visibility": "public",
        "created_at": "2026-06-02T12:00:00",
    },
}

DEFAULT_GROUPS: dict[str, dict[str, Any]] = {}
DEFAULT_ASSIGNMENTS: dict[str, dict[str, Any]] = {}
DEFAULT_ARTICLE_OVERRIDES: dict[str, dict[str, Any]] = {}
DEFAULT_PRACTICE_CASES = {
    "vsrf-158-subjective-secrecy": {
        "id": "vsrf-158-subjective-secrecy",
        "title": "Тайный способ хищения оценивается по восприятию обстановки виновным",
        "court": "Верховный Суд РФ",
        "decision_date": "2002-12-27",
        "article_numbers": ["158", "161"],
        "topic_keys": ["property"],
        "summary": "В разъяснениях по делам о хищениях Верховный Суд указал, что кража сохраняет тайный характер, если лицо исходило из того, что действует незаметно, даже когда за ним фактически наблюдали.",
        "facts": "Обзор касается типичных ситуаций разграничения кражи и грабежа, когда виновный полагает, что его действия не замечены потерпевшим или окружающими.",
        "holding": "Для квалификации важна не только объективная открытость обстановки, но и то, как виновный воспринимал ситуацию в момент изъятия имущества.",
        "proven_elements": [
            "способ хищения определяется через тайность или открытость изъятия",
            "для кражи значимо субъективное представление виновного о незаметности действий",
            "разграничение со ст. 161 УК РФ требует анализа восприятия деяния потерпевшим и самим виновным",
        ],
        "significance": "Полезно при разборе задач, где имущество изымается в присутствии других лиц, но виновный рассчитывает на незаметность.",
        "source_name": "Постановление Пленума ВС РФ от 27.12.2002 № 29",
        "source_url": "https://vsrf.ru/files/10279/",
    },
    "vsrf-158-minor-theft-threshold": {
        "id": "vsrf-158-minor-theft-threshold",
        "title": "Мелкое хищение не образует кражу при отсутствии уголовно наказуемого размера и специальных условий",
        "court": "Верховный Суд РФ",
        "decision_date": "2016-11-16",
        "article_numbers": ["158", "158.1"],
        "topic_keys": ["property"],
        "summary": "В обзоре Верховного Суда приведен пример, где тайное изъятие имущества на сумму 490 рублей не было признано кражей по ч. 1 ст. 158 УК РФ, поскольку не достигнут порог уголовной ответственности по общему правилу.",
        "facts": "Лицо тайно взяло товар небольшой стоимости, и спор возник вокруг того, достаточно ли этого для уголовной квалификации именно как кражи.",
        "holding": "Суд указал, что при малой стоимости похищенного необходимо отдельно оценивать специальные основания уголовной ответственности и разграничивать деяние с административным правонарушением.",
        "proven_elements": [
            "для общей кражи значим размер причиненного ущерба и стоимость похищенного",
            "необходимо проверять специальные условия применения ст. 158.1 УК РФ",
            "малозначительное деяние и административная преюдиция требуют отдельной правовой оценки",
        ],
        "significance": "Хороший пример для задач на разграничение кражи, мелкого хищения и административной ответственности.",
        "source_name": "Обзор судебной практики Верховного Суда РФ № 4 (2016)",
        "source_url": "https://vsrf.ru/press_center/mass_media/25437/",
    },
    "vsrf-105-helpless-state": {
        "id": "vsrf-105-helpless-state",
        "title": "Беспомощное состояние нельзя вменять автоматически без проверки осознания этого обстоятельства виновным",
        "court": "Президиум Верховного Суда РФ",
        "decision_date": "2000-11-29",
        "article_numbers": ["105"],
        "topic_keys": ["life"],
        "summary": "В одном из приведенных Верховным Судом дел квалифицирующий признак убийства лица, заведомо находящегося в беспомощном состоянии, был исключен, поскольку состояние сна само по себе не позволило автоматически признать беспомощность в смысле п. \"в\" ч. 2 ст. 105 УК РФ.",
        "facts": "Осужденный лишил жизни спящего потерпевшего, а нижестоящие инстанции дополнительно вменили беспомощное состояние.",
        "holding": "Высшая инстанция указала, что для такого признака нужно установить именно беспомощное состояние в уголовно-правовом смысле и осознание этого состояния виновным, а не ограничиваться констатацией сна потерпевшего.",
        "proven_elements": [
            "квалифицирующий признак требует самостоятельного доказывания",
            "для применения п. \"в\" ч. 2 ст. 105 УК РФ нужно установить осознание виновным беспомощности потерпевшего",
            "одно лишь нахождение потерпевшего во сне недостаточно для автоматической квалификации по квалифицированному составу",
        ],
        "significance": "Наглядно показывает, что квалифицирующие признаки убийства нельзя выводить только из внешней обстановки без анализа субъективной стороны.",
        "source_name": "Обзор судебной практики Верховного Суда РФ",
        "source_url": "https://vsrf.ru/press_center/mass_media/6506/",
    },
    "vsrf-37-defense-danger": {
        "id": "vsrf-37-defense-danger",
        "title": "При необходимой обороне нужно точно устанавливать момент прекращения опасности",
        "court": "Верховный Суд РФ",
        "decision_date": "2025-04-30",
        "article_numbers": ["37", "108", "114"],
        "topic_keys": ["self_defense"],
        "summary": "В обзоре судебной практики Верховный Суд указал, что при рассмотрении дел о необходимой обороне решающее значение имеет реальность и продолжительность посягательства, а также момент, когда опасность для обороняющегося прекращается.",
        "facts": "В материалах обзора приведены ситуации, где суды анализировали, сохранялась ли непосредственная опасность в момент причинения вреда нападавшему и не были ли выводы о превышении сделаны преждевременно.",
        "holding": "Для оценки правомерности обороны требуется сопоставить интенсивность нападения, вооруженность нападавшего, внезапность конфликта и конкретный момент причинения вреда.",
        "proven_elements": [
            "наличие реального общественно опасного посягательства",
            "непосредственность угрозы в момент причинения вреда",
            "связь между обстановкой нападения и характером защитных действий",
        ],
        "significance": "Полезно для учебных задач, где спор идет о превышении пределов обороны либо о том, прекратилось ли нападение к моменту удара.",
        "source_name": "Обзор судебной практики по делам о необходимой обороне и причинении вреда при задержании",
        "source_url": "https://vsrf.ru/documents/reviews/34367/",
    },
}

STATEFUL_PATHS = {
    USERS_PATH,
    TASKS_PATH,
    TESTS_PATH,
    RESULTS_PATH,
    GROUPS_PATH,
    ASSIGNMENTS_PATH,
}

STATE_KEYS = {
    USERS_PATH: "users",
    TASKS_PATH: "tasks",
    TESTS_PATH: "tests",
    RESULTS_PATH: "results",
    GROUPS_PATH: "groups",
    ASSIGNMENTS_PATH: "assignments",
}

TASK_GENERATOR_BANK = {
    "property": {
        "titles": [
            "Изъятие имущества в торговом центре",
            "Конфликт вокруг чужого телефона",
            "Ночной эпизод с кошельком",
        ],
        "setups": [
            "Студент А. заметил в читальном зале оставленную без присмотра сумку, дождался, пока ее владелец отойдет к стойке выдачи литературы, и переложил из внутреннего кармана кошелек с наличными в свой рюкзак. Когда спустя несколько минут владелец вернулся, сумка лежала на месте, но денег в кошельке уже не было.",
            "Б. в магазине электроники взял со стойки новый телефон, сделал вид, что изучает характеристики, а затем резко направился к выходу. Продавец видел происходящее, попытался остановить Б., но тот ускорил шаг и выбежал из магазина с товаром в руках.",
            "В. поздно вечером подошел к прохожему у банкомата, продемонстрировал нож и потребовал немедленно отдать банковскую карту, назвать пин-код и передать наличные деньги, угрожая в противном случае нанести удар.",
        ],
        "hints": [
            "Определи способ изъятия: тайно, открыто или с опасным насилием.",
            "Проверь, был ли контакт с потерпевшим и как он воспринимал действия виновного.",
        ],
    },
    "life": {
        "titles": [
            "Последствия драки у подъезда",
            "Тяжкий вред после удара бутылкой",
            "Смерть при неосторожном обращении",
        ],
        "setups": [
            "Во время ссоры у подъезда А. схватил стеклянную бутылку и ударил Б. по голове. Потерпевший потерял сознание, был доставлен в больницу, где у него диагностировали открытую черепно-мозговую травму и длительное расстройство здоровья.",
            "С. во дворе дома после словесного конфликта сильно толкнул оппонента обеими руками в грудь. Потерпевший потерял равновесие, упал на бетонный бордюр, получил тяжелую травму головы и спустя несколько часов скончался в больнице.",
            "Охотник Д., возвращаясь с охоты, не проверил, разряжено ли ружье, и вблизи стоянки машин передал его знакомому стволом вперед. В момент передачи произошел выстрел, которым был смертельно ранен находившийся рядом человек.",
        ],
        "hints": [
            "Разграничь умысел на результат и неосторожное причинение последствий.",
            "Проверь характер вреда и причинную связь.",
        ],
    },
    "complicity": {
        "titles": [
            "Роли участников в краже из офиса",
            "Заранее распределенные действия сообщников",
            "Посредник и исполнитель в незаконном сбыте",
        ],
        "setups": [
            "А. предложил похитить технику из офиса, составил план проникновения и указал время, когда в помещении никого не будет. Б. ночью вскрыл дверь, вошел внутрь и вынес ноутбуки, а В. оставался на улице, наблюдал за обстановкой и предупредил сообщников о приближении охраны.",
            "Один участник несколько дней убеждал знакомого совершить нападение на потерпевшего, второй заранее передал ему перчатки, маску и лом, а затем указал, в какое время хозяева обычно покидают квартиру.",
            "Трое лиц заранее договорились напасть на курьера: один должен был отвлечь его разговором, второй выхватить сумку, а третий следить, чтобы рядом не было посторонних и транспорта полиции.",
        ],
        "hints": [
            "Назови роль каждого участника отдельно.",
            "Проверь, есть ли предварительный сговор и ссылка на ст. 33 УК РФ.",
        ],
    },
    "stages": {
        "titles": [
            "Неудачная попытка вынести имущество",
            "Приготовление к нападению",
            "Прерванное хищение у банкомата",
        ],
        "setups": [
            "Лицо заранее приобрело монтировку, перчатки и маску, приехало ночью к складу, осмотрело входы и уже собиралось отключить сигнализацию, однако было задержано сотрудниками полиции до начала изъятия имущества.",
            "Виновный ночью подошел к двери квартиры, вставил отмычку в замок, начал вскрывать дверь, но был замечен соседями, после чего бросил инструменты и убежал, так и не попав внутрь помещения.",
            "Нападавший у банкомата потребовал у потерпевшего передать деньги и карту, начал вытаскивать из кармана складной нож, но завершить хищение не смог из-за немедленного вмешательства охраны торгового центра.",
        ],
        "hints": [
            "Сначала установи, насколько близко лицо подошло к окончанию преступления.",
            "Проверь, по чьей воле преступление не было завершено.",
        ],
    },
    "self_defense": {
        "titles": [
            "Защита при внезапном нападении",
            "Превышение пределов обороны?",
            "Причинение вреда нападавшему в подъезде",
        ],
        "setups": [
            "Ночью на К. в подъезде напал незнакомец с металлическим предметом в руке и замахнулся для удара. К., опасаясь причинения тяжкого вреда, выхватил из пакета кухонный нож и нанес один удар нападавшему, после чего тот упал и перестал нападать.",
            "Во время драки один участник схватил табурет и попытался нанести удар, однако был обезоружен. После этого второй участник нанес ему еще несколько сильных ударов руками и ногами, когда непосредственная опасность уже фактически прекратилась.",
            "Хозяин квартиры ночью обнаружил на кухне неизвестного мужчину, который держал в руке отвертку и двигался в его сторону. Хозяин схватил тяжелую сковороду и ударил незнакомца по голове, причинив ему вред здоровью средней тяжести.",
        ],
        "hints": [
            "Оцени наличие реального общественно опасного посягательства.",
            "Проверь, не закончилась ли опасность к моменту причинения вреда.",
        ],
    },
}


def clone_default(value: Any) -> Any:
    return copy.deepcopy(value)


def state_key_for_path(path: Path) -> str | None:
    normalized = Path(path).resolve()
    for known_path, state_key in STATE_KEYS.items():
        if normalized == known_path.resolve():
            return state_key
    return None


def sqlite_connection() -> sqlite3.Connection:
    SQLITE_PATH.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(SQLITE_PATH)
    connection.row_factory = sqlite3.Row
    return connection


def init_state_store() -> None:
    with sqlite_connection() as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS app_state (
                state_key TEXT PRIMARY KEY,
                payload TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        connection.commit()


def read_state_value(state_key: str, default: Any) -> Any:
    init_state_store()
    with sqlite_connection() as connection:
        row = connection.execute(
            "SELECT payload FROM app_state WHERE state_key = ?",
            (state_key,),
        ).fetchone()
    if not row:
        return clone_default(default)
    try:
        return json.loads(row["payload"])
    except (TypeError, json.JSONDecodeError):
        return clone_default(default)


def write_state_value(state_key: str, data: Any) -> None:
    init_state_store()
    payload = json.dumps(data, ensure_ascii=False, indent=2)
    with sqlite_connection() as connection:
        connection.execute(
            """
            INSERT INTO app_state (state_key, payload, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(state_key) DO UPDATE SET
                payload = excluded.payload,
                updated_at = excluded.updated_at
            """,
            (state_key, payload, datetime.now().isoformat(timespec="seconds")),
        )
        connection.commit()


def ensure_state_dataset(path: Path, default: Any) -> None:
    state_key = state_key_for_path(path)
    if not state_key:
        return
    current = read_state_value(state_key, None)
    if current is not None:
        return

    if path.exists():
        try:
            raw = path.read_text(encoding="utf-8").strip()
            source_data = json.loads(raw) if raw else clone_default(default)
        except (OSError, json.JSONDecodeError):
            source_data = clone_default(default)
    else:
        source_data = clone_default(default)
    write_state_value(state_key, source_data)


def read_json(path: Path, default: Any) -> Any:
    state_key = state_key_for_path(path)
    if state_key:
        return read_state_value(state_key, default)
    if not path.exists():
        return clone_default(default)
    try:
        raw = path.read_text(encoding="utf-8").strip()
        if not raw:
            return clone_default(default)
        return json.loads(raw)
    except (json.JSONDecodeError, OSError):
        return clone_default(default)


def write_json(path: Path, data: Any) -> None:
    state_key = state_key_for_path(path)
    if state_key:
        write_state_value(state_key, data)
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def password_is_hashed(password: str) -> bool:
    return isinstance(password, str) and password.startswith(HASH_PREFIXES)


def hash_password(password: str) -> str:
    return generate_password_hash(password)


def verify_password(stored_password: str, provided_password: str) -> bool:
    if not stored_password or not provided_password:
        return False
    if password_is_hashed(stored_password):
        return check_password_hash(stored_password, provided_password)
    return stored_password == provided_password


def normalize_username(username: str) -> str:
    return username.strip().lower()


def validate_password_strength(password: str) -> str | None:
    if len(password) < 8:
        return "Пароль должен содержать минимум 8 символов."
    if not re.search(r"[A-Za-zА-Яа-я]", password):
        return "В пароле должна быть хотя бы одна буква."
    if not re.search(r"\d", password):
        return "В пароле должна быть хотя бы одна цифра."
    return None


def allowed_roles_for_creator(role: str | None) -> list[str]:
    if role == "admin":
        return ["student", "teacher", "admin"]
    if role == "teacher":
        return ["student"]
    return []


def ensure_data_files() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    init_state_store()

    ensure_state_dataset(USERS_PATH, DEFAULT_USERS)
    ensure_state_dataset(TASKS_PATH, DEFAULT_TASKS)
    ensure_state_dataset(RESULTS_PATH, {})
    ensure_state_dataset(GROUPS_PATH, DEFAULT_GROUPS)
    ensure_state_dataset(ASSIGNMENTS_PATH, DEFAULT_ASSIGNMENTS)
    if read_state_value("tests", None) is None:
        if LEGACY_TESTS_PATH.exists():
            legacy_tests = read_json(LEGACY_TESTS_PATH, DEFAULT_TESTS)
            write_json(TESTS_PATH, legacy_tests)
        else:
            write_json(TESTS_PATH, DEFAULT_TESTS)

    if not TOPICS_PATH.exists():
        write_json(TOPICS_PATH, DEFAULT_TOPICS)
    if not PLENUMS_PATH.exists():
        write_json(PLENUMS_PATH, DEFAULT_PLENUMS)
    if not PRACTICE_CASES_PATH.exists():
        write_json(PRACTICE_CASES_PATH, DEFAULT_PRACTICE_CASES)
    if not ARTICLE_OVERRIDES_PATH.exists():
        write_json(ARTICLE_OVERRIDES_PATH, DEFAULT_ARTICLE_OVERRIDES)
    if not CRIMES_PATH.exists():
        write_json(CRIMES_PATH, {})

    ensure_uk_rf_dataset()


def load_users() -> dict[str, dict[str, Any]]:
    users = read_json(USERS_PATH, DEFAULT_USERS)
    changed = False
    normalized_users: dict[str, dict[str, Any]] = {}

    for username, payload in users.items():
        normalized_username = normalize_username(username)
        if normalized_username != username:
            changed = True
        if "registered_at" not in payload:
            payload["registered_at"] = datetime.now().isoformat(timespec="seconds")
            changed = True
        password = payload.get("password", "")
        if password and not password_is_hashed(password):
            payload["password"] = hash_password(password)
            changed = True
        normalized_users[normalized_username] = payload

    if changed:
        write_json(USERS_PATH, normalized_users)
    return normalized_users


def load_tasks() -> dict[str, dict[str, Any]]:
    tasks = read_json(TASKS_PATH, DEFAULT_TASKS)
    changed = False
    for key, task in tasks.items():
        defaults = {
            "id": int(key),
            "level": "easy",
            "level_name": LEVEL_LABELS.get(task.get("level", "easy"), "Базовый"),
            "theme_key": "property",
            "theme": DEFAULT_TOPICS.get(task.get("theme_key", "property"), {}).get("title", "Общая тема"),
            "questions": [],
            "references": [],
            "hint": "",
            "author": "system",
            "visibility": "public",
            "status": "published",
            "source": "manual",
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
        for field, value in defaults.items():
            if field not in task:
                task[field] = value
                changed = True
    if changed:
        write_json(TASKS_PATH, tasks)
    return tasks


def load_tests() -> dict[str, dict[str, Any]]:
    tests = read_json(TESTS_PATH, DEFAULT_TESTS)
    changed = False
    for key, test in tests.items():
        defaults = {
            "id": int(key),
            "topic": "Общая часть",
            "description": "",
            "questions": [],
            "created_by": "system",
            "visibility": "public",
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
        for field, value in defaults.items():
            if field not in test:
                test[field] = value
                changed = True
    if changed:
        write_json(TESTS_PATH, tests)
    return tests


def load_results() -> dict[str, list[dict[str, Any]]]:
    results = read_json(RESULTS_PATH, {})
    if not isinstance(results, dict):
        return {}

    changed = False
    for username, items in results.items():
        if not isinstance(items, list):
            results[username] = []
            changed = True
            continue
        for item in items:
            inferred_kind = item.get("kind")
            if not inferred_kind:
                if item.get("task_id") is not None:
                    item["kind"] = "task"
                    changed = True
                elif item.get("test_id") is not None:
                    item["kind"] = "test"
                    changed = True
                elif item.get("quest_slug"):
                    item["kind"] = "quest"
                    changed = True
            if "result_id" not in item:
                item["result_id"] = secrets.token_hex(8)
                changed = True
            if item.get("kind") == "task" and "teacher_review" not in item:
                item["teacher_review"] = {
                    "status": "pending",
                    "comment": "",
                    "score": "",
                    "rubric": rubric_from_payload(),
                    "reviewed_by": "",
                    "reviewed_at": "",
                }
                changed = True
            elif item.get("kind") == "task" and "teacher_review" in item:
                if "score" not in item.get("teacher_review", {}):
                    item["teacher_review"]["score"] = ""
                    changed = True
                if "rubric" not in item.get("teacher_review", {}):
                    item["teacher_review"]["rubric"] = rubric_from_payload()
                    changed = True
    if changed:
        write_json(RESULTS_PATH, results)
    return results


def generate_group_code() -> str:
    return secrets.token_hex(3).upper()


def load_groups() -> dict[str, dict[str, Any]]:
    groups = read_json(GROUPS_PATH, DEFAULT_GROUPS)
    if not isinstance(groups, dict):
        return {}

    changed = False
    for group_id, group in groups.items():
        defaults = {
            "id": group_id,
            "name": f"Группа {group_id}",
            "description": "",
            "teacher": "",
            "students": [],
            "join_code": generate_group_code(),
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
        for field, value in defaults.items():
            if field not in group:
                group[field] = copy.deepcopy(value)
                changed = True
        normalized_students = []
        for student in group.get("students", []):
            normalized = normalize_username(student)
            if normalized and normalized not in normalized_students:
                normalized_students.append(normalized)
        if normalized_students != group.get("students", []):
            group["students"] = normalized_students
            changed = True
    if changed:
        write_json(GROUPS_PATH, groups)
    return groups


def load_assignments() -> dict[str, dict[str, Any]]:
    assignments = read_json(ASSIGNMENTS_PATH, DEFAULT_ASSIGNMENTS)
    if not isinstance(assignments, dict):
        return {}

    changed = False
    for assignment_id, assignment in assignments.items():
        defaults = {
            "id": assignment_id,
            "title": "Назначенный материал",
            "description": "",
            "kind": "task",
            "item_id": "",
            "group_id": "",
            "assigned_by": "",
            "due_date": "",
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
        for field, value in defaults.items():
            if field not in assignment:
                assignment[field] = value
                changed = True
    if changed:
        write_json(ASSIGNMENTS_PATH, assignments)
    return assignments


def load_article_overrides() -> dict[str, dict[str, Any]]:
    overrides = read_json(ARTICLE_OVERRIDES_PATH, DEFAULT_ARTICLE_OVERRIDES)
    return overrides if isinstance(overrides, dict) else {}


def load_practice_cases() -> dict[str, dict[str, Any]]:
    cases = read_json(PRACTICE_CASES_PATH, DEFAULT_PRACTICE_CASES)
    if not isinstance(cases, dict):
        return {}
    changed = False
    for case_id, case in cases.items():
        defaults = {
            "id": case_id,
            "title": "Судебная практика",
            "court": "",
            "decision_date": "",
            "article_numbers": [],
            "topic_keys": [],
            "summary": "",
            "facts": "",
            "holding": "",
            "proven_elements": [],
            "significance": "",
            "source_name": "",
            "source_url": "",
        }
        for field, value in defaults.items():
            if field not in case:
                case[field] = copy.deepcopy(value)
                changed = True
        for list_field in ("article_numbers", "topic_keys", "proven_elements"):
            if isinstance(case.get(list_field), str):
                if list_field == "proven_elements":
                    case[list_field] = [item.strip() for item in case[list_field].splitlines() if item.strip()]
                else:
                    case[list_field] = [item.strip() for item in case[list_field].split(",") if item.strip()]
                changed = True
    if changed:
        write_json(PRACTICE_CASES_PATH, cases)
    return cases


def save_practice_case_record(case_id: str, payload: dict[str, Any]) -> str:
    cases = load_practice_cases()
    record_id = compact_text(case_id) or f"practice-{secrets.token_hex(4)}"
    cases[record_id] = {
        "id": record_id,
        "title": compact_text(payload.get("title", "")) or "Судебная практика",
        "court": compact_text(payload.get("court", "")),
        "decision_date": compact_text(payload.get("decision_date", "")),
        "article_numbers": compact_paragraphs(payload.get("article_numbers", [])),
        "topic_keys": compact_paragraphs(payload.get("topic_keys", [])),
        "summary": compact_text(payload.get("summary", "")),
        "facts": compact_text(payload.get("facts", "")),
        "holding": compact_text(payload.get("holding", "")),
        "proven_elements": compact_paragraphs(payload.get("proven_elements", [])),
        "significance": compact_text(payload.get("significance", "")),
        "source_name": compact_text(payload.get("source_name", "")),
        "source_url": compact_text(payload.get("source_url", "")),
    }
    write_json(PRACTICE_CASES_PATH, cases)
    return record_id


def save_article_override_record(article_number: str, payload: dict[str, Any]) -> str:
    overrides = load_article_overrides()
    number = str(article_number).strip()
    overrides[number] = {
        "title": compact_text(payload.get("title", "")),
        "text": compact_text(payload.get("text", "")),
        "note": compact_text(payload.get("note", "")),
        "section": compact_text(payload.get("section", "")),
        "source_url": compact_text(payload.get("source_url", "")),
        "clauses": compact_paragraphs(payload.get("clauses", [])),
    }
    write_json(ARTICLE_OVERRIDES_PATH, overrides)
    refresh_uk_article_cache()
    return number


def practice_cases_for_article(article_number: str, limit: int | None = None) -> list[dict[str, Any]]:
    matches = []
    for case in load_practice_cases().values():
        if str(article_number) in [str(item) for item in case.get("article_numbers", [])]:
            matches.append(case)
    matches.sort(key=lambda item: item.get("decision_date", ""), reverse=True)
    return matches[:limit] if limit else matches


def practice_cases_for_topic(topic_key: str, limit: int | None = None) -> list[dict[str, Any]]:
    matches = []
    for case in load_practice_cases().values():
        if topic_key in case.get("topic_keys", []):
            matches.append(case)
    matches.sort(key=lambda item: item.get("decision_date", ""), reverse=True)
    return matches[:limit] if limit else matches


def refresh_uk_article_cache() -> None:
    global UK_RF
    UK_RF = load_uk_articles()


def groups_for_user(username: str, role: str | None = None) -> list[dict[str, Any]]:
    normalized_username = normalize_username(username)
    current_role = role or load_users().get(normalized_username, {}).get("role")
    groups = list(load_groups().values())
    if current_role == "admin":
        return sorted(groups, key=lambda item: item.get("name", ""))
    if current_role == "teacher":
        return sorted(
            [group for group in groups if normalize_username(group.get("teacher", "")) == normalized_username],
            key=lambda item: item.get("name", ""),
        )
    return sorted(
        [group for group in groups if normalized_username in group.get("students", [])],
        key=lambda item: item.get("name", ""),
    )


def student_group_ids(username: str) -> set[str]:
    return {group.get("id", "") for group in groups_for_user(username, "student")}


def assignment_status_for_student(assignment: dict[str, Any], username: str) -> dict[str, Any]:
    normalized_username = normalize_username(username)
    results = load_results().get(normalized_username, [])
    item_id = str(assignment.get("item_id", ""))
    kind = assignment.get("kind", "task")
    due_date = parse_date_only(assignment.get("due_date"))
    today = datetime.now().date()

    matching = []
    for item in results:
        if item.get("kind") != kind:
            continue
        if kind == "task" and str(item.get("task_id", "")) == item_id:
            matching.append(item)
        if kind == "test" and str(item.get("test_id", "")) == item_id:
            matching.append(item)
        if kind == "quest" and str(item.get("quest_slug", "")) == item_id:
            matching.append(item)

    matching.sort(key=lambda entry: parse_iso(entry.get("date")), reverse=True)
    latest = matching[0] if matching else None
    if not latest:
        return {"status": "pending", "label": "Не сдано", "attempts": 0, "latest": None}

    if kind == "task":
        success = latest.get("teacher_review", {}).get("status") == "reviewed" or latest.get("all_correct", False)
    else:
        success = latest.get("passed", latest.get("score", 0) >= 60)
    label = "Засчитано" if success else "Есть попытка"
    return {"status": "submitted", "label": label, "attempts": len(matching), "latest": latest}


def assignment_progress_for_student(assignment: dict[str, Any], username: str) -> dict[str, Any]:
    base = assignment_status_for_student(assignment, username)
    due_date = parse_date_only(assignment.get("due_date"))
    today = datetime.now().date()
    latest = base.get("latest")

    if not latest:
        if due_date and due_date < today:
            base.update(
                {
                    "status": "overdue",
                    "label": "Просрочено",
                    "review_status": "pending",
                    "review_label": "Ожидает сдачи",
                    "is_late": True,
                }
            )
        else:
            base.update(
                {
                    "status": "pending",
                    "label": "Не сдано",
                    "review_status": "pending",
                    "review_label": "Ожидает сдачи",
                    "is_late": False,
                }
            )
        return base

    if assignment.get("kind") == "task":
        review = normalized_teacher_review(latest.get("teacher_review", {}))
        base["review_status"] = review.get("status", "pending")
        base["review_label"] = {
            "reviewed": "Проверено",
            "needs_revision": "Нужна доработка",
            "pending": "Ждет проверки",
        }.get(base["review_status"], "Ждет проверки")
    else:
        base["review_status"] = "reviewed" if latest.get("passed", latest.get("score", 0) >= 60) else "pending"
        base["review_label"] = "Тест пройден" if base["review_status"] == "reviewed" else "Есть попытка"

    if assignment.get("kind") == "quest":
        base["review_status"] = "reviewed" if latest.get("passed", latest.get("score", 0) >= 60) else "pending"
        base["review_label"] = "Квест пройден" if base["review_status"] == "reviewed" else "Есть попытка"

    submitted_at = parse_iso(latest.get("date")).date() if latest.get("date") else today
    if due_date:
        is_late = submitted_at > due_date
        base["status"] = "submitted_late" if is_late else "submitted_on_time"
        base["label"] = "Сдано с опозданием" if is_late else "Сдано вовремя"
        base["is_late"] = is_late
    else:
        base["status"] = "submitted_on_time"
        base["label"] = "Сдано"
        base["is_late"] = False
    return base


def assignments_for_student(username: str) -> list[dict[str, Any]]:
    group_ids = student_group_ids(username)
    task_map = load_tasks()
    test_map = load_tests()
    quest_map = quest_library()
    groups = load_groups()
    assignments = []
    for assignment in load_assignments().values():
        group_id = assignment.get("group_id", "")
        if group_id not in group_ids:
            continue
        payload = copy.deepcopy(assignment)
        payload["group"] = groups.get(group_id, {})
        if assignment.get("kind") == "task":
            payload["item"] = task_map.get(str(assignment.get("item_id")))
        elif assignment.get("kind") == "test":
            payload["item"] = test_map.get(str(assignment.get("item_id")))
        else:
            payload["item"] = quest_map.get(str(assignment.get("item_id")))
        payload["progress"] = assignment_progress_for_student(assignment, username)
        assignments.append(payload)
    assignments.sort(key=lambda item: (item.get("due_date") or "9999-12-31", item.get("created_at", "")))
    return assignments


def can_access_task(task: dict[str, Any], username: str | None = None, role: str | None = None) -> bool:
    visibility = task.get("visibility", "public")
    if visibility == "public":
        return True
    if role in {"teacher", "admin"}:
        return True
    if username and task.get("author") == username:
        return True
    if username:
        for assignment in assignments_for_student(username):
            if assignment.get("kind") == "task" and str(assignment.get("item_id")) == str(task.get("id")):
                return True
    return False


def can_access_test(test: dict[str, Any], username: str | None = None, role: str | None = None) -> bool:
    visibility = test.get("visibility", "public")
    if visibility == "public":
        return True
    if role in {"teacher", "admin"}:
        return True
    if username and test.get("created_by") == username:
        return True
    if username:
        for assignment in assignments_for_student(username):
            if assignment.get("kind") == "test" and str(assignment.get("item_id")) == str(test.get("id")):
                return True
    return False


def load_topics() -> dict[str, dict[str, Any]]:
    return read_json(TOPICS_PATH, DEFAULT_TOPICS)


def compact_text(value: str) -> str:
    text = str(value or "").replace("\xa0", " ")
    lines = [re.sub(r"\s+", " ", chunk).strip() for chunk in text.splitlines()]
    return " ".join(chunk for chunk in lines if chunk).strip()


def compact_paragraphs(values: list[str]) -> list[str]:
    paragraphs = []
    for value in values or []:
        text = compact_text(value)
        if text and text not in paragraphs:
            paragraphs.append(text)
    return paragraphs


def extract_article_structure(raw_text: str) -> dict[str, Any]:
    text = compact_text(raw_text)
    note = ""
    note_match = re.search(r"(Примечани[ея]\.?\s.*)$", text, flags=re.IGNORECASE)
    if note_match:
        note = note_match.group(1).strip()
        text = text[:note_match.start()].strip()

    clause_matches = list(re.finditer(r"(?<!\d)(\d{1,2}(?:\.\d+)?\.)\s", text))
    clauses = []
    if clause_matches:
        for index, match in enumerate(clause_matches):
            start = match.start()
            end = clause_matches[index + 1].start() if index + 1 < len(clause_matches) else len(text)
            chunk = text[start:end].strip(" ;")
            if chunk:
                clauses.append(chunk)
    elif text:
        clauses = [text]

    return {"text": text, "clauses": clauses, "note": note}


def article_sort_key(number: str) -> tuple[int, ...]:
    parts = []
    for chunk in str(number).split("."):
        try:
            parts.append(int(chunk))
        except ValueError:
            digits = re.findall(r"\d+", chunk)
            parts.append(int(digits[0]) if digits else 0)
    return tuple(parts or [0])


def normalize_uk_article_payload(number: str, payload: dict[str, Any]) -> dict[str, Any]:
    number_str = str(number)
    structured = extract_article_structure(payload.get("text", ""))
    title = compact_text(payload.get("title", ""))
    title = re.sub(r"^_?\d+(?:\.\d+)?\.?\s*", "", title).strip(" -")
    text = structured["text"]
    parts = compact_paragraphs(payload.get("parts", []))
    section = compact_text(payload.get("section", ""))

    if not section:
        section = "Общая часть" if article_sort_key(number_str)[0] <= 104 else "Особенная часть"

    return {
        "number": number_str,
        "title": title or f"Статья {number_str}",
        "text": text,
        "clauses": structured["clauses"],
        "note": structured["note"],
        "parts": parts,
        "notes": compact_text(payload.get("notes", "")),
        "section": section,
        "composition": payload.get("composition", {}),
        "source_url": payload.get("source_url") or UK_RF_SOURCE_URL,
    }


def merge_article_override(payload: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    merged = copy.deepcopy(payload)
    if not override:
        return merged
    for field in ("title", "text", "note", "section", "source_url"):
        if override.get(field):
            merged[field] = compact_text(override.get(field, ""))
    if override.get("clauses"):
        if isinstance(override.get("clauses"), str):
            merged["clauses"] = compact_paragraphs(override["clauses"].splitlines())
        else:
            merged["clauses"] = compact_paragraphs(override.get("clauses", []))
    return merged


def normalize_plenum_payload(plenum_id: str, payload: dict[str, Any]) -> dict[str, Any]:
    positions = compact_paragraphs(payload.get("positions", []))
    paragraphs = compact_paragraphs(payload.get("paragraphs", []))
    full_text = compact_text(payload.get("full_text", ""))
    if not paragraphs and full_text:
        paragraphs = [chunk.strip() for chunk in re.split(r"(?<=\.)\s+(?=[А-ЯA-Z0-9])", full_text) if chunk.strip()][:24]

    return {
        "id": payload.get("id", plenum_id),
        "title": compact_text(payload.get("title", "")),
        "theme": compact_text(payload.get("theme", "")),
        "summary": compact_text(payload.get("summary", "")),
        "positions": positions,
        "paragraphs": paragraphs,
        "full_text": full_text,
        "source_url": payload.get("source_url", ""),
    }


def ensure_uk_rf_dataset() -> None:
    target_path = DATA_DIR / "uk_rf_full.json"
    current_data = read_json(target_path, {})
    if isinstance(current_data, dict) and len(current_data) >= 300:
        return

    source_path = BASE_DIR / "uk_rf_full.json"
    source_data = read_json(source_path, {})
    if not isinstance(source_data, dict) or len(source_data) < 300:
        return

    normalized = {
        str(number): normalize_uk_article_payload(str(number), payload)
        for number, payload in source_data.items()
    }
    write_json(target_path, normalized)


def load_plenums() -> dict[str, dict[str, Any]]:
    raw = read_json(PLENUMS_PATH, DEFAULT_PLENUMS)
    return {
        str(plenum_id): normalize_plenum_payload(str(plenum_id), payload)
        for plenum_id, payload in raw.items()
    }


def load_crimes() -> dict[str, dict[str, Any]]:
    manual_crimes = read_json(CRIMES_PATH, {})
    crimes: dict[str, dict[str, Any]] = {}
    for article_number, article in UK_RF.items():
        base_number = article_sort_key(article_number)[0]
        if base_number <= 104:
            continue
        manual = manual_crimes.get(str(article_number), {})
        crimes[str(article_number)] = generate_crime_record(article, manual)
    return dict(sorted(crimes.items(), key=lambda pair: article_sort_key(pair[0])))


def load_uk_articles() -> dict[str, dict[str, Any]]:
    overrides = load_article_overrides()
    candidates = [DATA_DIR / "uk_rf_full.json", BASE_DIR / "uk_rf_full.json"]
    for path in candidates:
        if path.exists():
            data = read_json(path, {})
            if data:
                normalized = {
                    str(number): normalize_uk_article_payload(str(number), payload)
                    for number, payload in data.items()
                }
                return {
                    number: merge_article_override(payload, overrides.get(number, {}))
                    for number, payload in normalized.items()
                }

    minimal = {}
    for number, payload in load_crimes().items():
        minimal[str(number)] = {
            "number": str(number),
            "title": payload.get("title", ""),
            "text": payload.get("text", ""),
            "parts": [payload.get("composition", {}).get("punishment", "")] if payload.get("composition", {}).get("punishment") else [],
            "notes": payload.get("category", ""),
            "section": payload.get("section", ""),
            "composition": payload.get("composition", {}),
            "source_url": UK_RF_SOURCE_URL,
        }
    return minimal


ensure_data_files()
UK_RF = load_uk_articles()
OPENAI_CLIENT = OpenAI(api_key=OPENAI_API_KEY) if OPENAI_API_KEY and OpenAI is not None else None


def now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def today_iso_date() -> str:
    return datetime.now().date().isoformat()


def parse_iso(value: str | None) -> datetime:
    if not value:
        return datetime.min
    try:
        return datetime.fromisoformat(value)
    except ValueError:
        return datetime.min


def parse_date_only(value: str | None) -> datetime.date | None:
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value)).date()
    except ValueError:
        try:
            return datetime.strptime(str(value), "%Y-%m-%d").date()
        except ValueError:
            return None


def rubric_from_payload(payload: dict[str, Any] | None = None) -> dict[str, Any]:
    payload = payload or {}
    scores = {}
    total = 0
    for field, label in REVIEW_CRITERIA:
        raw = payload.get(field, 0)
        try:
            score = int(raw)
        except (TypeError, ValueError):
            score = 0
        score = min(20, max(0, score))
        scores[field] = {"label": label, "score": score}
        total += score
    return {"scores": scores, "total": total}


def normalized_teacher_review(review: dict[str, Any] | None = None) -> dict[str, Any]:
    review = copy.deepcopy(review or {})
    rubric_payload = review.get("rubric")
    if isinstance(rubric_payload, dict) and "scores" in rubric_payload:
        rubric = rubric_from_payload(
            {
                field: rubric_payload.get("scores", {}).get(field, {}).get("score", 0)
                for field, _label in REVIEW_CRITERIA
            }
        )
    else:
        rubric = rubric_from_payload(rubric_payload if isinstance(rubric_payload, dict) else {})
    review["rubric"] = rubric
    review["status"] = review.get("status", "pending")
    if not str(review.get("score", "")).isdigit():
        review["score"] = str(rubric["total"]) if rubric["total"] else ""
    return review


def get_current_user() -> dict[str, Any] | None:
    username = session.get("user")
    if not username:
        return None
    return load_users().get(normalize_username(username))


def login_required(view):
    @wraps(view)
    def wrapper(*args, **kwargs):
        if not session.get("user"):
            flash("Для этого действия сначала войдите в профиль.", "warning")
            return redirect(url_for("login"))
        return view(*args, **kwargs)

    return wrapper


def roles_required(*roles: str):
    def decorator(view):
        @wraps(view)
        def wrapper(*args, **kwargs):
            role = session.get("role")
            if role not in roles:
                flash("У вас нет доступа к этому разделу.", "danger")
                return redirect(url_for("index"))
            return view(*args, **kwargs)

        return wrapper

    return decorator


def template_context() -> dict[str, Any]:
    return {
        "user": session.get("user"),
        "role": session.get("role"),
        "role_label": ROLE_LABELS.get(session.get("role"), ""),
        "name": session.get("name"),
        "ai_enabled": OPENAI_CLIENT is not None,
        "ai_model": DEFAULT_OPENAI_MODEL,
    }


def normalize_text(text: str) -> str:
    lowered = text.lower().replace("ё", "е")
    lowered = re.sub(r"[^а-яa-z0-9\s]", " ", lowered)
    return " ".join(lowered.split())


def similarity(left: str, right: str) -> int:
    if not left or not right:
        return 0
    return int(SequenceMatcher(None, normalize_text(left), normalize_text(right)).ratio() * 100)


def sorted_uk_articles() -> list[dict[str, Any]]:
    return sorted(UK_RF.values(), key=lambda item: article_sort_key(item["number"]))


FOURTEEN_AGE_BASE_ARTICLES = {
    20, 21, 105, 111, 112, 126, 127, 131, 132, 158, 161, 162, 163, 166, 167,
    205, 206, 207, 211, 214, 222, 226, 229, 267,
}


def infer_subject_age(article_number: str, article_title: str, article_text: str) -> str:
    base_number = article_sort_key(article_number)[0]
    if base_number in FOURTEEN_AGE_BASE_ARTICLES:
        return "14 лет"
    if "несовершеннолет" in normalize_text(article_title + " " + article_text):
        return "16 лет"
    return "16 лет"


def infer_subjective_side(article_title: str, article_text: str) -> dict[str, Any]:
    normalized = normalize_text(article_title + " " + article_text)
    if "неосторожност" in normalized:
        return {
            "description": "Неосторожная форма вины",
            "forms": ["Легкомыслие", "Небрежность"],
            "details": "Для квалификации требуется установить, что лицо не желало наступления последствий, но допустило их по неосторожности.",
        }
    return {
        "description": "Умышленная форма вины",
        "forms": ["Прямой умысел", "Косвенный умысел"],
        "details": "Для квалификации обычно требуется установить осознание общественной опасности деяния и волевое отношение лица к последствиям.",
    }


def infer_object_description(article_title: str, category: str) -> tuple[str, str]:
    normalized = normalize_text(article_title + " " + category)
    if "собствен" in normalized or any(word in normalized for word in ["краж", "грабеж", "разбой", "мошеннич", "вымогател"]):
        return "Собственность", "Охраняемые уголовным законом отношения собственности и владения имуществом."
    if any(word in normalized for word in ["убий", "смерт", "вред здоров", "побои"]):
        return "Личность, жизнь и здоровье", "Общественные отношения, обеспечивающие жизнь, здоровье и телесную неприкосновенность человека."
    if any(word in normalized for word in ["служб", "взят", "должност"]):
        return "Интересы государственной службы", "Нормальная деятельность органов власти и службы, авторитет публичной власти."
    if any(word in normalized for word in ["террор", "захват", "оруж", "обществен"]):
        return "Общественная безопасность", "Общественные отношения, обеспечивающие общественную безопасность и порядок."
    return "Общественные отношения, охраняемые уголовным законом", category or "Определяются по содержанию конкретной нормы."


def infer_objective_side(article_text: str, article_title: str, clauses: list[str]) -> dict[str, Any]:
    source = clauses[0] if clauses else article_text
    signs = clauses[1:4] if len(clauses) > 1 else [article_text] if article_text else []
    return {
        "description": source or article_title,
        "signs": compact_paragraphs(signs)[:4] or ["Подлежит раскрытию через действие или бездействие, последствия и причинную связь."],
        "examples": [],
    }


def infer_related_plenums(article_number: str, article_title: str) -> list[dict[str, str]]:
    related = []
    normalized_title = normalize_text(article_title)
    topics = load_topics()
    plenums = load_plenums()
    for topic in topics.values():
        focus_articles = {str(number) for number in topic.get("focus_articles", [])}
        keywords = [normalize_text(keyword) for keyword in topic.get("keywords", [])]
        if article_number in focus_articles or any(keyword and keyword in normalized_title for keyword in keywords):
            for plenum_id in topic.get("plenum_ids", []):
                plenum = plenums.get(plenum_id)
                if plenum and all(item["id"] != plenum_id for item in related):
                    related.append(
                        {
                            "id": plenum_id,
                            "title": plenum.get("title", ""),
                            "theme": plenum.get("theme", ""),
                            "source_url": plenum.get("source_url", ""),
                        }
                    )
    return related[:3]


def find_related_topic(article_number: str, article_title: str) -> dict[str, Any] | None:
    normalized_title = normalize_text(article_title)
    matched_topic = None
    matched_score = 0
    for topic in load_topics().values():
        score = 0
        focus_articles = {str(number) for number in topic.get("focus_articles", [])}
        if article_number in focus_articles:
            score += 4
        for keyword in topic.get("keywords", []):
            normalized_keyword = normalize_text(keyword)
            if normalized_keyword and normalized_keyword in normalized_title:
                score += 1
        if score > matched_score:
            matched_score = score
            matched_topic = topic
    return matched_topic


def infer_adjacent_offenses(article_number: str, article_title: str, category: str) -> list[str]:
    normalized = normalize_text(" ".join([article_number, article_title, category]))
    if "краж" in normalized:
        return [
            "Отграничить от грабежа по признаку тайности или открытости изъятия имущества.",
            "Отграничить от мошенничества по способу завладения имуществом: обман или злоупотребление доверием отсутствуют.",
            "Проверить, не идет ли речь о малозначительности либо об административно наказуемом деянии в специальных случаях.",
        ]
    if "грабеж" in normalized:
        return [
            "Отграничить от кражи: ключевой вопрос, воспринимал ли потерпевший действия виновного как открытые.",
            "Отграничить от разбоя по характеру насилия: было ли оно опасным для жизни или здоровья.",
            "Проверить, не требуется ли дополнительная квалификация по иным статьям при причинении самостоятельного вреда.",
        ]
    if "разбой" in normalized:
        return [
            "Отграничить от грабежа по признаку опасного насилия либо угрозы такого насилия.",
            "Проверить момент окончания: разбой считается оконченным с момента нападения.",
            "Оценить, не охватываются ли последствия насилия составом статьи либо нужна совокупность преступлений.",
        ]
    if "мошеннич" in normalized:
        return [
            "Отграничить от кражи и присвоения по способу завладения: обязателен обман или злоупотребление доверием.",
            "Проверить, направлено ли волеизъявление потерпевшего на передачу имущества под влиянием обмана.",
            "Оценить гражданско-правовой спор отдельно от уголовно наказуемого хищения.",
        ]
    if "убий" in normalized:
        return [
            "Отграничить от причинения смерти по неосторожности по форме вины и отношению виновного к смерти потерпевшего.",
            "Проверить, не имеется ли состава умышленного причинения тяжкого вреда здоровью, повлекшего смерть потерпевшего.",
            "Отдельно доказать квалифицирующие признаки, а не выводить их только из тяжести последствий.",
        ]
    if "смерти по неосторож" in normalized:
        return [
            "Отграничить от убийства по отсутствию умысла на лишение жизни.",
            "Проверить, не охватывается ли деяние специальным составом, связанным с нарушением правил безопасности.",
            "Установить, в чем именно выразилась неосторожность: легкомыслие или небрежность.",
        ]
    if "необходим" in normalized or "оборон" in normalized:
        return [
            "Отграничить необходимую оборону от превышения ее пределов по характеру и опасности посягательства.",
            "Проверить, не прекратилось ли посягательство к моменту причинения вреда.",
            "Не смешивать защиту с местью, самоуправством или аффективной реакцией после окончания опасности.",
        ]
    if "соучаст" in normalized or "организатор" in normalized or "пособник" in normalized:
        return [
            "Разграничить соисполнительство, пособничество, подстрекательство и организацию преступления.",
            "Проверить наличие предварительного сговора и распределения ролей до начала исполнения.",
            "Установить вклад каждого участника в общий преступный результат.",
        ]
    return [
        "Сопоставить фактические обстоятельства с диспозицией именно этой статьи, а не со смежными составами.",
        "Проверить часть статьи, квалифицирующие признаки и необходимость совокупности преступлений.",
        "Отдельно раскрыть форму вины, объект посягательства и обязательные последствия.",
    ]


def build_proof_points(article: dict[str, Any], composition: dict[str, Any]) -> list[str]:
    article_number = article.get("number", "")
    title = article.get("title", "")
    return [
        f"Фактические обстоятельства должны соответствовать диспозиции ст. {article_number} УК РФ ({title}).",
        f"Нужно подтвердить объект посягательства: {composition['object']['description']}.",
        f"Следует доказать признаки объективной стороны: {composition['objective_side']['description']}.",
        f"Нужно установить требования к субъекту, включая возраст: {composition['subject']['age']}.",
        f"Необходимо раскрыть субъективную сторону: {composition['subjective_side']['description']}.",
    ]


def build_common_mistakes(article_number: str, article_title: str) -> list[str]:
    related_topic = find_related_topic(article_number, article_title)
    if related_topic and related_topic.get("common_errors"):
        return compact_paragraphs(related_topic.get("common_errors", []))[:4]

    normalized = normalize_text(article_title)
    if "краж" in normalized or "грабеж" in normalized or "разбой" in normalized:
        return [
            "Не раскрывают способ хищения и сразу называют статью без анализа фактов.",
            "Путают тайность, открытость и опасное насилие.",
            "Не указывают момент окончания состава и часть статьи.",
        ]
    if "убий" in normalized or "смерт" in normalized:
        return [
            "Делают вывод об умысле только из тяжести последствия.",
            "Не анализируют причинную связь и отношение виновного к смерти.",
            "Смешивают убийство, тяжкий вред здоровью и неосторожное причинение смерти.",
        ]
    return [
        "Ограничиваются названием статьи без раскрытия признаков состава.",
        "Не показывают связь между фактами задачи и элементами состава преступления.",
        "Пропускают форму вины, часть статьи или квалифицирующие признаки.",
    ]


def build_methodical_tips(article_number: str, article_title: str) -> list[str]:
    related_topic = find_related_topic(article_number, article_title)
    if related_topic and related_topic.get("exam_tips"):
        return compact_paragraphs(related_topic.get("exam_tips", []))[:4]
    return [
        "Начните с точного названия статьи и краткой квалификации содеянного.",
        "Затем раскройте объект, объективную сторону, субъект и субъективную сторону.",
        "После этого проверьте часть статьи, примечание и смежные составы.",
    ]


def build_practice_example(article: dict[str, Any], composition: dict[str, Any], related_plenums: list[dict[str, str]]) -> dict[str, Any]:
    article_number = article.get("number", "")
    title = article.get("title", "")
    first_clause = article.get("clauses", [article.get("text", "")])[0]
    situation = (
        f"Учебный пример: необходимо оценить, образуют ли действия лица состав по ст. {article_number} УК РФ "
        f"({title.lower() if title else 'соответствующее деяние'}), и раскрыть признаки объекта, объективной стороны, субъекта и субъективной стороны."
    )
    steps = [
        f"Сопоставить фактические обстоятельства с диспозицией статьи: {first_clause}",
        f"Проверить объект посягательства: {composition['object']['description']}.",
        f"Оценить объективную сторону: {composition['objective_side']['description']}.",
        f"Проверить субъект и возраст: {composition['subject']['age']}.",
        f"Установить форму вины: {composition['subjective_side']['description']}.",
    ]
    if related_plenums:
        steps.append("Сверить выводы с разъяснениями Пленума ВС РФ по смежной теме.")

    return {
        "situation": situation,
        "analysis_steps": steps,
        "conclusion": f"Итоговый вывод оформляется через указание статьи, части, признаков состава и мотивов квалификации по ст. {article_number} УК РФ.",
    }


def generate_crime_record(article: dict[str, Any], manual: dict[str, Any] | None = None) -> dict[str, Any]:
    manual = manual or {}
    article_number = article.get("number", "")
    article_title = manual.get("title") or article.get("title", "")
    article_text = article.get("text", "")
    category = manual.get("category") or article.get("section", "")
    object_title, object_details = infer_object_description(article_title, category)
    related_plenums = infer_related_plenums(article_number, article_title)

    generated_composition = {
        "object": {
            "description": manual.get("composition", {}).get("object", {}).get("description", object_title),
            "details": manual.get("composition", {}).get("object", {}).get("details", object_details),
        },
        "objective_side": {
            "description": manual.get("composition", {}).get("objective_side", {}).get("description")
            or infer_objective_side(article_text, article_title, article.get("clauses", []))["description"],
            "signs": manual.get("composition", {}).get("objective_side", {}).get("signs")
            or infer_objective_side(article_text, article_title, article.get("clauses", []))["signs"],
            "examples": manual.get("composition", {}).get("objective_side", {}).get("examples", []),
        },
        "subject": {
            "description": manual.get("composition", {}).get("subject", {}).get("description")
            or f"Вменяемое физическое лицо, достигшее возраста {infer_subject_age(article_number, article_title, article_text)}",
            "age": manual.get("composition", {}).get("subject", {}).get("age") or infer_subject_age(article_number, article_title, article_text),
            "features": manual.get("composition", {}).get("subject", {}).get("features", "Общий субъект, если иное не следует из содержания статьи."),
        },
        "subjective_side": manual.get("composition", {}).get("subjective_side") or infer_subjective_side(article_title, article_text),
        "qualifying_features": manual.get("composition", {}).get("qualifying_features")
        or article.get("clauses", [])[1:6]
        or article.get("parts", []),
        "punishment": manual.get("composition", {}).get("punishment")
        or (article.get("parts", [article_text])[-1] if article.get("parts") else ""),
    }

    practice = manual.get("practice") or build_practice_example(article, generated_composition, related_plenums)
    proof_points = manual.get("proof_points") or build_proof_points(article, generated_composition)
    adjacent_offenses = manual.get("adjacent_offenses") or infer_adjacent_offenses(article_number, article_title, category)
    common_mistakes = manual.get("common_mistakes") or build_common_mistakes(article_number, article_title)
    methodical_tips = manual.get("methodical_tips") or build_methodical_tips(article_number, article_title)
    practice_cases = manual.get("practice_cases") or practice_cases_for_article(article_number, limit=4)

    return {
        "number": article_number,
        "title": article_title,
        "text": article_text,
        "clauses": article.get("clauses", []),
        "note": article.get("note", ""),
        "category": category,
        "section": article.get("section", ""),
        "parts": article.get("parts", []),
        "composition": generated_composition,
        "related_plenums": related_plenums,
        "practice": practice,
        "practice_cases": practice_cases,
        "proof_points": proof_points,
        "adjacent_offenses": adjacent_offenses,
        "common_mistakes": common_mistakes,
        "methodical_tips": methodical_tips,
        "source_url": article.get("source_url"),
    }


def get_visible_tasks() -> list[dict[str, Any]]:
    tasks = load_tasks()
    current_user = session.get("user")
    current_role = session.get("role")
    visible = []

    for task in tasks.values():
        if task.get("status") != "published":
            continue
        if task.get("visibility") == "public":
            visible.append(task)
            continue
        if current_user and task.get("author") == current_user:
            visible.append(task)
            continue
        if current_role in {"teacher", "admin"}:
            visible.append(task)
            continue
        if current_user and can_access_task(task, current_user, current_role):
            visible.append(task)

    visible.sort(key=lambda item: parse_iso(item.get("created_at")), reverse=True)
    return visible


def get_visible_tests() -> list[dict[str, Any]]:
    tests = load_tests()
    current_user = session.get("user")
    current_role = session.get("role")
    visible = []
    for test in tests.values():
        if can_access_test(test, current_user, current_role):
            visible.append(test)
    visible.sort(key=lambda item: parse_iso(item.get("created_at")), reverse=True)
    return visible


def save_task(task: dict[str, Any]) -> int:
    tasks = load_tasks()
    new_id = max([int(key) for key in tasks.keys()] + [0]) + 1
    task["id"] = new_id
    tasks[str(new_id)] = task
    write_json(TASKS_PATH, tasks)
    return new_id


def save_test_record(test: dict[str, Any]) -> int:
    tests = load_tests()
    new_id = max([int(key) for key in tests.keys()] + [0]) + 1
    test["id"] = new_id
    tests[str(new_id)] = test
    write_json(TESTS_PATH, tests)
    return new_id


def append_result(username: str, payload: dict[str, Any]) -> None:
    results = load_results()
    payload.setdefault("result_id", secrets.token_hex(8))
    if payload.get("kind") == "task":
        payload.setdefault(
            "teacher_review",
            {
                "status": "pending",
                "comment": "",
                "score": "",
                "rubric": rubric_from_payload(),
                "reviewed_by": "",
                "reviewed_at": "",
            },
        )
    results.setdefault(username, []).append(payload)
    results[username].sort(key=lambda item: parse_iso(item.get("date")), reverse=True)
    write_json(RESULTS_PATH, results)


def check_solution(question: dict[str, Any], user_answer: str) -> dict[str, Any]:
    normalized_answer = normalize_text(user_answer)
    keywords = question.get("keywords", [])
    found_keywords = []
    missing_keywords = []

    for keyword in keywords:
        normalized_keyword = normalize_text(keyword)
        if normalized_keyword and normalized_keyword in normalized_answer:
            found_keywords.append(keyword)
        else:
            missing_keywords.append(keyword)

    keyword_score = int((len(found_keywords) / len(keywords)) * 100) if keywords else 0

    best_similarity = 0
    variant_match = False
    for variant in question.get("correct_answers", []):
        score = similarity(user_answer, variant)
        best_similarity = max(best_similarity, score)
        if normalize_text(variant) in normalized_answer or normalized_answer in normalize_text(variant):
            variant_match = True
            best_similarity = 100
            break
        if score >= 68:
            variant_match = True

    article_match = False
    for article_number in re.findall(r"\d+", " ".join(question.get("correct_answers", []))):
        if article_number and article_number in user_answer:
            article_match = True
            break

    is_correct = variant_match or keyword_score >= 60 or (article_match and keyword_score >= 25)
    score = max(keyword_score, best_similarity)
    if article_match:
        score = max(score, 75)
    if is_correct and score < 65:
        score = 65
    if not is_correct and score > 59:
        score = 59

    feedback_lines = []
    if is_correct:
        feedback_lines.append("Ответ в целом верный.")
        if missing_keywords:
            feedback_lines.append("Для более полного ответа стоит упомянуть: " + ", ".join(missing_keywords) + ".")
    else:
        feedback_lines.append("Ответ требует доработки.")
        if missing_keywords:
            feedback_lines.append("Не хватает опорных признаков: " + ", ".join(missing_keywords) + ".")
        feedback_lines.append("Ориентир: " + question.get("correct_answers", [""])[0])
    explanation = question.get("explanation")
    if explanation:
        feedback_lines.append("Пояснение: " + explanation)

    return {
        "is_correct": is_correct,
        "score": score,
        "feedback": "\n".join(feedback_lines),
        "found_keywords": found_keywords,
        "missing_keywords": missing_keywords,
        "article_mentioned": article_match,
        "similarity": best_similarity,
    }


def analyze_ai_risk(answer_text: str) -> dict[str, Any]:
    cleaned = compact_text(answer_text)
    if not cleaned:
        return {"score": 0, "label": "low", "flags": ["Ответ отсутствует."]}

    words = re.findall(r"[A-Za-zА-Яа-я0-9]+", cleaned)
    sentences = [item for item in re.split(r"[.!?]+", cleaned) if item.strip()]
    lower = cleaned.lower()
    unique_ratio = len(set(word.lower() for word in words)) / max(len(words), 1)
    avg_sentence = len(words) / max(len(sentences), 1)

    score = 0
    flags = []

    formal_markers = [
        "таким образом",
        "следовательно",
        "необходимо отметить",
        "исходя из изложенного",
        "вместе с тем",
        "представляется",
    ]
    matched_markers = [marker for marker in formal_markers if marker in lower]
    if matched_markers:
        score += 22
        flags.append("Есть характерные для ИИ канцелярские связки: " + ", ".join(matched_markers[:3]) + ".")
    if len(words) >= 110:
        score += 18
        flags.append("Ответ заметно длиннее типичного краткого учебного решения.")
    if avg_sentence >= 18:
        score += 18
        flags.append("Предложения слишком ровные и длинные для обычного чернового ответа студента.")
    if unique_ratio >= 0.68 and len(words) >= 70:
        score += 12
        flags.append("Лексика выглядит слишком сглаженной и равномерной.")
    if not re.search(r"ст\.?\s*\d+", lower) and len(words) >= 80:
        score += 10
        flags.append("В развернутом ответе нет прямых ссылок на статью УК РФ.")
    if cleaned.count(":") >= 3:
        score += 8
        flags.append("Ответ оформлен как слишком правильная структура-перечень.")

    score = min(score, 100)
    label = "high" if score >= 65 else "medium" if score >= 35 else "low"
    if not flags:
        flags.append("Явных текстовых признаков генерации не обнаружено.")
    return {"score": score, "label": label, "flags": flags}


def analyze_copy_risk(username: str, task: dict[str, Any], question: dict[str, Any], answer_text: str, question_index: int) -> dict[str, Any]:
    cleaned = compact_text(answer_text)
    if not cleaned:
        return {"score": 0, "label": "low", "matches": []}

    matches = []
    local_sources = [
        ("Условие задачи", task.get("text", "")),
        ("Формулировка вопроса", question.get("question", "")),
        ("Эталонный ответ", " ".join(question.get("correct_answers", []))),
        ("Подсказка", task.get("hint", "")),
    ]

    for label, source_text in local_sources:
        candidate = compact_text(source_text)
        if not candidate:
            continue
        score = similarity(cleaned, candidate)
        if score >= 70:
            matches.append({"type": "source", "label": label, "score": score})

    article_numbers = re.findall(r"\d+(?:\.\d+)?", " ".join(question.get("correct_answers", []) + task.get("references", [])))
    for number in article_numbers[:4]:
        article = UK_RF.get(number)
        if not article:
            continue
        article_text = compact_text(article.get("text", ""))
        if not article_text:
            continue
        score = similarity(cleaned, article_text)
        if score >= 72:
            matches.append({"type": "article", "label": f"Статья {number} УК РФ", "score": score})

    for other_user, items in load_results().items():
        for submission in items:
            if submission.get("kind") != "task" or submission.get("task_id") != task.get("id"):
                continue
            details = submission.get("details", [])
            if question_index >= len(details):
                continue
            candidate_answer = compact_text(details[question_index].get("answer", ""))
            if not candidate_answer:
                continue
            score = similarity(cleaned, candidate_answer)
            if score >= 82:
                matches.append(
                    {
                        "type": "student",
                        "label": f"Похоже на ответ пользователя {other_user}",
                        "score": score,
                    }
                )

    best_score = max((item["score"] for item in matches), default=0)
    label = "high" if best_score >= 88 else "medium" if best_score >= 75 else "low"
    return {"score": best_score, "label": label, "matches": sorted(matches, key=lambda item: item["score"], reverse=True)[:5]}


def build_submission_audit(username: str, task: dict[str, Any], results: list[dict[str, Any]]) -> dict[str, Any]:
    audits = []
    for index, item in enumerate(results):
        answer_text = item.get("answer", "")
        question = item.get("question", {})
        copy_risk = analyze_copy_risk(username, task, question, answer_text, index)
        ai_risk = analyze_ai_risk(answer_text)
        audits.append(
            {
                "question_index": index,
                "copy_risk": copy_risk,
                "ai_risk": ai_risk,
            }
        )

    overall_copy = max((entry["copy_risk"]["score"] for entry in audits), default=0)
    overall_ai = max((entry["ai_risk"]["score"] for entry in audits), default=0)
    return {
        "questions": audits,
        "copy_risk": {
            "score": overall_copy,
            "label": "high" if overall_copy >= 88 else "medium" if overall_copy >= 75 else "low",
        },
        "ai_risk": {
            "score": overall_ai,
            "label": "high" if overall_ai >= 65 else "medium" if overall_ai >= 35 else "low",
        },
        "disclaimer": "Это эвристическая проверка. Итоговую оценку делает преподаватель.",
    }


def summarize_activity(item: dict[str, Any]) -> dict[str, Any]:
    if item.get("kind") == "test" or item.get("test_id") is not None:
        return {
            "kind": "test",
            "title": item.get("test_name", "Тест"),
            "score": item.get("score", 0),
            "status": item.get("passed", False),
            "theme": item.get("topic", "Тест"),
            "date": item.get("date"),
        }

    return {
        "kind": "task",
        "title": item.get("task_title", "Задача"),
        "score": item.get("score", 0),
        "status": item.get("all_correct", False),
        "theme": item.get("theme", "Задача"),
        "date": item.get("date"),
    }


def xp_for_result(item: dict[str, Any]) -> int:
    score = int(item.get("score", 0) or 0)
    if item.get("kind") == "test" or item.get("test_id") is not None:
        xp = 16 + score // 5
        if item.get("passed", score >= 60):
            xp += 8
        return xp

    xp = 24 + score // 4
    if item.get("all_correct", False):
        xp += 10
    review = normalized_teacher_review(item.get("teacher_review", {}))
    if review.get("status") == "reviewed":
        xp += 6
    return xp


def build_learning_streak(results: list[dict[str, Any]]) -> dict[str, Any]:
    activity_dates = sorted(
        {
            parse_iso(item.get("date")).date()
            for item in results
            if item.get("date") and parse_iso(item.get("date")) != datetime.min
        }
    )
    if not activity_dates:
        return {"current": 0, "best": 0, "last_active": "", "active_today": False}

    best = 1
    current_chain = 1
    for index in range(1, len(activity_dates)):
        if activity_dates[index] - activity_dates[index - 1] == timedelta(days=1):
            current_chain += 1
            best = max(best, current_chain)
        else:
            current_chain = 1

    today = datetime.now().date()
    last_day = activity_dates[-1]
    if (today - last_day).days > 1:
        current = 0
    else:
        current = 1
        pointer = len(activity_dates) - 1
        anchor = last_day
        while pointer > 0 and anchor - activity_dates[pointer - 1] == timedelta(days=1):
            current += 1
            anchor = activity_dates[pointer - 1]
            pointer -= 1

    return {
        "current": current,
        "best": best,
        "last_active": last_day.isoformat(),
        "active_today": last_day == today,
    }


def level_badge_for(level: int) -> str:
    badges = [
        "Новичок дела",
        "Следователь конспектов",
        "Квалификатор",
        "Охотник за ошибками",
        "Магистр состава",
        "Лорд диспозиции",
        "Архитектор квалификации",
    ]
    return badges[min(len(badges) - 1, max(0, level - 1))]


def build_level_state(total_xp: int) -> dict[str, Any]:
    step = 120
    level = max(1, total_xp // step + 1)
    current_xp = total_xp - (level - 1) * step
    needed_xp = step
    progress = int((current_xp / needed_xp) * 100) if needed_xp else 100
    return {
        "xp": total_xp,
        "level": level,
        "title": level_badge_for(level),
        "current_xp": current_xp,
        "needed_xp": needed_xp,
        "progress": progress,
        "next_level": level + 1,
    }


def build_achievement_cards(
    solved_tasks: int,
    completed_tests: int,
    current_streak: int,
    overall_accuracy: int,
    teacher_reviewed_total: int,
) -> list[dict[str, Any]]:
    cards = []
    definitions = [
        ("first_case", "Первое дело", solved_tasks >= 1, "Первая решённая задача. Профиль официально ожил."),
        ("combo_three", "Серия x3", current_streak >= 3, "Три дня подряд. Уже не случайность, а темп."),
        ("accuracy", "Холодная квалификация", overall_accuracy >= 80, "Точность держится выше 80%. Это уже серьёзно."),
        ("tests", "Тестовый режим", completed_tests >= 5, "Пять тестов закрыты. Кнопка «дальше» найдена."),
        ("reviewed", "Проверено практикой", teacher_reviewed_total >= 3, "Есть несколько работ с реальной проверкой преподавателя."),
    ]
    for code, title, unlocked, description in definitions:
        cards.append({"code": code, "title": title, "unlocked": unlocked, "description": description})
    return cards


def build_player_quests(
    my_assignments: list[dict[str, Any]],
    weak_topics: list[dict[str, Any]],
    strongest_topics: list[tuple[str, int]],
    solved_tasks: int,
    completed_tests: int,
) -> list[dict[str, Any]]:
    quests: list[dict[str, Any]] = []
    if solved_tasks == 0:
        quests.append(
            {
                "title": "Открыть первое дело",
                "description": "Реши первую задачу и запусти прогресс профиля.",
                "tag": "Старт",
                "meme": "Пустой профиль сам себя не прокачает.",
            }
        )
    if completed_tests < 3:
        quests.append(
            {
                "title": "Быстрый разгон",
                "description": "Закрой ещё один тест, чтобы набрать темп и XP.",
                "tag": "Буст",
                "meme": "Это не speedrun, но темп уже хороший.",
            }
        )
    for assignment in my_assignments:
        progress = assignment.get("progress", {})
        if progress.get("status") in {"pending", "overdue"}:
            quests.append(
                {
                    "title": assignment.get("title", "Назначение"),
                    "description": f"Закрой назначение по теме «{assignment.get('item', {}).get('theme') or assignment.get('item', {}).get('topic') or assignment.get('kind', 'материал')}».",
                    "tag": "Горит" if progress.get("status") == "overdue" else "В работе",
                    "meme": "Этот дедлайн уже смотрит слишком уверенно." if progress.get("status") == "overdue" else "Ещё чуть-чуть, и квест уйдёт в архив побед.",
                }
            )
        if len(quests) >= 3:
            break
    for item in weak_topics:
        if len(quests) >= 3:
            break
        quests.append(
            {
                "title": f"Подтянуть тему: {item.get('topic', 'тема')}",
                "description": f"Сделай ещё 1-2 попытки и подними средний результат выше {max(70, int(item.get('avg_score', 0)) + 10)}%.",
                "tag": "Фокус",
                "meme": "Слабая тема найдена. Пора вернуть уважение к диспозиции.",
            }
        )
    if strongest_topics and len(quests) < 3:
        quests.append(
            {
                "title": f"Комбо по теме: {strongest_topics[0][0]}",
                "description": "Закрепи сильную тему ещё одной задачей и собери серию без просадки.",
                "tag": "Комбо",
                "meme": "Когда тема идёт легко, грех не взять лишний XP.",
            }
        )
    return quests[:3]


def build_player_status(level_state: dict[str, Any], streak: dict[str, Any], pending_assignments: int, overall_accuracy: int) -> str:
    if level_state["xp"] == 0:
        return "Пора открыть первое дело. Кодекс сам себя не освоит."
    if pending_assignments:
        return "Есть хвосты. Лучше закрыть их раньше, чем они закроют настроение."
    if streak["current"] >= 5:
        return "Серия держится. Это уже режим «не трогать, человек в форме»."
    if overall_accuracy >= 85:
        return "Холодная квалификация, тёплый результат."
    return "Темп хороший: не суета, а уверенный апдейт юридического скилла."


def build_profile_stats(username: str) -> dict[str, Any]:
    results = load_results().get(username, [])
    task_results = [item for item in results if item.get("kind") == "task" or item.get("task_id") is not None]
    test_results = [item for item in results if item.get("kind") == "test" or item.get("test_id") is not None]

    solved_tasks = len(task_results)
    passed_tasks = sum(1 for item in task_results if item.get("all_correct"))
    completed_tests = len(test_results)
    passed_tests = sum(1 for item in test_results if item.get("passed", item.get("score", 0) >= 60))

    avg_task_score = int(sum(item.get("score", 0) for item in task_results) / solved_tasks) if solved_tasks else 0
    avg_test_score = int(sum(item.get("score", 0) for item in test_results) / completed_tests) if completed_tests else 0
    overall_accuracy = int(((passed_tasks + passed_tests) / max(solved_tasks + completed_tests, 1)) * 100) if (solved_tasks or completed_tests) else 0

    topic_counter: dict[str, int] = {}
    topic_scores: dict[str, list[int]] = {}
    for item in results:
        topic = item.get("theme") or item.get("topic") or "Без темы"
        topic_counter[topic] = topic_counter.get(topic, 0) + 1
        topic_scores.setdefault(topic, []).append(int(item.get("score", 0)))

    strongest_topics = sorted(topic_counter.items(), key=lambda pair: pair[1], reverse=True)[:5]
    weak_topics = sorted(
        [
            {
                "topic": topic,
                "attempts": len(scores),
                "avg_score": int(sum(scores) / len(scores)) if scores else 0,
            }
            for topic, scores in topic_scores.items()
            if scores
        ],
        key=lambda item: (item["avg_score"], -item["attempts"], item["topic"]),
    )[:5]
    activities = [{**summarize_activity(item), "xp_gained": xp_for_result(item)} for item in results]
    activities.sort(key=lambda item: parse_iso(item.get("date")), reverse=True)

    created_tasks = [task for task in load_tasks().values() if task.get("author") == username]
    created_tests = [test for test in load_tests().values() if test.get("created_by") == username]
    my_groups = groups_for_user(username, load_users().get(username, {}).get("role"))
    my_assignments = assignments_for_student(username) if load_users().get(username, {}).get("role") == "student" else []
    reviewed_task_results = [
        item
        for item in task_results
        if normalized_teacher_review(item.get("teacher_review", {})).get("status") in {"reviewed", "needs_revision"}
    ]
    latest_teacher_feedback = sorted(
        reviewed_task_results,
        key=lambda item: parse_iso(normalized_teacher_review(item.get("teacher_review", {})).get("reviewed_at") or item.get("date")),
        reverse=True,
    )[:6]
    pending_teacher_reviews = sum(
        1 for item in task_results if normalized_teacher_review(item.get("teacher_review", {})).get("status", "pending") == "pending"
    )
    pending_assignments = sum(1 for item in my_assignments if item.get("progress", {}).get("status") in {"pending", "overdue"})
    teacher_scores = [
        int(normalized_teacher_review(item.get("teacher_review", {})).get("score"))
        for item in reviewed_task_results
        if str(normalized_teacher_review(item.get("teacher_review", {})).get("score", "")).isdigit()
    ]
    teacher_average_score = int(sum(teacher_scores) / len(teacher_scores)) if teacher_scores else 0
    total_xp = sum(xp_for_result(item) for item in results)
    level_state = build_level_state(total_xp)
    streak = build_learning_streak(results)
    achievements = build_achievement_cards(
        solved_tasks,
        completed_tests,
        streak["current"],
        overall_accuracy,
        len(reviewed_task_results),
    )
    quests = build_player_quests(my_assignments, weak_topics, strongest_topics, solved_tasks, completed_tests)
    player_status = build_player_status(level_state, streak, pending_assignments, overall_accuracy)

    return {
        "task_results": task_results,
        "test_results": test_results,
        "solved_tasks": solved_tasks,
        "passed_tasks": passed_tasks,
        "completed_tests": completed_tests,
        "passed_tests": passed_tests,
        "avg_task_score": avg_task_score,
        "avg_test_score": avg_test_score,
        "overall_accuracy": overall_accuracy,
        "strongest_topics": strongest_topics,
        "weak_topics": weak_topics,
        "activities": activities[:12],
        "created_tasks": created_tasks[:8],
        "created_tests": created_tests[:8],
        "my_groups": my_groups,
        "my_assignments": my_assignments[:8],
        "pending_assignments": pending_assignments,
        "pending_teacher_reviews": pending_teacher_reviews,
        "teacher_reviewed_total": len(reviewed_task_results),
        "teacher_average_score": teacher_average_score,
        "latest_teacher_feedback": latest_teacher_feedback,
        "level_state": level_state,
        "streak": streak,
        "achievements": achievements,
        "quests": quests,
        "player_status": player_status,
    }


def build_student_review(username: str) -> dict[str, Any]:
    users = load_users()
    user = users.get(username, {})
    items = load_results().get(username, [])
    task_map = load_tasks()

    entries = []
    suspicious_total = 0
    pending_total = 0
    for item in items:
        kind = item.get("kind", "task" if item.get("task_id") is not None else "test")
        audit = item.get("teacher_audit", {})
        review = normalized_teacher_review(item.get("teacher_review", {}))
        if kind == "task":
            if audit.get("copy_risk", {}).get("label") in {"medium", "high"} or audit.get("ai_risk", {}).get("label") in {"medium", "high"}:
                suspicious_total += 1
            if review.get("status", "pending") == "pending":
                pending_total += 1
        entries.append(
            {
                "result_id": item.get("result_id"),
                "kind": kind,
                "title": item.get("task_title") or item.get("test_name") or "Материал",
                "topic": item.get("theme") or item.get("topic") or "",
                "score": item.get("score", 0),
                "date": item.get("date", ""),
                "details": item.get("details", []),
                "all_correct": item.get("all_correct", False),
                "passed": item.get("passed", False),
                "task": task_map.get(str(item.get("task_id"))) if item.get("task_id") is not None else None,
                "teacher_audit": audit,
                "teacher_review": review,
                "overall_flags": {
                    "copy": audit.get("copy_risk", {}).get("label", "low"),
                    "ai": audit.get("ai_risk", {}).get("label", "low"),
                },
            }
        )

    entries.sort(key=lambda entry: parse_iso(entry.get("date")), reverse=True)
    return {
        "username": username,
        "name": user.get("name", username),
        "role": user.get("role", "student"),
        "entries": entries,
        "pending_total": pending_total,
        "suspicious_total": suspicious_total,
    }


def material_kind_label(kind: str) -> str:
    return {
        "task": "Задача",
        "test": "Тест",
        "quest": "Квест",
    }.get(kind, "Материал")


def resolve_assignment_item(kind: str, item_id: str) -> dict[str, Any] | None:
    if kind == "task":
        return load_tasks().get(str(item_id))
    if kind == "test":
        return load_tests().get(str(item_id))
    if kind == "quest":
        return quest_library().get(str(item_id))
    return None


def summarize_activity(item: dict[str, Any]) -> dict[str, Any]:
    kind = item.get("kind")
    if kind == "test" or item.get("test_id") is not None:
        return {
            "kind": "test",
            "title": item.get("test_name", "Тест"),
            "score": item.get("score", 0),
            "status": item.get("passed", False),
            "theme": item.get("topic", "Тест"),
            "date": item.get("date"),
        }
    if kind == "quest" or item.get("quest_slug"):
        return {
            "kind": "quest",
            "title": item.get("quest_title", "Квест"),
            "score": item.get("score", 0),
            "status": item.get("passed", False),
            "theme": item.get("theme", "Квест"),
            "date": item.get("date"),
        }
    return {
        "kind": "task",
        "title": item.get("task_title", "Задача"),
        "score": item.get("score", 0),
        "status": item.get("all_correct", False),
        "theme": item.get("theme", "Задача"),
        "date": item.get("date"),
    }


def xp_for_result(item: dict[str, Any]) -> int:
    score = int(item.get("score", 0) or 0)
    if item.get("kind") == "test" or item.get("test_id") is not None:
        xp = 16 + score // 5
        if item.get("passed", score >= 60):
            xp += 8
        return xp
    if item.get("kind") == "quest" or item.get("quest_slug"):
        xp = 20 + score // 4
        if item.get("passed", score >= 60):
            xp += 12
        if score >= 90:
            xp += 8
        return xp
    xp = 24 + score // 4
    if item.get("all_correct", False):
        xp += 10
    review = normalized_teacher_review(item.get("teacher_review", {}))
    if review.get("status") == "reviewed":
        xp += 6
    return xp


def build_profile_stats(username: str) -> dict[str, Any]:
    results = load_results().get(username, [])
    task_results = [item for item in results if item.get("kind") == "task" or item.get("task_id") is not None]
    test_results = [item for item in results if item.get("kind") == "test" or item.get("test_id") is not None]
    quest_results = [item for item in results if item.get("kind") == "quest" or item.get("quest_slug")]

    solved_tasks = len(task_results)
    passed_tasks = sum(1 for item in task_results if item.get("all_correct"))
    completed_tests = len(test_results)
    passed_tests = sum(1 for item in test_results if item.get("passed", item.get("score", 0) >= 60))
    completed_quests = len(quest_results)
    passed_quests = sum(1 for item in quest_results if item.get("passed", item.get("score", 0) >= 60))

    avg_task_score = int(sum(item.get("score", 0) for item in task_results) / solved_tasks) if solved_tasks else 0
    avg_test_score = int(sum(item.get("score", 0) for item in test_results) / completed_tests) if completed_tests else 0
    avg_quest_score = int(sum(item.get("score", 0) for item in quest_results) / completed_quests) if completed_quests else 0

    total_attempts = solved_tasks + completed_tests + completed_quests
    total_success = passed_tasks + passed_tests + passed_quests
    overall_accuracy = int((total_success / max(total_attempts, 1)) * 100) if total_attempts else 0

    topic_counter: dict[str, int] = {}
    topic_scores: dict[str, list[int]] = {}
    for item in results:
        topic = item.get("theme") or item.get("topic") or "Без темы"
        topic_counter[topic] = topic_counter.get(topic, 0) + 1
        topic_scores.setdefault(topic, []).append(int(item.get("score", 0)))

    strongest_topics = sorted(topic_counter.items(), key=lambda pair: pair[1], reverse=True)[:5]
    weak_topics = sorted(
        [
            {
                "topic": topic,
                "attempts": len(scores),
                "avg_score": int(sum(scores) / len(scores)) if scores else 0,
            }
            for topic, scores in topic_scores.items()
            if scores
        ],
        key=lambda item: (item["avg_score"], -item["attempts"], item["topic"]),
    )[:5]

    activities = [{**summarize_activity(item), "xp_gained": xp_for_result(item)} for item in results]
    activities.sort(key=lambda item: parse_iso(item.get("date")), reverse=True)

    created_tasks = [task for task in load_tasks().values() if task.get("author") == username]
    created_tests = [test for test in load_tests().values() if test.get("created_by") == username]
    my_groups = groups_for_user(username, load_users().get(username, {}).get("role"))
    my_assignments = assignments_for_student(username) if load_users().get(username, {}).get("role") == "student" else []
    reviewed_task_results = [
        item
        for item in task_results
        if normalized_teacher_review(item.get("teacher_review", {})).get("status") in {"reviewed", "needs_revision"}
    ]
    latest_teacher_feedback = sorted(
        reviewed_task_results,
        key=lambda item: parse_iso(normalized_teacher_review(item.get("teacher_review", {})).get("reviewed_at") or item.get("date")),
        reverse=True,
    )[:6]
    pending_teacher_reviews = sum(
        1 for item in task_results if normalized_teacher_review(item.get("teacher_review", {})).get("status", "pending") == "pending"
    )
    pending_assignments = sum(1 for item in my_assignments if item.get("progress", {}).get("status") in {"pending", "overdue"})
    teacher_scores = [
        int(normalized_teacher_review(item.get("teacher_review", {})).get("score"))
        for item in reviewed_task_results
        if str(normalized_teacher_review(item.get("teacher_review", {})).get("score", "")).isdigit()
    ]
    teacher_average_score = int(sum(teacher_scores) / len(teacher_scores)) if teacher_scores else 0
    total_xp = sum(xp_for_result(item) for item in results)
    level_state = build_level_state(total_xp)
    streak = build_learning_streak(results)
    achievements = build_achievement_cards(
        solved_tasks,
        completed_tests,
        streak["current"],
        overall_accuracy,
        len(reviewed_task_results),
    )
    achievements.append(
        {
            "code": "quest_runner",
            "title": "Квест-раннер",
            "unlocked": completed_quests >= 3,
            "description": "Три пройденные миссии. Уже не проба кнопок, а своя траектория.",
        }
    )
    quests = build_player_quests(my_assignments, weak_topics, strongest_topics, solved_tasks + completed_quests, completed_tests)
    player_status = build_player_status(level_state, streak, pending_assignments, overall_accuracy)

    quest_progress = []
    quest_map = quest_library()
    for slug, quest in quest_map.items():
        attempts = [item for item in quest_results if str(item.get("quest_slug")) == slug]
        best_score = max((int(item.get("score", 0)) for item in attempts), default=0)
        latest = sorted(attempts, key=lambda item: parse_iso(item.get("date")), reverse=True)[0] if attempts else None
        quest_progress.append(
            {
                "slug": slug,
                "title": quest.get("title", slug),
                "theme": quest.get("theme", ""),
                "difficulty": quest.get("difficulty", ""),
                "attempts": len(attempts),
                "best_score": best_score,
                "completed": any(item.get("passed", item.get("score", 0) >= 60) for item in attempts),
                "latest_score": latest.get("score", 0) if latest else 0,
                "latest_date": latest.get("date", "") if latest else "",
            }
        )

    quest_progress.sort(key=lambda item: (not item["completed"], -item["best_score"], item["title"]))

    return {
        "task_results": task_results,
        "test_results": test_results,
        "quest_results": quest_results,
        "solved_tasks": solved_tasks,
        "passed_tasks": passed_tasks,
        "completed_tests": completed_tests,
        "passed_tests": passed_tests,
        "completed_quests": completed_quests,
        "passed_quests": passed_quests,
        "avg_task_score": avg_task_score,
        "avg_test_score": avg_test_score,
        "avg_quest_score": avg_quest_score,
        "overall_accuracy": overall_accuracy,
        "strongest_topics": strongest_topics,
        "weak_topics": weak_topics,
        "activities": activities[:12],
        "created_tasks": created_tasks[:8],
        "created_tests": created_tests[:8],
        "my_groups": my_groups,
        "my_assignments": my_assignments[:8],
        "pending_assignments": pending_assignments,
        "pending_teacher_reviews": pending_teacher_reviews,
        "teacher_reviewed_total": len(reviewed_task_results),
        "teacher_average_score": teacher_average_score,
        "latest_teacher_feedback": latest_teacher_feedback,
        "level_state": level_state,
        "streak": streak,
        "achievements": achievements,
        "quests": quests,
        "quest_progress": quest_progress,
        "player_status": player_status,
    }


def build_teacher_stats() -> dict[str, Any]:
    users = load_users()
    tasks = load_tasks()
    tests = load_tests()
    results = load_results()
    groups = load_groups()
    assignments = load_assignments()
    quests = quest_library()

    students = []
    recent_submissions = []
    for username, payload in users.items():
        if payload.get("role") != "student":
            continue
        profile = build_profile_stats(username)
        student_results = results.get(username, [])
        for item in student_results:
            kind = item.get("kind", "")
            if kind == "task":
                recent_submissions.append(
                    {
                        "username": username,
                        "student_name": payload.get("name", username),
                        "title": item.get("task_title", "Задача"),
                        "topic": item.get("theme", ""),
                        "score": item.get("score", 0),
                        "date": item.get("date", ""),
                        "review_status": item.get("teacher_review", {}).get("status", "pending"),
                        "copy_label": item.get("teacher_audit", {}).get("copy_risk", {}).get("label", "low"),
                        "ai_label": item.get("teacher_audit", {}).get("ai_risk", {}).get("label", "low"),
                        "kind": "task",
                    }
                )
            elif kind == "quest":
                recent_submissions.append(
                    {
                        "username": username,
                        "student_name": payload.get("name", username),
                        "title": item.get("quest_title", "Квест"),
                        "topic": item.get("theme", ""),
                        "score": item.get("score", 0),
                        "date": item.get("date", ""),
                        "review_status": "reviewed" if item.get("passed", item.get("score", 0) >= 60) else "pending",
                        "copy_label": "n/a",
                        "ai_label": "n/a",
                        "kind": "quest",
                    }
                )
        students.append(
            {
                "username": username,
                "name": payload.get("name", username),
                "solved_tasks": profile["solved_tasks"],
                "completed_tests": profile["completed_tests"],
                "completed_quests": profile["completed_quests"],
                "avg_test_score": profile["avg_test_score"],
                "overall_accuracy": profile["overall_accuracy"],
                "pending_reviews": sum(
                    1
                    for item in results.get(username, [])
                    if item.get("kind") == "task" and item.get("teacher_review", {}).get("status", "pending") == "pending"
                ),
                "suspicious_submissions": sum(
                    1
                    for item in results.get(username, [])
                    if item.get("kind") == "task"
                    and (
                        item.get("teacher_audit", {}).get("copy_risk", {}).get("label") in {"medium", "high"}
                        or item.get("teacher_audit", {}).get("ai_risk", {}).get("label") in {"medium", "high"}
                    )
                ),
            }
        )

    students.sort(key=lambda item: item["overall_accuracy"], reverse=True)

    pending_reviews_total = sum(item["pending_reviews"] for item in students)
    suspicious_total = sum(item["suspicious_submissions"] for item in students)

    return {
        "students": students,
        "tasks_total": len(tasks),
        "tests_total": len(tests),
        "quests_total": len(quests),
        "results_total": sum(len(items) for items in results.values()),
        "users_total": len(users),
        "groups_total": len(groups),
        "assignments_total": len(assignments),
        "pending_reviews_total": pending_reviews_total,
        "suspicious_total": suspicious_total,
        "recent_tasks": sorted(tasks.values(), key=lambda item: parse_iso(item.get("created_at")), reverse=True)[:6],
        "recent_tests": sorted(tests.values(), key=lambda item: parse_iso(item.get("created_at")), reverse=True)[:6],
        "recent_submissions": sorted(recent_submissions, key=lambda item: parse_iso(item.get("date")), reverse=True)[:8],
    }


def build_student_review(username: str) -> dict[str, Any]:
    users = load_users()
    user = users.get(username, {})
    items = load_results().get(username, [])
    task_map = load_tasks()
    quest_map = quest_library()

    entries = []
    suspicious_total = 0
    pending_total = 0
    for item in items:
        kind = item.get("kind") or ("task" if item.get("task_id") is not None else "test" if item.get("test_id") is not None else "quest")
        audit = item.get("teacher_audit", {})
        review = normalized_teacher_review(item.get("teacher_review", {}))
        if kind == "task":
            if audit.get("copy_risk", {}).get("label") in {"medium", "high"} or audit.get("ai_risk", {}).get("label") in {"medium", "high"}:
                suspicious_total += 1
            if review.get("status", "pending") == "pending":
                pending_total += 1
        entries.append(
            {
                "result_id": item.get("result_id"),
                "kind": kind,
                "title": item.get("task_title") or item.get("test_name") or item.get("quest_title") or "Материал",
                "topic": item.get("theme") or item.get("topic") or "",
                "score": item.get("score", 0),
                "date": item.get("date", ""),
                "details": item.get("details", []),
                "all_correct": item.get("all_correct", False),
                "passed": item.get("passed", False),
                "task": task_map.get(str(item.get("task_id"))) if item.get("task_id") is not None else None,
                "quest": quest_map.get(str(item.get("quest_slug"))) if item.get("quest_slug") else None,
                "teacher_audit": audit,
                "teacher_review": review,
                "overall_flags": {
                    "copy": audit.get("copy_risk", {}).get("label", "low"),
                    "ai": audit.get("ai_risk", {}).get("label", "low"),
                },
            }
        )

    entries.sort(key=lambda entry: parse_iso(entry.get("date")), reverse=True)
    return {
        "username": username,
        "name": user.get("name", username),
        "role": user.get("role", "student"),
        "entries": entries,
        "pending_total": pending_total,
        "suspicious_total": suspicious_total,
    }


def search_knowledge(query: str, scope: str = "all") -> list[dict[str, Any]]:
    results = []
    query_normalized = normalize_text(query)
    if not query_normalized:
        return results

    if scope in {"all", "uk"}:
        for number, payload in UK_RF.items():
            haystack = " ".join(
                [
                    number,
                    payload.get("title", ""),
                    payload.get("text", ""),
                    payload.get("notes", ""),
                ]
            )
            if query_normalized in normalize_text(haystack):
                results.append(
                    {
                        "type": "УК РФ",
                        "number": number,
                        "title": payload.get("title", ""),
                        "text": payload.get("text", ""),
                        "parts": payload.get("parts", []),
                        "notes": payload.get("notes", ""),
                        "section": payload.get("section", ""),
                        "source_url": payload.get("source_url"),
                    }
                )

    if scope in {"all", "plenum"}:
        for payload in load_plenums().values():
            haystack = " ".join(
                [
                    payload.get("title", ""),
                    payload.get("theme", ""),
                    payload.get("summary", ""),
                    " ".join(payload.get("positions", [])),
                ]
            )
            if query_normalized in normalize_text(haystack):
                results.append(
                    {
                        "type": "ПП ВС РФ",
                        "title": payload.get("title", ""),
                        "text": payload.get("summary", ""),
                        "parts": payload.get("positions", []),
                        "notes": payload.get("theme", ""),
                        "source_url": payload.get("source_url"),
                    }
                )

    if scope in {"all", "topics"}:
        for slug, payload in load_topics().items():
            haystack = " ".join(
                [
                    payload.get("title", ""),
                    payload.get("summary", ""),
                    " ".join(payload.get("keywords", [])),
                    " ".join(payload.get("common_errors", [])),
                ]
            )
            if query_normalized in normalize_text(haystack):
                focus_articles = [UK_RF[number] for number in payload.get("focus_articles", []) if number in UK_RF][:3]
                results.append(
                    {
                        "type": "Тема",
                        "slug": slug,
                        "title": payload.get("title", ""),
                        "text": payload.get("summary", ""),
                        "parts": [f"Ст. {article['number']} УК РФ — {article.get('title', '')}" for article in focus_articles],
                        "notes": "Экзаменационная тема",
                    }
                )

    return results[:30]


def search_knowledge_library(query: str, scope: str = "all") -> list[dict[str, Any]]:
    results = []
    query_normalized = normalize_text(query)
    if not query_normalized:
        return results

    if scope in {"all", "uk"}:
        for number, payload in UK_RF.items():
            haystack = " ".join(
                [
                    number,
                    payload.get("title", ""),
                    payload.get("text", ""),
                    payload.get("notes", ""),
                    " ".join(payload.get("parts", [])),
                ]
            )
            if query_normalized in normalize_text(haystack):
                results.append(
                    {
                        "type": "УК РФ",
                        "slug": number,
                        "number": number,
                        "title": payload.get("title", ""),
                        "text": payload.get("text", ""),
                        "parts": payload.get("parts", []),
                        "notes": payload.get("notes", ""),
                        "section": payload.get("section", ""),
                        "source_url": payload.get("source_url"),
                    }
                )

    if scope in {"all", "plenum"}:
        for payload in load_plenums().values():
            haystack = " ".join(
                [
                    payload.get("id", ""),
                    payload.get("title", ""),
                    payload.get("theme", ""),
                    payload.get("summary", ""),
                    " ".join(payload.get("positions", [])),
                    " ".join(payload.get("paragraphs", [])),
                    payload.get("full_text", ""),
                ]
            )
            if query_normalized in normalize_text(haystack):
                results.append(
                    {
                        "type": "ПП ВС РФ",
                        "slug": payload.get("id", ""),
                        "title": payload.get("title", ""),
                        "text": payload.get("summary", "") or payload.get("full_text", "")[:800],
                        "parts": payload.get("positions", []) or payload.get("paragraphs", [])[:8],
                        "notes": payload.get("theme", ""),
                        "source_url": payload.get("source_url"),
                    }
                )

    if scope in {"all", "topics"}:
        for slug, payload in load_topics().items():
            haystack = " ".join(
                [
                    payload.get("title", ""),
                    payload.get("summary", ""),
                    " ".join(payload.get("keywords", [])),
                    " ".join(payload.get("common_errors", [])),
                ]
            )
            if query_normalized in normalize_text(haystack):
                focus_articles = [UK_RF[number] for number in payload.get("focus_articles", []) if number in UK_RF][:3]
                results.append(
                    {
                        "type": "Тема",
                        "slug": slug,
                        "title": payload.get("title", ""),
                        "text": payload.get("summary", ""),
                        "parts": [f"Ст. {article['number']} УК РФ — {article.get('title', '')}" for article in focus_articles],
                        "notes": "Экзаменационная тема",
                    }
                )

    if scope in {"all", "practice"}:
        for case in load_practice_cases().values():
            haystack = " ".join(
                [
                    case.get("title", ""),
                    case.get("court", ""),
                    case.get("summary", ""),
                    case.get("facts", ""),
                    case.get("holding", ""),
                    " ".join(case.get("article_numbers", [])),
                    " ".join(case.get("topic_keys", [])),
                    " ".join(case.get("proven_elements", [])),
                ]
            )
            if query_normalized in normalize_text(haystack):
                results.append(
                    {
                        "type": "Судебная практика",
                        "slug": case.get("id", ""),
                        "title": case.get("title", ""),
                        "text": case.get("summary", ""),
                        "parts": case.get("proven_elements", []),
                        "notes": case.get("court", ""),
                        "source_url": case.get("source_url", ""),
                    }
                )

    return results[:30]


def build_topic_explanation(topic_key: str) -> str:
    topics = load_topics()
    topic = topics.get(topic_key)
    if not topic:
        return "Тему не удалось распознать. Уточните запрос по статье или составу."

    lines = [topic["title"] + "."]
    lines.append(topic.get("summary", ""))
    focus_articles = []
    for number in topic.get("focus_articles", [])[:4]:
        article = UK_RF.get(number)
        if article:
            focus_articles.append(f"ст. {number} УК РФ ({article.get('title', '')})")
    if focus_articles:
        lines.append("Опорные статьи: " + ", ".join(focus_articles) + ".")
    if topic.get("exam_tips"):
        lines.append("Как разбирать тему: " + " ".join(topic["exam_tips"][:2]))
    return "\n".join(lines)


def detect_topic_key(text: str) -> str | None:
    normalized = normalize_text(text)
    for slug, payload in load_topics().items():
        search_bank = normalize_text(" ".join([payload.get("title", ""), *payload.get("keywords", [])]))
        if any(token and len(token) > 3 and token in search_bank for token in normalized.split()):
            return slug
    return None


def build_ai_context(message: str, task: dict[str, Any] | None = None) -> str:
    context_chunks = []

    if task:
        context_chunks.append(
            "Контекст задачи:\n"
            f"Название: {task.get('title', '')}\n"
            f"Тема: {task.get('theme', '')}\n"
            f"Условие: {task.get('text', '')}\n"
            f"Подсказка преподавателя: {task.get('hint', '')}"
        )

    topic_key = task.get("theme_key") if task else detect_topic_key(message)
    if topic_key:
        topic = load_topics().get(topic_key, {})
        if topic:
            context_chunks.append(
                "Учебная тема:\n"
                f"{topic.get('title', '')}\n"
                f"Кратко: {topic.get('summary', '')}\n"
                f"Советы: {' '.join(topic.get('exam_tips', [])[:3])}"
            )

    knowledge_hits = search_knowledge_library(message)[:4]
    if knowledge_hits:
        hit_lines = []
        for item in knowledge_hits:
            fragment = f"{item.get('type')}: {item.get('title', '')}"
            if item.get("number"):
                fragment = f"{fragment} (ст. {item.get('number')})"
            if item.get("text"):
                fragment += f" — {item.get('text')}"
            if item.get("parts"):
                fragment += " | " + "; ".join(item.get("parts", [])[:3])
            hit_lines.append(fragment)
        context_chunks.append("Релевантные материалы:\n" + "\n".join(hit_lines))

    return "\n\n".join(chunk for chunk in context_chunks if chunk)


def ask_ai_consultant(message: str, task: dict[str, Any] | None = None) -> str | None:
    if OPENAI_CLIENT is None:
        return None

    context_text = build_ai_context(message, task)
    instructions = (
        "Ты учебный консультант по уголовному праву РФ. "
        "Отвечай только в учебных целях, не выдавай ответ как официальную юридическую консультацию. "
        "Пиши по-русски, ясно и по делу. "
        "Когда уместно, ссылайся на статьи УК РФ и постановления Пленума ВС РФ из предоставленного контекста. "
        "Если данных в контексте недостаточно, прямо скажи об этом и дай осторожный учебный ориентир. "
        "Если пользователь просит помощь по задаче, не просто называй ответ, а кратко показывай логику квалификации."
    )
    user_input = f"Вопрос пользователя:\n{message}"
    if context_text:
        user_input += f"\n\nКонтекст:\n{context_text}"

    try:
        response = OPENAI_CLIENT.responses.create(
            model=DEFAULT_OPENAI_MODEL,
            instructions=instructions,
            input=user_input,
            temperature=0.3,
            max_output_tokens=550,
        )
    except Exception:
        return None

    output_text = (response.output_text or "").strip()
    return output_text or None


def review_answer_with_task(message: str, task: dict[str, Any]) -> str | None:
    lower_message = message.lower()
    trigger_markers = ["проверь", "оцен", "мой ответ", "разбери ответ"]
    if not any(marker in lower_message for marker in trigger_markers):
        return None

    answer_text = message
    for separator in ["ответ:", "мой ответ:", "текст ответа:", "\n"]:
        if separator in lower_message:
            original_separator_index = lower_message.find(separator)
            answer_text = message[original_separator_index + len(separator):].strip()
            break

    if len(compact_text(answer_text)) < 8:
        return "Пришлите сам текст ответа после формулировки вроде: 'проверь ответ: ...', и я разберу его по признакам состава."

    lines = []
    for index, question in enumerate(task.get("questions", [])[:2]):
        result = check_solution(question, answer_text)
        label = "в целом попадает в верное направление" if result["is_correct"] else "пока не дотягивает до уверенного ответа"
        lines.append(f"По вопросу {index + 1} ответ {label}.")
        lines.append(result["feedback"])
    lines.append("Совет: сначала назовите статью и часть, затем отдельно раскройте объект, объективную сторону, субъект и форму вины.")
    return "\n".join(lines)


def consultant_response(message: str, task: dict[str, Any] | None = None) -> str:
    normalized = normalize_text(message)
    if not normalized:
        return "Сформулируйте вопрос: например, укажите статью, тему или попросите подсказку по задаче."

    if task:
        reviewed_answer = review_answer_with_task(message, task)
        if reviewed_answer:
            return reviewed_answer

    ai_response = ask_ai_consultant(message, task)
    if ai_response:
        return ai_response

    article_numbers = re.findall(r"\d{1,3}", message)
    if article_numbers:
        article = UK_RF.get(article_numbers[0])
        if article:
            parts = "; ".join(article.get("parts", [])[:3])
            return (
                f"Статья {article_numbers[0]} УК РФ — {article.get('title', '')}.\n"
                f"{article.get('text', '')}\n"
                f"Ключевые ориентиры: {parts or article.get('notes', '')}\n"
                f"Официальный источник: {article.get('source_url')}"
            )

    if task and any(token in normalized for token in ["подскажи", "подсказ", "как решить", "что писать"]):
        return (
            f"Для этой задачи начните с темы: {task.get('theme', 'уголовное право')}.\n"
            f"Подсказка: {task.get('hint', 'Сначала выделите объект, объективную сторону и форму вины.')}\n"
            f"Дальше кратко назовите статью и обоснуйте признаки состава."
        )

    if "план ответа" in normalized or "как построить ответ" in normalized:
        topic_key = task.get("theme_key") if task else detect_topic_key(message)
        topic = load_topics().get(topic_key or "", {})
        lines = ["Удобный план ответа:"]
        lines.append("1. Кратко назвать статью, часть и предполагаемую квалификацию.")
        lines.append("2. Показать, какие факты из условия подтверждают объект и объективную сторону.")
        lines.append("3. Указать субъект и возраст уголовной ответственности.")
        lines.append("4. Раскрыть форму вины, мотив и цель, если они значимы.")
        lines.append("5. Проверить квалифицирующие признаки, примечания и смежные составы.")
        if topic.get("exam_tips"):
            lines.append("Ориентир по теме: " + " ".join(topic.get("exam_tips", [])[:2]))
        return "\n".join(lines)

    if "разниц" in normalized or "отлич" in normalized:
        if "краж" in normalized and "граб" in normalized:
            return "Кража — тайное хищение, грабеж — открытое. В ответе всегда покажите, как именно имущество изымалось и как это воспринимал потерпевший."
        if "убийств" in normalized and "неосторож" in normalized:
            return "Главное различие — форма вины. При убийстве есть умысел на лишение жизни, при причинении смерти по неосторожности его нет."

    topic_key = detect_topic_key(message)
    if topic_key:
        explanation = build_topic_explanation(topic_key)
        topic = load_topics().get(topic_key, {})
        plenums = load_plenums()
        plenum_text = []
        for plenum_id in topic.get("plenum_ids", [])[:2]:
            plenum = plenums.get(plenum_id)
            if plenum:
                plenum_text.append(f"{plenum.get('title')} — {plenum.get('source_url')}")
        if plenum_text:
            explanation += "\nПолезные разъяснения Пленума: " + "; ".join(plenum_text)
        return explanation

    hits = search_knowledge_library(message)
    if hits:
        first = hits[0]
        lines = [f"Нашел ориентир: {first.get('type')} — {first.get('title')}."]
        if first.get("number"):
            lines[0] = f"Нашел ориентир: статья {first.get('number')} УК РФ — {first.get('title')}."
        if first.get("text"):
            lines.append(first["text"])
        if first.get("parts"):
            lines.append("Ключевые позиции: " + "; ".join(first["parts"][:3]))
        if first.get("source_url"):
            lines.append("Официальный источник: " + first["source_url"])
        return "\n".join(lines)

    return "Могу помочь по статье УК РФ, по теме, по различию составов или по конкретной задаче. Попробуйте запрос вроде 'объясни кражу', 'статья 158' или 'подскажи по задаче'."


def extend_generated_setup(setup: str, difficulty: str, theme_key: str) -> str:
    extra_sentences = {
        "easy": {
            "default": [
                "После происшествия участники давали краткие объяснения, из которых виден общий ход событий.",
            ],
        },
        "medium": {
            "default": [
                "После случившегося между участниками возник спор о том, как именно оценивать действия виновного и когда преступление следует считать оконченным.",
                "Часть обстоятельств подтверждается показаниями очевидцев, а часть требует правовой оценки через признаки состава преступления.",
            ],
        },
        "hard": {
            "default": [
                "Стороны процесса по-разному оценивают направленность умысла, момент окончания деяния и значение дополнительных обстоятельств, возникших уже после основного эпизода.",
                "В материалах дела имеются сведения, которые позволяют обсуждать не только основную квалификацию, но и смежные составы, стадию совершения либо распределение ролей участников.",
                "Поэтому при решении задачи важно не ограничиться названием статьи, а последовательно показать, какие признаки состава установлены и почему альтернативная квалификация менее убедительна.",
            ],
        },
    }
    additions = extra_sentences.get(difficulty, {}).get("default", [])
    if theme_key == "self_defense" and difficulty in {"medium", "hard"}:
        additions = additions + [
            "Отдельный спор вызывает вопрос, сохранялась ли реальная опасность в тот момент, когда был причинен вред нападавшему.",
        ]
    if theme_key == "complicity" and difficulty == "hard":
        additions = additions + [
            "Кроме того, следует оценить, ограничивалась ли роль отдельных лиц содействием либо их вклад позволяет говорить о соисполнительстве.",
        ]
    return " ".join([setup, *additions]).strip()


def build_generated_questions(theme_key: str, difficulty: str, explanation: str, keywords: list[str], correct_answers: list[str]) -> list[dict[str, Any]]:
    questions = [
        {
            "question": "Квалифицируйте ситуацию и укажите норму УК РФ, которую следует обсуждать в первую очередь.",
            "keywords": keywords,
            "correct_answers": correct_answers,
            "explanation": explanation,
        }
    ]

    follow_up_bank = {
        "property": [
            {
                "question": "Какие признаки объективной стороны и способ хищения имеют решающее значение в этой ситуации?",
                "keywords": ["способ", "изъятие", "тайное", "открытое", "насилие"],
                "correct_answers": [
                    "Нужно раскрыть способ изъятия имущества, характер восприятия действий потерпевшим и наличие либо отсутствие насилия.",
                ],
                "explanation": "В делах о хищениях квалификация часто строится именно на способе завладения имуществом.",
            },
            {
                "question": "С каким смежным составом нужно обязательно провести разграничение и почему?",
                "keywords": ["разграничение", "смежный состав", "кража", "грабеж", "разбой", "мошенничество"],
                "correct_answers": [
                    "Нужно показать разграничение со смежным составом по способу завладения имуществом и характеру насилия либо обмана.",
                ],
                "explanation": "Хороший учебный ответ не останавливается на названии статьи, а показывает, почему отвергаются близкие варианты.",
            },
        ],
        "life": [
            {
                "question": "Какие факты особенно важны для вывода о форме вины?",
                "keywords": ["форма вины", "умысел", "неосторожность", "отношение к последствиям"],
                "correct_answers": [
                    "Нужно оценить отношение виновного к последствиям, предвидение результата и направленность действий.",
                ],
                "explanation": "В преступлениях против жизни и здоровья форму вины нельзя выводить только из наступившего результата.",
            },
            {
                "question": "Какие смежные составы или альтернативные квалификации нужно обсудить дополнительно?",
                "keywords": ["смежный состав", "убийство", "109", "111", "разграничение"],
                "correct_answers": [
                    "Нужно обсудить близкие составы и показать, по каким признакам они отпадают либо требуют отдельной проверки.",
                ],
                "explanation": "Разграничение составов помогает показать глубину понимания квалификации.",
            },
        ],
        "self_defense": [
            {
                "question": "Какие обстоятельства нужно установить для вывода о наличии либо отсутствии превышения пределов обороны?",
                "keywords": ["реальность угрозы", "характер посягательства", "момент защиты", "соразмерность"],
                "correct_answers": [
                    "Нужно установить характер посягательства, реальность угрозы, момент причинения вреда и соразмерность защиты.",
                ],
                "explanation": "В задачах на необходимую оборону решающими являются обстановка и момент защиты.",
            },
            {
                "question": "Какой порядок рассуждения лучше использовать в письменном ответе?",
                "keywords": ["посягательство", "опасность", "защита", "превышение"],
                "correct_answers": [
                    "Сначала нужно установить посягательство, затем опасность и момент защиты, а после этого оценить вопрос о превышении пределов обороны.",
                ],
                "explanation": "Структурный порядок разбора делает ответ более убедительным.",
            },
        ],
        "complicity": [
            {
                "question": "Какую роль следует обсудить в отношении каждого участника и какие факты это подтверждают?",
                "keywords": ["организатор", "исполнитель", "пособник", "роль"],
                "correct_answers": [
                    "Нужно по каждому участнику отдельно показать его роль и факты, подтверждающие именно такой вклад в преступление.",
                ],
                "explanation": "В теме соучастия важна персонализация уголовно-правовой оценки каждого участника.",
            },
            {
                "question": "Какие признаки предварительного сговора здесь наиболее убедительны?",
                "keywords": ["заранее", "сговор", "распределение ролей", "подготовка"],
                "correct_answers": [
                    "Признаками предварительного сговора являются заранее достигнутая договоренность, распределение ролей и совместная подготовка.",
                ],
                "explanation": "Предварительный сговор раскрывается через время и содержание договоренности.",
            },
        ],
        "stages": [
            {
                "question": "Почему ситуацию нельзя ограничить только приготовлением либо уже оконченным преступлением?",
                "keywords": ["непосредственное исполнение", "покушение", "оконченное", "приготовление"],
                "correct_answers": [
                    "Нужно показать, начал ли виновный непосредственное исполнение и почему деяние не было доведено до конца.",
                ],
                "explanation": "Стадия определяется по степени реализации объективной стороны и причинам незавершенности.",
            },
            {
                "question": "Какие факты особенно важны для определения стадии преступления?",
                "keywords": ["момент", "объективная сторона", "вмешательство", "причины"],
                "correct_answers": [
                    "Ключевыми являются момент начала непосредственного исполнения и обстоятельства, по которым преступление не было завершено.",
                ],
                "explanation": "Для разграничения стадий нужен точный анализ действий и внешних препятствий.",
            },
        ],
        "sentencing": [
            {
                "question": "Какие смягчающие и отягчающие обстоятельства следует обсудить отдельно?",
                "keywords": ["смягчающие", "отягчающие", "61", "63", "рецидив"],
                "correct_answers": [
                    "Нужно отдельно перечислить и оценить смягчающие и отягчающие обстоятельства с опорой на статьи 61 и 63 УК РФ.",
                ],
                "explanation": "В задачах о наказании важно не смешивать разные основания индивидуализации.",
            },
            {
                "question": "Что суд обязан мотивировать при выборе конкретного наказания?",
                "keywords": ["справедливость", "соразмерность", "мотивировка", "60"],
                "correct_answers": [
                    "Суд должен мотивировать, почему именно такой вид и размер наказания соответствуют общественной опасности содеянного и личности виновного.",
                ],
                "explanation": "Без мотивировки выбор наказания в учебном решении выглядит неполным.",
            },
        ],
    }

    extra_questions = follow_up_bank.get(theme_key, follow_up_bank["property"])
    questions.append(extra_questions[0])
    if difficulty in {"medium", "hard"}:
        questions.append(extra_questions[1])
    return questions


def build_solution_outline_for_task(topic: dict[str, Any], references: list[str], difficulty: str) -> list[str]:
    outline = [
        "Сначала назовите статью УК РФ и краткую квалификацию.",
        "Затем разберите факты через элементы состава преступления.",
        "После этого проверьте часть статьи, квалифицирующие признаки и смежные составы.",
    ]
    if references:
        outline.append("В конце закрепите вывод ссылкой на нормы и разъяснения: " + ", ".join(references[:3]) + ".")
    if difficulty == "hard" and topic.get("exam_tips"):
        outline.append("Для сложного уровня полезно отдельно показать альтернативные варианты квалификации и объяснить, почему они отпадают.")
    return outline


def make_task_from_generator(theme_key: str, difficulty: str, author: str) -> dict[str, Any]:
    topics = load_topics()
    bank = TASK_GENERATOR_BANK.get(theme_key, TASK_GENERATOR_BANK["property"])
    topic = topics.get(theme_key, DEFAULT_TOPICS["property"])
    article_numbers = topic.get("focus_articles", [])
    picked_articles = [number for number in article_numbers if number in UK_RF][:2]
    title = random.choice(bank["titles"])
    setup = random.choice(bank["setups"])
    hint = random.choice(bank["hints"])

    question_text = "Квалифицируйте ситуацию и укажите признаки состава, которые имеют решающее значение."
    keywords = []
    correct_answers = []
    references = []
    explanation = topic.get("summary", "")

    if theme_key == "property":
        if "нож" in setup or "угрожал" in setup:
            keywords = ["разбой", "162", "насилие", "нападение"]
            correct_answers = ["Следует рассматривать разбой по статье 162 УК РФ, так как имущество требовали с опасным насилием или угрозой такого насилия."]
            references = ["ст. 162 УК РФ", "ПП ВС РФ № 29 от 27.12.2002"]
        elif "наблюдает" in setup or "наблюдал" in setup:
            keywords = ["грабеж", "161", "открытое", "хищение"]
            correct_answers = ["Ситуация ближе к грабежу по статье 161 УК РФ, поскольку изъятие имущества происходило открыто."]
            references = ["ст. 161 УК РФ", "ПП ВС РФ № 29 от 27.12.2002"]
        else:
            keywords = ["кража", "158", "тайное", "хищение"]
            correct_answers = ["В описании усматривается кража по статье 158 УК РФ, поскольку имущество изъято тайно."]
            references = ["ст. 158 УК РФ", "ПП ВС РФ № 29 от 27.12.2002"]
    elif theme_key == "life":
        if "небрежности" in setup or "выстрел" in setup:
            keywords = ["109", "неосторожность", "смерть"]
            correct_answers = ["Нужно анализировать причинение смерти по неосторожности по статье 109 УК РФ."]
            references = ["ст. 109 УК РФ", "ПП ВС РФ № 1 от 27.01.1999"]
        else:
            keywords = ["111", "тяжкий вред", "здоровью"]
            correct_answers = ["Следует рассматривать умышленное причинение тяжкого вреда здоровью по статье 111 УК РФ."]
            references = ["ст. 111 УК РФ"]
    elif theme_key == "self_defense":
        keywords = ["необходимая оборона", "37", "посягательство", "пределы"]
        correct_answers = ["Нужно проверить условия необходимой обороны по статье 37 УК РФ и оценить, было ли превышение ее пределов."]
        references = ["ст. 37 УК РФ", "ПП ВС РФ № 19 от 27.09.2012"]
    elif theme_key == "complicity":
        keywords = ["33", "соучастие", "роль", "группа лиц"]
        correct_answers = ["В ответе нужно квалифицировать действия с учетом соучастия и распределения ролей по статье 33 УК РФ."]
        references = ["ст. 33 УК РФ", "ст. 35 УК РФ"]
    else:
        keywords = ["30", "покушение", "стадия"]
        correct_answers = ["Необходимо определить стадию совершения преступления и при необходимости сослаться на статью 30 УК РФ."]
        references = ["ст. 29 УК РФ", "ст. 30 УК РФ"]

    questions = build_generated_questions(theme_key, difficulty, explanation, keywords, correct_answers)
    expanded_setup = extend_generated_setup(setup, difficulty, theme_key)
    solution_outline = build_solution_outline_for_task(topic, references or [f"ст. {number} УК РФ" for number in picked_articles], difficulty)

    return {
        "level": difficulty,
        "level_name": LEVEL_LABELS.get(difficulty, "Базовый"),
        "theme_key": theme_key,
        "theme": topic.get("title", "Учебная тема"),
        "title": title,
        "text": expanded_setup,
        "questions": questions,
        "references": references or [f"ст. {number} УК РФ" for number in picked_articles],
        "hint": hint,
        "solution_outline": solution_outline,
        "author": author,
        "visibility": "public",
        "status": "published",
        "source": "generated",
        "created_at": now_iso(),
    }


def build_teacher_stats() -> dict[str, Any]:
    users = load_users()
    tasks = load_tasks()
    tests = load_tests()
    results = load_results()
    groups = load_groups()
    assignments = load_assignments()

    students = []
    recent_submissions = []
    for username, payload in users.items():
        if payload.get("role") != "student":
            continue
        profile = build_profile_stats(username)
        student_results = results.get(username, [])
        for item in student_results:
            if item.get("kind") != "task":
                continue
            recent_submissions.append(
                {
                    "username": username,
                    "student_name": payload.get("name", username),
                    "title": item.get("task_title", "Задача"),
                    "topic": item.get("theme", ""),
                    "score": item.get("score", 0),
                    "date": item.get("date", ""),
                    "review_status": item.get("teacher_review", {}).get("status", "pending"),
                    "copy_label": item.get("teacher_audit", {}).get("copy_risk", {}).get("label", "low"),
                    "ai_label": item.get("teacher_audit", {}).get("ai_risk", {}).get("label", "low"),
                }
            )
        students.append(
            {
                "username": username,
                "name": payload.get("name", username),
                "solved_tasks": profile["solved_tasks"],
                "completed_tests": profile["completed_tests"],
                "avg_test_score": profile["avg_test_score"],
                "overall_accuracy": profile["overall_accuracy"],
                "pending_reviews": sum(
                    1
                    for item in results.get(username, [])
                    if item.get("kind") == "task" and item.get("teacher_review", {}).get("status", "pending") == "pending"
                ),
                "suspicious_submissions": sum(
                    1
                    for item in results.get(username, [])
                    if item.get("kind") == "task"
                    and (
                        item.get("teacher_audit", {}).get("copy_risk", {}).get("label") in {"medium", "high"}
                        or item.get("teacher_audit", {}).get("ai_risk", {}).get("label") in {"medium", "high"}
                    )
                ),
            }
        )

    students.sort(key=lambda item: item["overall_accuracy"], reverse=True)

    pending_reviews_total = sum(item["pending_reviews"] for item in students)
    suspicious_total = sum(item["suspicious_submissions"] for item in students)

    return {
        "students": students,
        "tasks_total": len(tasks),
        "tests_total": len(tests),
        "results_total": sum(len(items) for items in results.values()),
        "users_total": len(users),
        "groups_total": len(groups),
        "assignments_total": len(assignments),
        "pending_reviews_total": pending_reviews_total,
        "suspicious_total": suspicious_total,
        "recent_tasks": sorted(tasks.values(), key=lambda item: parse_iso(item.get("created_at")), reverse=True)[:6],
        "recent_tests": sorted(tests.values(), key=lambda item: parse_iso(item.get("created_at")), reverse=True)[:6],
        "recent_submissions": sorted(recent_submissions, key=lambda item: parse_iso(item.get("date")), reverse=True)[:8],
    }


def save_group_record(group: dict[str, Any]) -> str:
    groups = load_groups()
    group_id = group.get("id") or secrets.token_hex(4)
    group["id"] = group_id
    groups[group_id] = group
    write_json(GROUPS_PATH, groups)
    return group_id


def save_assignment_record(assignment: dict[str, Any]) -> str:
    assignments = load_assignments()
    assignment_id = assignment.get("id") or secrets.token_hex(5)
    assignment["id"] = assignment_id
    assignments[assignment_id] = assignment
    write_json(ASSIGNMENTS_PATH, assignments)
    return assignment_id


def group_is_visible_to_current_user(group: dict[str, Any]) -> bool:
    role = session.get("role")
    username = session.get("user")
    if role == "admin":
        return True
    if role == "teacher":
        return normalize_username(group.get("teacher", "")) == normalize_username(username or "")
    if role == "student":
        return normalize_username(username or "") in group.get("students", [])
    return False


def build_group_detail(group_id: str) -> dict[str, Any] | None:
    group = load_groups().get(group_id)
    if not group:
        return None

    users = load_users()
    tasks = load_tasks()
    tests = load_tests()
    quests = quest_library()
    assignment_items = []
    for assignment in load_assignments().values():
        if assignment.get("group_id") != group_id:
            continue
        if assignment.get("kind") == "task":
            item = tasks.get(str(assignment.get("item_id")))
        elif assignment.get("kind") == "test":
            item = tests.get(str(assignment.get("item_id")))
        else:
            item = quests.get(str(assignment.get("item_id")))
        student_progress = []
        for username in group.get("students", []):
            progress = assignment_progress_for_student(assignment, username)
            student_progress.append(
                {
                    "username": username,
                    "name": users.get(username, {}).get("name", username),
                    "progress": progress,
                }
            )
        assignment_payload = copy.deepcopy(assignment)
        assignment_payload["item"] = item
        assignment_payload["student_progress"] = student_progress
        assignment_items.append(assignment_payload)

    assignment_items.sort(key=lambda item: (item.get("due_date") or "9999-12-31", item.get("created_at", "")))
    students = [
        {
            "username": username,
            "name": users.get(username, {}).get("name", username),
            "assignments_pending": sum(
                1
                for assignment in assignment_items
                if next(
                    (
                        entry
                        for entry in assignment.get("student_progress", [])
                        if entry.get("username") == username and entry.get("progress", {}).get("status") in {"pending", "overdue"}
                    ),
                    None,
                )
            ),
        }
        for username in group.get("students", [])
    ]

    return {
        "group": group,
        "students": students,
        "assignments": assignment_items,
        "tasks": list(tasks.values()),
        "tests": list(tests.values()),
        "quests": list(quests.values()),
    }


def quest_library() -> dict[str, dict[str, Any]]:
    return {
        "property-heist": {
            "slug": "property-heist",
            "title": "Дело о телефоне у торгового центра",
            "kicker": "Квест по квалификации",
            "difficulty": "Средний",
            "estimated_time": "7-10 минут",
            "theme": "Кража, грабеж, разбой",
            "hook": "Нужно отличить тайное хищение от открытого и не перепутать грабеж с разбоем.",
            "brief": [
                "Студент К. вечером вышел из торгового центра и держал телефон в руке. Мимо прошел П., резко выхватил телефон, оттолкнул К. плечом и побежал к парковке.",
                "Потерпевший сразу закричал, двое прохожих увидели происходящее. П. не применял оружие, ударов не наносил, угроз убийством не высказывал.",
                "Через несколько минут П. задержали охранники. Телефон находился при нем, он объяснил, что хотел быстро забрать вещь и скрыться, пока никто не успел помешать.",
            ],
            "theory": [
                "ст. 158 УК РФ — кража",
                "ст. 161 УК РФ — грабеж",
                "ст. 162 УК РФ — разбой",
            ],
            "steps": [
                {
                    "id": "visibility",
                    "title": "Шаг 1. Поймай ключевой факт",
                    "type": "single",
                    "prompt": "Какой факт сильнее всего уводит ситуацию из кражи в открытое хищение?",
                    "options": [
                        {"id": "witnesses", "label": "Телефон был дорогим", "correct": False, "explanation": "Стоимость влияет на оценку ущерба, но не определяет, тайным или открытым было хищение."},
                        {"id": "open-taking", "label": "Потерпевший и прохожие сразу увидели изъятие телефона", "correct": True, "explanation": "Именно открытый характер изъятия уводит дело из логики кражи и приближает его к грабежу."},
                        {"id": "late-hour", "label": "Это произошло вечером у торгового центра", "correct": False, "explanation": "Время и место важны для фабулы, но не являются главным квалифицирующим признаком в этом вопросе."},
                    ],
                },
                {
                    "id": "elements",
                    "title": "Шаг 2. Собери признаки состава",
                    "type": "multi",
                    "prompt": "Что здесь нужно доказать именно для грабежа? Выбери все верные позиции.",
                    "options": [
                        {"id": "open", "label": "Открытый способ изъятия имущества", "correct": True, "explanation": "Да, открытость — один из центральных признаков грабежа."},
                        {"id": "mercenary", "label": "Корыстная цель завладения чужим имуществом", "correct": True, "explanation": "Да, для имущественного хищения нужно показать корыстную направленность действий."},
                        {"id": "dangerous", "label": "Опасное для жизни насилие либо угроза такого насилия", "correct": False, "explanation": "Это уже территория разбоя, а не обычного грабежа."},
                        {"id": "intent", "label": "Прямой умысел на открытое завладение телефоном", "correct": True, "explanation": "Да, здесь нужно показать, что виновный понимал открытый характер своих действий."},
                    ],
                },
                {
                    "id": "violence",
                    "title": "Шаг 3. Отсеки разбой",
                    "type": "single",
                    "prompt": "Почему в этой фабуле пока рано уходить в ст. 162 УК РФ?",
                    "options": [
                        {"id": "no-dangerous", "label": "Нет данных об опасном насилии или угрозе такого насилия", "correct": True, "explanation": "Верно. Толчок и рывок сами по себе еще не тянут на разбой, если нет опасного насилия."},
                        {"id": "first-offense", "label": "П. раньше не судим", "correct": False, "explanation": "Судимость влияет на личность виновного, но не решает вопрос о составе данного преступления."},
                        {"id": "small-damage", "label": "Телефон не относится к особо ценному имуществу", "correct": False, "explanation": "Размер и ценность вещи не заменяют признак опасного насилия, который важен для разбоя."},
                    ],
                },
                {
                    "id": "answer-structure",
                    "title": "Шаг 4. Собери логику ответа",
                    "type": "single",
                    "prompt": "Какой порядок анализа здесь самый сильный для письменного разбора?",
                    "options": [
                        {"id": "best-order", "label": "Факты -> открытость изъятия -> характер насилия -> форма вины -> итоговая квалификация", "correct": True, "explanation": "Это взрослая логика ответа: от фактов к признакам состава и только потом к квалификации."},
                        {"id": "bad-order", "label": "Сразу назвать статью, а потом коротко подобрать факты под готовый вывод", "correct": False, "explanation": "Такой ответ выглядит сырым: сначала нужно доказать признаки, а не только назвать номер статьи."},
                        {"id": "citation-only", "label": "Переписать три статьи подряд и дать общий вывод без сравнения составов", "correct": False, "explanation": "Простой пересказ норм без анализа смежных составов не решает задачу по квалификации."},
                    ],
                },
                {
                    "id": "qualification",
                    "title": "Финал. Итоговая квалификация",
                    "type": "single",
                    "prompt": "Какой вывод сейчас выглядит наиболее обоснованным?",
                    "options": [
                        {"id": "art158", "label": "ст. 158 УК РФ — кража", "correct": False, "explanation": "Нет: изъятие происходило открыто, в присутствии потерпевшего и свидетелей."},
                        {"id": "art161", "label": "ст. 161 УК РФ — грабеж", "correct": True, "explanation": "Да: открытое хищение чужого имущества без опасного насилия здесь выглядит основным выводом."},
                        {"id": "art162", "label": "ст. 162 УК РФ — разбой", "correct": False, "explanation": "Пока недостаточно данных об опасном насилии или угрозе такого насилия."},
                    ],
                },
            ],
            "result_blocks": [
                "Опорный вывод: решающее значение имеет открытый характер изъятия имущества.",
                "Для разбоя нужно опасное для жизни или здоровья насилие либо угроза такого насилия; в этой фабуле этого пока нет.",
                "Сильный письменный ответ должен показать разграничение ст. 158, 161 и 162 УК РФ, а не только назвать одну норму.",
            ],
            "recommended_articles": ["158", "161", "162"],
            "recommended_practice_ids": ["vsrf-158-subjective-secrecy"],
        }
    }


def quest_library() -> dict[str, dict[str, Any]]:
    return {
        "property-heist": {
            "slug": "property-heist",
            "title": "Дело о телефоне у торгового центра",
            "kicker": "Учебная миссия",
            "difficulty": "Средний",
            "estimated_time": "7-10 минут",
            "theme": "Кража, грабеж, разбой",
            "map_label": "Линия имущественных составов",
            "hook": "Нужно отличить тайное хищение от открытого и не перепутать грабеж с разбоем.",
            "mission_goal": "Собрать признаки состава и выйти на корректную квалификацию без угадывания статьи по вайбу.",
            "mentor": {
                "name": "Куратор Лекса",
                "role": "тренажер квалификации",
                "note": "В этой миссии решает не стоимость телефона, а характер изъятия и насилия.",
            },
            "intel": [
                "Фокус на разграничении ст. 158, 161 и 162 УК РФ.",
                "Сначала анализируем факты, потом признаки состава, и только потом называем норму.",
                "Если опасного насилия нет, в разбой уходить рано.",
            ],
            "rewards": [
                "+120 XP",
                "бейдж 'Квалификатор имущества'",
                "разбор смежных составов",
            ],
            "brief": [
                "Студент К. вечером вышел из торгового центра и держал телефон в руке. Мимо прошел П., резко выхватил телефон, оттолкнул К. плечом и побежал к парковке.",
                "Потерпевший сразу закричал, двое прохожих увидели происходящее. П. не применял оружие, ударов не наносил, угроз убийством не высказывал.",
                "Через несколько минут П. задержали охранники. Телефон находился при нем, он объяснил, что хотел быстро забрать вещь и скрыться, пока никто не успел помешать.",
            ],
            "theory": [
                "ст. 158 УК РФ — кража",
                "ст. 161 УК РФ — грабеж",
                "ст. 162 УК РФ — разбой",
            ],
            "steps": [
                {
                    "id": "visibility",
                    "title": "Шаг 1. Поймай ключевой факт",
                    "type": "single",
                    "prompt": "Какой факт сильнее всего уводит ситуацию из кражи в открытое хищение?",
                    "context": "Здесь важно увидеть момент, который меняет саму правовую природу изъятия.",
                    "hint": "Ищи не оценку ущерба, а способ завладения имуществом.",
                    "options": [
                        {"id": "witnesses", "label": "Телефон был дорогим", "correct": False, "explanation": "Стоимость влияет на оценку ущерба, но не определяет, тайным или открытым было хищение."},
                        {"id": "open-taking", "label": "Потерпевший и прохожие сразу увидели изъятие телефона", "correct": True, "explanation": "Именно открытый характер изъятия уводит дело из логики кражи и приближает его к грабежу."},
                        {"id": "late-hour", "label": "Это произошло вечером у торгового центра", "correct": False, "explanation": "Время и место важны для фабулы, но не являются главным квалифицирующим признаком в этом вопросе."},
                    ],
                },
                {
                    "id": "elements",
                    "title": "Шаг 2. Собери признаки состава",
                    "type": "multi",
                    "prompt": "Что здесь нужно доказать именно для грабежа? Выбери все верные позиции.",
                    "context": "Сейчас мы переходим от фабулы к юридическим признакам состава.",
                    "hint": "Держи в голове открытость, корыстную цель и прямой умысел.",
                    "options": [
                        {"id": "open", "label": "Открытый способ изъятия имущества", "correct": True, "explanation": "Да, открытость — один из центральных признаков грабежа."},
                        {"id": "mercenary", "label": "Корыстная цель завладения чужим имуществом", "correct": True, "explanation": "Да, для имущественного хищения нужно показать корыстную направленность действий."},
                        {"id": "dangerous", "label": "Опасное для жизни насилие либо угроза такого насилия", "correct": False, "explanation": "Это уже территория разбоя, а не обычного грабежа."},
                        {"id": "intent", "label": "Прямой умысел на открытое завладение телефоном", "correct": True, "explanation": "Да, здесь нужно показать, что виновный понимал открытый характер своих действий."},
                    ],
                },
                {
                    "id": "violence",
                    "title": "Шаг 3. Отсеки разбой",
                    "type": "single",
                    "prompt": "Почему в этой фабуле пока рано уходить в ст. 162 УК РФ?",
                    "context": "Нужно отделить резкий рывок и толчок от опасного насилия.",
                    "hint": "Сравни факты с обязательным признаком разбоя.",
                    "options": [
                        {"id": "no-dangerous", "label": "Нет данных об опасном насилии или угрозе такого насилия", "correct": True, "explanation": "Верно. Толчок и рывок сами по себе еще не тянут на разбой, если нет опасного насилия."},
                        {"id": "first-offense", "label": "П. раньше не судим", "correct": False, "explanation": "Судимость влияет на личность виновного, но не решает вопрос о составе данного преступления."},
                        {"id": "small-damage", "label": "Телефон не относится к особо ценному имуществу", "correct": False, "explanation": "Размер и ценность вещи не заменяют признак опасного насилия, который важен для разбоя."},
                    ],
                },
                {
                    "id": "answer-structure",
                    "title": "Шаг 4. Собери логику ответа",
                    "type": "single",
                    "prompt": "Какой порядок анализа здесь самый сильный для письменного разбора?",
                    "context": "Это уже почти готовый каркас ответа для семинара или зачета.",
                    "hint": "Сильный ответ всегда идет от фактов к выводам.",
                    "options": [
                        {"id": "best-order", "label": "Факты -> открытость изъятия -> характер насилия -> форма вины -> итоговая квалификация", "correct": True, "explanation": "Это взрослая логика ответа: от фактов к признакам состава и только потом к квалификации."},
                        {"id": "bad-order", "label": "Сразу назвать статью, а потом коротко подобрать факты под готовый вывод", "correct": False, "explanation": "Такой ответ выглядит сырым: сначала нужно доказать признаки, а не только назвать номер статьи."},
                        {"id": "citation-only", "label": "Переписать три статьи подряд и дать общий вывод без сравнения составов", "correct": False, "explanation": "Простой пересказ норм без анализа смежных составов не решает задачу по квалификации."},
                    ],
                },
                {
                    "id": "qualification",
                    "title": "Финал. Итоговая квалификация",
                    "type": "single",
                    "prompt": "Какой вывод сейчас выглядит наиболее обоснованным?",
                    "context": "Финальный выбор должен вытекать из всех предыдущих шагов, а не быть случайным.",
                    "hint": "Оцени открытость хищения и отсутствие опасного насилия в связке.",
                    "options": [
                        {"id": "art158", "label": "ст. 158 УК РФ — кража", "correct": False, "explanation": "Нет: изъятие происходило открыто, в присутствии потерпевшего и свидетелей."},
                        {"id": "art161", "label": "ст. 161 УК РФ — грабеж", "correct": True, "explanation": "Да: открытое хищение чужого имущества без опасного насилия здесь выглядит основным выводом."},
                        {"id": "art162", "label": "ст. 162 УК РФ — разбой", "correct": False, "explanation": "Пока недостаточно данных об опасном насилии или угрозе такого насилия."},
                    ],
                },
            ],
            "result_blocks": [
                "Опорный вывод: решающее значение имеет открытый характер изъятия имущества.",
                "Для разбоя нужно опасное для жизни или здоровья насилие либо угроза такого насилия; в этой фабуле этого пока нет.",
                "Сильный письменный ответ должен показать разграничение ст. 158, 161 и 162 УК РФ, а не только назвать одну норму.",
            ],
            "result_messages": {
                "high": "Чистый проход. Здесь уже видно не просто знание статьи, а навык квалифицировать по признакам состава.",
                "mid": "Хороший темп. Основа собрана, осталось точнее держать границу между грабежом и разбоем.",
                "low": "Нормальный учебный заход. После повторного круга фабула будет читаться заметно увереннее.",
            },
            "recommended_articles": ["158", "161", "162"],
            "recommended_practice_ids": ["vsrf-158-subjective-secrecy"],
        },
        "defense-line": {
            "slug": "defense-line",
            "title": "Ночная лестничная клетка",
            "kicker": "Квест по необходимой обороне",
            "difficulty": "Продвинутый",
            "estimated_time": "8-12 минут",
            "theme": "Необходимая оборона",
            "map_label": "Линия обороны",
            "hook": "Нужно понять, сохранялось ли посягательство в момент удара и не вышла ли защита за допустимые пределы.",
            "mission_goal": "Научиться отличать правомерную оборону от превышения ее пределов через анализ реальной опасности.",
            "mentor": {
                "name": "Куратор Лекса",
                "role": "разбор конфликтных фабул",
                "note": "В делах об обороне решает не громкость конфликта, а момент прекращения опасности.",
            },
            "intel": [
                "Фокус на ст. 37 УК РФ и разграничении со ст. 108 и 114 УК РФ.",
                "Нужно проверить реальность посягательства и непосредственность угрозы.",
                "Суды часто спорят именно о том, продолжалась ли опасность в момент причинения вреда.",
            ],
            "rewards": [
                "+140 XP",
                "бейдж 'Линия обороны'",
                "шаблон ответа по ст. 37 УК РФ",
            ],
            "brief": [
                "Ночью С. поднялся на лестничную клетку своего дома и увидел, что у двери квартиры стоит А., который ранее угрожал ему из-за долгового спора.",
                "А. резко двинулся в сторону С., схватил его за куртку и потянул к перилам. В ходе борьбы С. вырвался, отступил на пару шагов и ударил А. металлическим фонарем по голове.",
                "По делу спорят, продолжалось ли в этот момент опасное посягательство или С. уже наносил удар после фактического прекращения нападения.",
            ],
            "theory": [
                "ст. 37 УК РФ — необходимая оборона",
                "ст. 108 УК РФ — убийство при превышении пределов необходимой обороны",
                "ст. 114 УК РФ — причинение тяжкого вреда здоровью при превышении пределов необходимой обороны",
            ],
            "steps": [
                {
                    "id": "danger-source",
                    "title": "Шаг 1. Найди ядро конфликта",
                    "type": "single",
                    "prompt": "Какой вопрос здесь должен стать первым в правовом анализе?",
                    "context": "Без этого невозможно двигаться дальше ни к обороне, ни к превышению.",
                    "hint": "Сначала всегда проверяем само посягательство.",
                    "options": [
                        {"id": "danger", "label": "Сохранялось ли реальное и непосредственное посягательство в момент удара", "correct": True, "explanation": "Да. Это центральный вопрос для дел о необходимой обороне."},
                        {"id": "reputation", "label": "Какая характеристика была у С. по месту жительства", "correct": False, "explanation": "Характеристика личности может иметь значение, но не решает вопрос о правомерности обороны."},
                        {"id": "neighbors", "label": "Сколько соседей слышали конфликт", "correct": False, "explanation": "Свидетели важны для доказательств, но юридическое ядро спора здесь другое."},
                    ],
                },
                {
                    "id": "defense-signs",
                    "title": "Шаг 2. Собери признаки обороны",
                    "type": "multi",
                    "prompt": "Какие обстоятельства прямо важны для оценки необходимой обороны? Выбери все верные позиции.",
                    "context": "Смотрим на обстановку не абстрактно, а через конкретные факты нападения.",
                    "hint": "Опасность, внезапность и момент удара важнее общего впечатления от конфликта.",
                    "options": [
                        {"id": "reality", "label": "Реальность общественно опасного посягательства", "correct": True, "explanation": "Да, мнимое посягательство ломает всю конструкцию необходимой обороны."},
                        {"id": "timing", "label": "Непосредственность угрозы в момент причинения вреда", "correct": True, "explanation": "Да, нужно понять, не прекратилось ли нападение к моменту удара."},
                        {"id": "proportionality", "label": "Соотношение характера защиты и обстановки нападения", "correct": True, "explanation": "Да, именно здесь и рождается вопрос о превышении пределов обороны."},
                        {"id": "confession", "label": "Полное признание вины обороняющимся", "correct": False, "explanation": "Признание не заменяет правовую оценку обстоятельств конфликта."},
                    ],
                },
                {
                    "id": "end-of-danger",
                    "title": "Шаг 3. Проверь прекращение угрозы",
                    "type": "single",
                    "prompt": "Какой факт был бы самым сильным в пользу версии о превышении пределов обороны?",
                    "context": "Здесь нас интересует именно момент, когда опасность могла уже закончиться.",
                    "hint": "Ищи факт, после которого удар выглядит уже не защитой, а ответной расправой.",
                    "options": [
                        {"id": "attack-ended", "label": "Нападавший уже потерял возможность продолжать нападение, а удар был нанесен после паузы", "correct": True, "explanation": "Именно это чаще всего и уводит фабулу из правомерной обороны в превышение."},
                        {"id": "verbal-threats", "label": "До этого между ними были словесные угрозы", "correct": False, "explanation": "Предшествующие угрозы важны, но сами по себе не отвечают на вопрос о моменте прекращения опасности."},
                        {"id": "late-night", "label": "Конфликт произошел ночью", "correct": False, "explanation": "Время суток усиливает напряжение фабулы, но не является решающим юридическим фактом."},
                    ],
                },
                {
                    "id": "article-choice",
                    "title": "Шаг 4. Не прыгай через этапы",
                    "type": "single",
                    "prompt": "Какой подход к квалификации здесь правильнее всего?",
                    "context": "В задачах по обороне опасно сразу выбирать ст. 108 или 114 без разбора ст. 37.",
                    "hint": "Первая проверка всегда идет через правомерность обороны.",
                    "options": [
                        {"id": "start37", "label": "Сначала проверить условия ст. 37 УК РФ, и только при их нарушении обсуждать превышение", "correct": True, "explanation": "Да, это правильная последовательность анализа."},
                        {"id": "start108", "label": "Сразу исходить из превышения, если вред причинен предметом", "correct": False, "explanation": "Орудие не заменяет анализ самой оборонительной ситуации."},
                        {"id": "start114", "label": "Сразу сравнить тяжесть вреда и по ней назвать статью", "correct": False, "explanation": "Тяжесть вреда важна, но без анализа условий обороны вывод будет неполным."},
                    ],
                },
                {
                    "id": "defense-final",
                    "title": "Финал. Ключ к ответу",
                    "type": "single",
                    "prompt": "Какой промежуточный вывод сейчас самый точный?",
                    "context": "Это не выбор окончательного приговора, а формула грамотного учебного ответа.",
                    "hint": "Сильный вывод должен быть осторожным и зависеть от установленного момента прекращения опасности.",
                    "options": [
                        {"id": "fact-sensitive", "label": "Исход зависит от того, продолжалось ли посягательство в момент удара; без этого нельзя честно решить вопрос о ст. 37, 108 или 114", "correct": True, "explanation": "Именно так и выглядит зрелый юридический вывод по этой фабуле."},
                        {"id": "always-excess", "label": "Любой удар металлическим предметом автоматически означает превышение", "correct": False, "explanation": "Автоматизма здесь нет: нужно анализировать конкретную обстановку нападения."},
                        {"id": "always-defense", "label": "Если нападавший начал первым, любые дальнейшие действия С. всегда правомерны", "correct": False, "explanation": "Право на оборону не снимает необходимости оценивать момент прекращения угрозы."},
                    ],
                },
            ],
            "result_blocks": [
                "Главная ось анализа: сохранялась ли непосредственная опасность в момент причинения вреда.",
                "Правомерная оборона не требует идеальной симметрии, но требует связи между защитой и реальным посягательством.",
                "Если нападение уже завершилось, спор смещается к превышению пределов необходимой обороны.",
            ],
            "result_messages": {
                "high": "Сильная работа. Ты держишь логику обороны как судья кассации: спокойно и по фактам.",
                "mid": "База уже на месте. Осталось точнее ловить момент прекращения опасности.",
                "low": "Тема непростая, и это нормально. После второго прохода каркас ст. 37 обычно начинает складываться заметно лучше.",
            },
            "recommended_articles": ["37", "108", "114"],
            "recommended_practice_ids": ["vsrf-37-defense-danger"],
        },
        "fake-deal": {
            "slug": "fake-deal",
            "title": "Ложная сделка с квартирой",
            "kicker": "Квест по мошенничеству",
            "difficulty": "Средний",
            "estimated_time": "8-10 минут",
            "theme": "Мошенничество и момент окончания",
            "map_label": "Линия имущественного обмана",
            "hook": "Нужно понять, когда мошенничество уже окончено, а когда речь еще идет только о покушении.",
            "mission_goal": "Научиться видеть момент окончания мошенничества через возникновение права на имущество и возможности распоряжения им.",
            "mentor": {
                "name": "Куратор Лекса",
                "role": "разбор имущественных схем",
                "note": "В этой миссии самое важное не фактическое заселение, а юридический контроль над имуществом.",
            },
            "intel": [
                "Фокус на ст. 159 УК РФ и моменте окончания преступления.",
                "Важно различать получение имущества и приобретение права на имущество.",
                "Оформление прав может уже означать оконченный состав.",
            ],
            "rewards": [
                "+130 XP",
                "бейдж 'Антифрод'",
                "шпаргалка по моменту окончания состава",
            ],
            "brief": [
                "Гражданка М. представила в регистрирующий орган поддельную доверенность и комплект документов, на основании которых право собственности на квартиру одинокого пенсионера было переоформлено на подконтрольное ей лицо.",
                "Фактически в квартиру М. не въехала и продать ее не успела: сделка вызвала подозрения, после чего началась проверка.",
                "Защита настаивает, что раз реального пользования квартирой не было, речь может идти только о покушении.",
            ],
            "theory": [
                "ст. 159 УК РФ — мошенничество",
                "ст. 30 УК РФ — приготовление и покушение на преступление",
            ],
            "steps": [
                {
                    "id": "object-form",
                    "title": "Шаг 1. Определи форму завладения",
                    "type": "single",
                    "prompt": "О какой форме мошенничества прежде всего идет речь в этой фабуле?",
                    "context": "Нужно точно назвать, что именно приобретается обманом.",
                    "hint": "Смотри не на ключи от квартиры, а на юридический результат схемы.",
                    "options": [
                        {"id": "property-right", "label": "Приобретение права на чужое имущество путем обмана", "correct": True, "explanation": "Да, здесь обман направлен именно на получение права на имущество."},
                        {"id": "secret-theft", "label": "Тайное хищение чужого имущества", "correct": False, "explanation": "Здесь нет тайного изъятия вещи; фабула построена на обмане и оформлении прав."},
                        {"id": "abuse-office", "label": "Злоупотребление должностными полномочиями", "correct": False, "explanation": "В представленной фабуле ключевой состав — имущественный, а не должностной."},
                    ],
                },
                {
                    "id": "completion-moment",
                    "title": "Шаг 2. Поймай момент окончания",
                    "type": "single",
                    "prompt": "Когда такая форма мошенничества обычно считается оконченной?",
                    "context": "Это главная развилка всей задачи.",
                    "hint": "Подумай, когда у лица появляется реальная юридическая возможность распоряжаться объектом.",
                    "options": [
                        {"id": "registration", "label": "Когда право на имущество зарегистрировано и у виновного появилась возможность распоряжаться им", "correct": True, "explanation": "Да, именно этот момент обычно имеет ключевое значение."},
                        {"id": "moving-in", "label": "Только после фактического заселения в квартиру", "correct": False, "explanation": "Фактическое вселение не является обязательным условием окончания такого мошенничества."},
                        {"id": "sale-only", "label": "Только после последующей продажи квартиры", "correct": False, "explanation": "Продажа может и не состояться, но состав уже быть оконченным."},
                    ],
                },
                {
                    "id": "attempt-border",
                    "title": "Шаг 3. Где была бы граница покушения",
                    "type": "single",
                    "prompt": "Какой вариант сильнее всего указывал бы именно на покушение, а не на оконченный состав?",
                    "context": "Нужно увидеть, чего не хватило бы для окончания преступления.",
                    "hint": "Ищи ситуацию, где обман уже запущен, но право на объект еще не возникло.",
                    "options": [
                        {"id": "no-registration", "label": "Документы поданы, но регистрация права не состоялась и распоряжение квартирой не возникло", "correct": True, "explanation": "Да, это как раз сильный аргумент в пользу покушения."},
                        {"id": "no-sale", "label": "Квартира не была перепродана третьим лицам", "correct": False, "explanation": "Перепродажа не обязательна для окончания мошенничества."},
                        {"id": "no-move", "label": "Виновный не успел въехать в квартиру", "correct": False, "explanation": "Отсутствие фактического пользования не означает автоматически, что состав не окончен."},
                    ],
                },
                {
                    "id": "answer-frame",
                    "title": "Шаг 4. Собери письменный ответ",
                    "type": "multi",
                    "prompt": "Какие тезисы должен содержать сильный разбор по этой задаче? Выбери все верные.",
                    "context": "Сейчас строим не только вывод, но и аргументацию.",
                    "hint": "Нужны обман, право на имущество и момент появления возможности распоряжения.",
                    "options": [
                        {"id": "fraud", "label": "Обман был направлен на приобретение права на чужое имущество", "correct": True, "explanation": "Да, это базовый тезис конструкции мошенничества."},
                        {"id": "registration-power", "label": "Регистрация права создала возможность владеть, пользоваться и распоряжаться объектом", "correct": True, "explanation": "Да, этот тезис нужен для вывода об оконченности состава."},
                        {"id": "resale-need", "label": "Без последующей продажи оконченный состав невозможен", "correct": False, "explanation": "Нет, это лишнее и ошибочное ужесточение критерия окончания."},
                        {"id": "attempt-border", "label": "Для покушения важно показать, что право на имущество так и не возникло", "correct": True, "explanation": "Да, именно это и задает границу между покушением и окончанием."},
                    ],
                },
                {
                    "id": "fraud-final",
                    "title": "Финал. Наиболее сильный вывод",
                    "type": "single",
                    "prompt": "Какой вывод сейчас выглядит наиболее точным?",
                    "context": "Финальная квалификация должна опираться на момент возникновения права.",
                    "hint": "Если право уже зарегистрировано, аргумент защиты про отсутствие заселения слабеет.",
                    "options": [
                        {"id": "completed", "label": "При регистрации права и возникновении возможности распоряжения квартирой есть основания говорить об оконченном мошенничестве", "correct": True, "explanation": "Да, это самый сильный вывод по представленной фабуле."},
                        {"id": "attempt-only", "label": "Пока виновный не въехал в квартиру, возможна только квалификация как покушение", "correct": False, "explanation": "Фактическое проживание не является обязательным критерием окончания."},
                        {"id": "civil-only", "label": "Спор носит только гражданско-правовой характер", "correct": False, "explanation": "Поддельные документы и направленность на завладение правом на имущество выводят ситуацию в уголовно-правовую плоскость."},
                    ],
                },
            ],
            "result_blocks": [
                "Для мошенничества в форме приобретения права на имущество ключевым является момент возникновения юридического контроля над объектом.",
                "Фактическое пользование или перепродажа могут не наступить, но это не мешает признать состав оконченным.",
                "Для версии о покушении нужно показать, что право на имущество так и не возникло.",
            ],
            "result_messages": {
                "high": "Отлично. Ты держишь момент окончания состава как опытный антифрод-аналитик.",
                "mid": "Хороший разбор. Еще чуть точнее к границе между регистрацией права и фактическим пользованием — и будет совсем крепко.",
                "low": "Ничего страшного: тема с окончанием мошенничества почти всегда требует второго внимательного прохода.",
            },
            "recommended_articles": ["159", "30"],
            "recommended_practice_ids": ["vsrf-159-completed-with-registration"],
        },
    }


@app.route("/api/quests/<quest_slug>/submit", methods=["POST"])
@login_required
def quest_submit(quest_slug: str):
    quest = quest_library().get(quest_slug)
    if not quest:
        return jsonify({"ok": False, "error": "quest_not_found"}), 404

    payload = request.get_json(silent=True) or {}
    responses = payload.get("responses", [])
    response_map = {}
    for item in responses:
        step_id = str(item.get("stepId", "")).strip()
        selected = item.get("selected", [])
        if step_id:
            response_map[step_id] = [str(value) for value in selected]

    details = []
    correct_count = 0
    for step in quest.get("steps", []):
        selected = response_map.get(step.get("id", ""), [])
        if step.get("type") == "multi":
            correct_ids = sorted(option.get("id") for option in step.get("options", []) if option.get("correct"))
            is_correct = sorted(selected) == correct_ids
        else:
            correct_ids = [option.get("id") for option in step.get("options", []) if option.get("correct")]
            is_correct = bool(selected) and selected[0] in correct_ids
        if is_correct:
            correct_count += 1
        details.append(
            {
                "question": step.get("prompt", ""),
                "user_answer": selected,
                "correct_answer": correct_ids,
                "is_correct": is_correct,
                "explanation": step.get("hint", ""),
            }
        )

    total_steps = len(quest.get("steps", [])) or 1
    score = int((correct_count / total_steps) * 100)
    append_result(
        session["user"],
        {
            "kind": "quest",
            "quest_slug": quest_slug,
            "quest_title": quest.get("title", quest_slug),
            "theme": quest.get("theme", "Квест"),
            "score": score,
            "correct_count": correct_count,
            "total_questions": total_steps,
            "passed": score >= 60,
            "date": now_iso(),
            "details": details,
        },
    )
    return jsonify({"ok": True, "score": score, "correct_count": correct_count, "total_steps": total_steps})


@app.route("/quests")
def quests_list():
    quests = list(quest_library().values())
    return render_template("quests.html", quests=quests, **template_context())


@app.route("/quests/<quest_slug>")
def quest_detail(quest_slug: str):
    quest = quest_library().get(quest_slug)
    if not quest:
        flash("Квест не найден.", "warning")
        return redirect(url_for("quests_list"))
    practice_map = load_practice_cases()
    related_practice = [practice_map[item_id] for item_id in quest.get("recommended_practice_ids", []) if item_id in practice_map]
    related_articles = [UK_RF[number] for number in quest.get("recommended_articles", []) if number in UK_RF]
    return render_template(
        "quest_detail.html",
        quest=quest,
        related_practice=related_practice,
        related_articles=related_articles,
        **template_context(),
    )

@app.route("/")
def index():
    tasks = get_visible_tasks()
    tests = get_visible_tests()[:4]
    topics = load_topics()
    theme_filter = request.args.get("theme", "").strip()
    level_filter = request.args.get("level", "").strip()
    query = request.args.get("q", "").strip()
    player_preview = None

    if theme_filter:
        tasks = [task for task in tasks if task.get("theme_key") == theme_filter]
    if level_filter:
        tasks = [task for task in tasks if task.get("level") == level_filter]
    if query:
        query_normalized = normalize_text(query)
        tasks = [
            task
            for task in tasks
            if query_normalized in normalize_text(task.get("title", ""))
            or query_normalized in normalize_text(task.get("text", ""))
            or query_normalized in normalize_text(task.get("theme", ""))
        ]

    featured_topics = []
    for slug, payload in topics.items():
        featured_topics.append(
            {
                "slug": slug,
                "title": payload.get("title", ""),
                "summary": payload.get("summary", ""),
                "articles": payload.get("focus_articles", [])[:3],
            }
        )

    if session.get("user") and session.get("role") == "student":
        stats = build_profile_stats(session["user"])
        player_preview = {
            "level": stats.get("level_state", {}),
            "streak": stats.get("streak", {}),
            "status": stats.get("player_status", ""),
            "quest": (stats.get("quests") or [{}])[0],
        }

    return render_template(
        "index.html",
        tasks=tasks,
        tests=tests,
        topics=featured_topics,
        selected_theme=theme_filter,
        selected_level=level_filter,
        query=query,
        level_labels=LEVEL_LABELS,
        player_preview=player_preview,
        **template_context(),
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = normalize_username(request.form.get("username", ""))
        password = request.form.get("password", "").strip()
        users = load_users()
        user = users.get(username)

        if user and verify_password(user.get("password", ""), password):
            session.clear()
            session.permanent = True
            session["user"] = username
            session["role"] = user.get("role", "student")
            session["name"] = user.get("name", username)
            flash("Вход выполнен.", "success")
            return redirect(url_for("teacher_dashboard" if session["role"] in {"teacher", "admin"} else "index"))

        flash("Неверный логин или пароль.", "danger")

    return render_template("login.html", demo_users=DEFAULT_USERS, **template_context())


@app.route("/logout")
def logout():
    session.clear()
    flash("Вы вышли из профиля.", "info")
    return redirect(url_for("index"))


@app.route("/register", methods=["GET", "POST"])
def register():
    public_roles = {"student": "Ученик", "teacher": "Преподаватель"}

    if request.method == "POST":
        username = normalize_username(request.form.get("username", ""))
        password = request.form.get("password", "").strip()
        password_confirm = request.form.get("password_confirm", "").strip()
        name = request.form.get("name", "").strip() or username
        role = request.form.get("role", "student").strip()
        if role not in public_roles:
            role = "student"

        if not username or not password:
            flash("Укажите логин и пароль.", "warning")
            return render_template("register.html", public_roles=public_roles, **template_context())

        if not re.fullmatch(r"[a-z0-9_.-]{3,32}", username):
            flash("Логин должен быть длиной 3-32 символа и содержать только латинские буквы, цифры, точку, дефис или нижнее подчеркивание.", "warning")
            return render_template("register.html", public_roles=public_roles, **template_context())

        if password != password_confirm:
            flash("Подтверждение пароля не совпадает.", "warning")
            return render_template("register.html", public_roles=public_roles, **template_context())

        password_error = validate_password_strength(password)
        if password_error:
            flash(password_error, "warning")
            return render_template("register.html", public_roles=public_roles, **template_context())

        users = load_users()
        if username in users:
            flash("Пользователь с таким логином уже существует.", "danger")
            return render_template("register.html", public_roles=public_roles, **template_context())

        users[username] = {
            "password": hash_password(password),
            "name": name,
            "role": role,
            "registered_at": now_iso(),
        }
        write_json(USERS_PATH, users)
        flash("Профиль создан. Теперь можно войти.", "success")
        return redirect(url_for("login"))

    return render_template("register.html", public_roles=public_roles, **template_context())


@app.route("/profile")
@login_required
def profile():
    username = session["user"]
    stats = build_profile_stats(username)
    return render_template("profile.html", stats=stats, **template_context())


@app.route("/profile/password", methods=["POST"])
@login_required
def profile_password():
    current_password = request.form.get("current_password", "").strip()
    new_password = request.form.get("new_password", "").strip()
    confirm_password = request.form.get("confirm_password", "").strip()

    users = load_users()
    username = session["user"]
    user = users.get(username)

    if not user or not verify_password(user.get("password", ""), current_password):
        flash("Текущий пароль указан неверно.", "danger")
        return redirect(url_for("profile"))

    if new_password != confirm_password:
        flash("Подтверждение нового пароля не совпадает.", "warning")
        return redirect(url_for("profile"))

    password_error = validate_password_strength(new_password)
    if password_error:
        flash(password_error, "warning")
        return redirect(url_for("profile"))

    users[username]["password"] = hash_password(new_password)
    write_json(USERS_PATH, users)
    flash("Пароль обновлен.", "success")
    return redirect(url_for("profile"))


@app.route("/knowledge")
def knowledge():
    query = request.args.get("q", "").strip()
    scope = request.args.get("scope", "all")
    results = search_knowledge_library(query, scope) if query else []
    topics = load_topics()
    articles = sorted_uk_articles()
    plenums = list(load_plenums().values())
    practice_cases = list(load_practice_cases().values())
    general_articles = [article for article in articles if article.get("section") == "Общая часть"]
    special_articles = [article for article in articles if article.get("section") != "Общая часть"]

    return render_template(
        "knowledge.html",
        query=query,
        scope=scope,
        results=results,
        topics=topics,
        articles=articles,
        general_articles=general_articles,
        special_articles=special_articles,
        plenums=plenums,
        practice_cases=practice_cases[:8],
        official_uk_url=UK_RF_SOURCE_URL,
        **template_context(),
    )


@app.route("/knowledge/article/<article_number>")
def knowledge_article(article_number: str):
    article = UK_RF.get(str(article_number))
    if not article:
        flash("Статья УК РФ не найдена.", "warning")
        return redirect(url_for("knowledge"))

    related_topics = [
        payload
        for payload in load_topics().values()
        if str(article_number) in payload.get("focus_articles", [])
    ]
    practice_cases = practice_cases_for_article(str(article_number), limit=8)

    return render_template(
        "knowledge_detail.html",
        document_type="uk",
        document=article,
        related_topics=related_topics,
        practice_cases=practice_cases,
        official_uk_url=UK_RF_SOURCE_URL,
        **template_context(),
    )


@app.route("/knowledge/plenum/<plenum_id>")
def knowledge_plenum(plenum_id: str):
    plenum = load_plenums().get(plenum_id)
    if not plenum:
        flash("Постановление Пленума не найдено.", "warning")
        return redirect(url_for("knowledge"))

    return render_template(
        "knowledge_detail.html",
        document_type="plenum",
        document=plenum,
        related_topics=[],
        official_uk_url=UK_RF_SOURCE_URL,
        **template_context(),
    )


@app.route("/chat")
def chat():
    task = None
    task_id = request.args.get("task_id", "").strip()
    if task_id.isdigit():
        task = load_tasks().get(task_id)
    return render_template("chat.html", task=task, **template_context())


@app.route("/chat_api", methods=["POST"])
def chat_api():
    payload = request.get_json(silent=True) or {}
    message = payload.get("message", "")
    task = None
    task_id = str(payload.get("task_id", "")).strip()
    if task_id.isdigit():
        task = load_tasks().get(task_id)
    return jsonify({"response": consultant_response(message, task)})


@app.route("/task/<int:task_id>", methods=["GET", "POST"])
def task_detail(task_id: int):
    task = load_tasks().get(str(task_id))
    if not task:
        flash("Задача не найдена.", "danger")
        return redirect(url_for("index"))
    if not can_access_task(task, session.get("user"), session.get("role")):
        flash("У вас нет доступа к этой задаче.", "warning")
        return redirect(url_for("index"))

    results = None
    all_correct = False

    if request.method == "POST":
        results = []
        all_correct = True
        for index, question in enumerate(task.get("questions", [])):
            user_answer = request.form.get(f"answer_{index}", "").strip()
            analysis = check_solution(question, user_answer)
            results.append({"question": question, "answer": user_answer, "result": analysis})
            if not analysis["is_correct"]:
                all_correct = False

        score = int(sum(item["result"]["score"] for item in results) / len(results)) if results else 0
        if session.get("user"):
            teacher_audit = build_submission_audit(session["user"], task, results)
            append_result(
                session["user"],
                {
                    "kind": "task",
                    "task_id": task_id,
                    "task_title": task.get("title", ""),
                    "theme": task.get("theme", ""),
                    "score": score,
                    "all_correct": all_correct,
                    "date": now_iso(),
                    "details": results,
                    "teacher_audit": teacher_audit,
                },
            )

    return render_template(
        "task.html",
        task=task,
        results=results,
        all_correct=all_correct,
        **template_context(),
    )


@app.route("/random_task")
def random_task():
    tasks = get_visible_tasks()
    if not tasks:
        flash("В банке пока нет доступных задач.", "warning")
        return redirect(url_for("index"))
    selected = random.choice(tasks)
    return redirect(url_for("task_detail", task_id=selected["id"]))


@app.route("/task-generator", methods=["GET", "POST"])
@login_required
def task_generator():
    generated_task = session.get("generated_task")
    topics = load_topics()

    if request.method == "POST":
        action = request.form.get("action", "generate")
        if action == "generate":
            theme_key = request.form.get("theme_key", "property")
            difficulty = request.form.get("difficulty", "easy")
            generated_task = make_task_from_generator(theme_key, difficulty, session["user"])
            session["generated_task"] = generated_task
            flash("Черновик задачи сгенерирован. Его можно сохранить в банк.", "success")
        elif action == "save":
            draft = session.get("generated_task")
            if not draft:
                flash("Сначала сгенерируйте задачу.", "warning")
            else:
                if session.get("role") == "student":
                    draft["visibility"] = "private"
                new_id = save_task(draft)
                session.pop("generated_task", None)
                flash("Сгенерированная задача сохранена.", "success")
                return redirect(url_for("task_detail", task_id=new_id))

    return render_template("task_generator.html", topics=topics, generated_task=generated_task, **template_context())


@app.route("/tasks/new", methods=["GET", "POST"])
@login_required
def create_task():
    topics = load_topics()

    if request.method == "POST":
        title = request.form.get("title", "").strip()
        theme_key = request.form.get("theme_key", "property")
        text = request.form.get("text", "").strip()
        question_texts = request.form.getlist("question_text[]") or [request.form.get("question_text", "").strip()]
        keywords_values = request.form.getlist("keywords[]") or [request.form.get("keywords", "")]
        correct_answer_values = request.form.getlist("correct_answers[]") or [request.form.get("correct_answers", "")]
        explanation_values = request.form.getlist("explanation[]") or [request.form.get("explanation", "")]
        references = [item.strip() for item in request.form.get("references", "").split(",") if item.strip()]
        hint = request.form.get("hint", "").strip()
        level = request.form.get("level", "easy")

        questions = []
        for index, raw_text in enumerate(question_texts):
            question_text = raw_text.strip()
            keywords_raw = keywords_values[index] if index < len(keywords_values) else ""
            correct_answers_raw = correct_answer_values[index] if index < len(correct_answer_values) else ""
            explanation = explanation_values[index].strip() if index < len(explanation_values) else ""
            keywords = [item.strip() for item in keywords_raw.split(",") if item.strip()]
            correct_answers = [item.strip() for item in re.split(r"\s*\|\s*", correct_answers_raw) if item.strip()]
            if not question_text:
                continue
            if not correct_answers:
                continue
            questions.append(
                {
                    "question": question_text,
                    "keywords": keywords,
                    "correct_answers": correct_answers,
                    "explanation": explanation,
                }
            )

        if not title or not text or not questions:
            flash("Заполните название, условие и хотя бы один корректный вопрос с эталонным ответом.", "warning")
            return render_template("create_task.html", topics=topics, level_labels=LEVEL_LABELS, **template_context())

        visibility = "private" if session.get("role") == "student" else request.form.get("visibility", "public")
        topic = topics.get(theme_key, DEFAULT_TOPICS["property"])

        task = {
            "level": level,
            "level_name": LEVEL_LABELS.get(level, "Базовый"),
            "theme_key": theme_key,
            "theme": topic.get("title", ""),
            "title": title,
            "text": text,
            "questions": questions,
            "references": references,
            "hint": hint,
            "author": session["user"],
            "visibility": visibility,
            "status": "published",
            "source": "manual",
            "created_at": now_iso(),
        }
        new_id = save_task(task)
        flash("Задача добавлена в банк.", "success")
        return redirect(url_for("task_detail", task_id=new_id))

    return render_template("create_task.html", topics=topics, level_labels=LEVEL_LABELS, **template_context())


@app.route("/tests")
def tests_list():
    return render_template("tests_list.html", tests=get_visible_tests(), **template_context())


@app.route("/tests/new", methods=["GET", "POST"])
@login_required
@roles_required("teacher", "admin")
def create_test():
    topics = load_topics()

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        description = request.form.get("description", "").strip()
        topic = request.form.get("topic", "").strip()
        visibility = request.form.get("visibility", "public")

        question_texts = request.form.getlist("question_text[]")
        question_options = request.form.getlist("question_options[]")
        question_correct = request.form.getlist("question_correct[]")
        question_explanation = request.form.getlist("question_explanation[]")

        questions = []
        for index, text in enumerate(question_texts):
            text = text.strip()
            options_raw = question_options[index] if index < len(question_options) else ""
            correct_raw = question_correct[index] if index < len(question_correct) else ""
            explanation = question_explanation[index].strip() if index < len(question_explanation) else ""
            options = [item.strip() for item in options_raw.split("|") if item.strip()]

            if not text or len(options) < 2:
                continue

            try:
                correct_index = int(correct_raw)
            except ValueError:
                correct_index = 0

            if correct_index < 0 or correct_index >= len(options):
                correct_index = 0

            questions.append(
                {
                    "question": text,
                    "options": options,
                    "correct": correct_index,
                    "explanation": explanation,
                }
            )

        if not name or not questions:
            flash("Нужны название теста и хотя бы один корректный вопрос.", "warning")
            return render_template("create_test.html", topics=topics, **template_context())

        test = {
            "name": name,
            "description": description,
            "topic": topic or "Авторский тест",
            "questions": questions,
            "created_by": session["user"],
            "visibility": visibility,
            "created_at": now_iso(),
        }
        new_id = save_test_record(test)
        flash("Тест создан.", "success")
        return redirect(url_for("test_view", test_id=new_id))

    return render_template("create_test.html", topics=topics, **template_context())


@app.route("/test/<int:test_id>")
def test_view(test_id: int):
    test = load_tests().get(str(test_id))
    if not test:
        flash("Тест не найден.", "danger")
        return redirect(url_for("tests_list"))
    if not can_access_test(test, session.get("user"), session.get("role")):
        flash("У вас нет доступа к этому тесту.", "warning")
        return redirect(url_for("tests_list"))
    return render_template("test.html", test=test, **template_context())


@app.route("/test/<int:test_id>/submit", methods=["POST"])
def test_submit(test_id: int):
    test = load_tests().get(str(test_id))
    if not test:
        return jsonify({"error": "Тест не найден"}), 404

    if not can_access_test(test, session.get("user"), session.get("role")):
        return jsonify({"error": "Нет доступа к этому тесту"}), 403

    answers = request.get_json(silent=True) or {}
    results = []
    correct_count = 0

    for index, question in enumerate(test.get("questions", [])):
        try:
            selected = int(answers.get(str(index), -1))
        except (TypeError, ValueError):
            selected = -1
        is_correct = selected == question.get("correct")
        if is_correct:
            correct_count += 1

        results.append(
            {
                "question": question.get("question", ""),
                "user_answer": selected,
                "correct_answer": question.get("correct"),
                "is_correct": is_correct,
                "explanation": question.get("explanation", ""),
            }
        )

    total_questions = len(test.get("questions", [])) or 1
    score = int((correct_count / total_questions) * 100)
    passed = score >= 60

    if session.get("user"):
        append_result(
            session["user"],
            {
                "kind": "test",
                "test_id": test_id,
                "test_name": test.get("name", ""),
                "topic": test.get("topic", ""),
                "score": score,
                "correct_count": correct_count,
                "total_questions": total_questions,
                "passed": passed,
                "date": now_iso(),
                "details": results,
            },
        )

    return jsonify(
        {
            "score": score,
            "correct_count": correct_count,
            "total_questions": total_questions,
            "passed": passed,
            "results": results,
        }
    )


@app.route("/groups")
@login_required
def my_groups():
    role = session.get("role")
    if role in {"teacher", "admin"}:
        return redirect(url_for("teacher_groups"))
    return render_template(
        "student_groups.html",
        groups=groups_for_user(session["user"], role),
        assignments=assignments_for_student(session["user"]),
        **template_context(),
    )


@app.route("/groups/join", methods=["GET", "POST"])
@login_required
@roles_required("student")
def join_group():
    if request.method == "POST":
        join_code = request.form.get("join_code", "").strip().upper()
        groups = load_groups()
        target = next((group for group in groups.values() if group.get("join_code", "").upper() == join_code), None)
        if not target:
            flash("Группа с таким кодом не найдена.", "warning")
            return redirect(url_for("join_group"))
        username = session["user"]
        if username not in target.get("students", []):
            target.setdefault("students", []).append(username)
            write_json(GROUPS_PATH, groups)
            flash(f"Вы присоединились к группе '{target.get('name', '')}'.", "success")
        else:
            flash("Вы уже состоите в этой группе.", "info")
        return redirect(url_for("my_groups"))
    return render_template("join_group.html", **template_context())


@app.route("/teacher")
@login_required
@roles_required("teacher", "admin")
def teacher_dashboard():
    stats = build_teacher_stats()
    return render_template("teacher.html", stats=stats, **template_context())


@app.route("/admin/export-data")
@login_required
@roles_required("admin")
def admin_export_data():
    snapshot = {
        "exported_at": now_iso(),
        "users": load_users(),
        "tasks": load_tasks(),
        "tests": load_tests(),
        "results": load_results(),
        "groups": load_groups(),
        "assignments": load_assignments(),
        "topics": load_topics(),
        "plenums": load_plenums(),
        "practice_cases": load_practice_cases(),
        "article_overrides": load_article_overrides(),
        "crimes": read_json(CRIMES_PATH, {}),
    }
    response = app.response_class(
        response=json.dumps(snapshot, ensure_ascii=False, indent=2),
        mimetype="application/json",
    )
    response.headers["Content-Disposition"] = f'attachment; filename="crimlex-backup-{datetime.now().strftime("%Y%m%d-%H%M%S")}.json"'
    return response


@app.route("/admin/content")
@login_required
@roles_required("admin")
def admin_content():
    return render_template(
        "admin_content.html",
        practice_cases=sorted(load_practice_cases().values(), key=lambda item: item.get("decision_date", ""), reverse=True),
        article_overrides=load_article_overrides(),
        articles=sorted_uk_articles(),
        **template_context(),
    )


@app.route("/admin/practice/new", methods=["GET", "POST"])
@login_required
@roles_required("admin")
def admin_practice_new():
    if request.method == "POST":
        case_id = request.form.get("id", "").strip() or f"practice-{secrets.token_hex(4)}"
        title = request.form.get("title", "").strip()
        if not title:
            flash("Укажите название карточки судебной практики.", "warning")
            return render_template("admin_practice_form.html", practice_case=request.form, is_new=True, **template_context())
        save_practice_case_record(
            case_id,
            {
                "title": title,
                "court": request.form.get("court", ""),
                "decision_date": request.form.get("decision_date", ""),
                "article_numbers": [item.strip() for item in request.form.get("article_numbers", "").split(",") if item.strip()],
                "topic_keys": [item.strip() for item in request.form.get("topic_keys", "").split(",") if item.strip()],
                "summary": request.form.get("summary", ""),
                "facts": request.form.get("facts", ""),
                "holding": request.form.get("holding", ""),
                "proven_elements": [item.strip() for item in request.form.get("proven_elements", "").splitlines() if item.strip()],
                "significance": request.form.get("significance", ""),
                "source_name": request.form.get("source_name", ""),
                "source_url": request.form.get("source_url", ""),
            },
        )
        flash("Карточка судебной практики сохранена.", "success")
        return redirect(url_for("admin_content"))
    return render_template("admin_practice_form.html", practice_case={}, is_new=True, **template_context())


@app.route("/admin/practice/<case_id>/edit", methods=["GET", "POST"])
@login_required
@roles_required("admin")
def admin_practice_edit(case_id: str):
    practice_case = load_practice_cases().get(case_id)
    if not practice_case:
        flash("Карточка судебной практики не найдена.", "warning")
        return redirect(url_for("admin_content"))
    if request.method == "POST":
        save_practice_case_record(
            case_id,
            {
                "title": request.form.get("title", ""),
                "court": request.form.get("court", ""),
                "decision_date": request.form.get("decision_date", ""),
                "article_numbers": [item.strip() for item in request.form.get("article_numbers", "").split(",") if item.strip()],
                "topic_keys": [item.strip() for item in request.form.get("topic_keys", "").split(",") if item.strip()],
                "summary": request.form.get("summary", ""),
                "facts": request.form.get("facts", ""),
                "holding": request.form.get("holding", ""),
                "proven_elements": [item.strip() for item in request.form.get("proven_elements", "").splitlines() if item.strip()],
                "significance": request.form.get("significance", ""),
                "source_name": request.form.get("source_name", ""),
                "source_url": request.form.get("source_url", ""),
            },
        )
        flash("Карточка судебной практики обновлена.", "success")
        return redirect(url_for("admin_content"))
    return render_template("admin_practice_form.html", practice_case=practice_case, is_new=False, **template_context())


@app.route("/admin/practice/<case_id>/delete", methods=["POST"])
@login_required
@roles_required("admin")
def admin_practice_delete(case_id: str):
    cases = load_practice_cases()
    if case_id in cases:
        cases.pop(case_id, None)
        write_json(PRACTICE_CASES_PATH, cases)
        flash("Карточка судебной практики удалена.", "success")
    else:
        flash("Карточка судебной практики не найдена.", "warning")
    return redirect(url_for("admin_content"))


@app.route("/admin/articles/<article_number>/edit", methods=["GET", "POST"])
@login_required
@roles_required("admin")
def admin_article_edit(article_number: str):
    article = UK_RF.get(str(article_number))
    if not article:
        flash("Статья УК РФ не найдена.", "warning")
        return redirect(url_for("admin_content"))
    override = load_article_overrides().get(str(article_number), {})
    if request.method == "POST":
        save_article_override_record(
            str(article_number),
            {
                "title": request.form.get("title", ""),
                "text": request.form.get("text", ""),
                "note": request.form.get("note", ""),
                "section": request.form.get("section", ""),
                "source_url": request.form.get("source_url", ""),
                "clauses": [item.strip() for item in request.form.get("clauses", "").splitlines() if item.strip()],
            },
        )
        flash(f"Статья {article_number} обновлена.", "success")
        return redirect(url_for("knowledge_article", article_number=article_number))
    return render_template("admin_article_form.html", article=article, override=override, **template_context())


@app.route("/teacher/groups")
@login_required
@roles_required("teacher", "admin")
def teacher_groups():
    all_groups = groups_for_user(session["user"], session.get("role"))
    return render_template("teacher_groups.html", groups=all_groups, **template_context())


@app.route("/teacher/groups/new", methods=["GET", "POST"])
@login_required
@roles_required("teacher", "admin")
def teacher_create_group():
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        description = request.form.get("description", "").strip()
        if not name:
            flash("Укажите название группы.", "warning")
            return render_template("create_group.html", **template_context())

        existing_codes = {group.get("join_code", "") for group in load_groups().values()}
        join_code = generate_group_code()
        while join_code in existing_codes:
            join_code = generate_group_code()

        group_id = save_group_record(
            {
                "name": name,
                "description": description,
                "teacher": session["user"],
                "students": [],
                "join_code": join_code,
                "created_at": now_iso(),
            }
        )
        flash("Группа создана.", "success")
        return redirect(url_for("teacher_group_detail", group_id=group_id))

    return render_template("create_group.html", **template_context())


@app.route("/teacher/groups/<group_id>")
@login_required
@roles_required("teacher", "admin")
def teacher_group_detail(group_id: str):
    detail = build_group_detail(group_id)
    if not detail or not group_is_visible_to_current_user(detail["group"]):
        flash("Группа не найдена или недоступна.", "warning")
        return redirect(url_for("teacher_groups"))
    return render_template("teacher_group_detail.html", detail=detail, **template_context())


@app.route("/teacher/groups/<group_id>/join-code", methods=["POST"])
@login_required
@roles_required("teacher", "admin")
def teacher_refresh_group_code(group_id: str):
    groups = load_groups()
    group = groups.get(group_id)
    if not group or not group_is_visible_to_current_user(group):
        flash("Группа не найдена или недоступна.", "warning")
        return redirect(url_for("teacher_groups"))

    existing_codes = {item.get("join_code", "") for key, item in groups.items() if key != group_id}
    join_code = generate_group_code()
    while join_code in existing_codes:
        join_code = generate_group_code()
    group["join_code"] = join_code
    write_json(GROUPS_PATH, groups)
    flash("Код приглашения обновлен.", "success")
    return redirect(url_for("teacher_group_detail", group_id=group_id))


@app.route("/teacher/assignments/new", methods=["GET", "POST"])
@login_required
@roles_required("teacher", "admin")
def teacher_create_assignment():
    groups = groups_for_user(session["user"], session.get("role"))
    tasks = load_tasks()
    tests = load_tests()
    quests = quest_library()
    visible_tasks = [task for task in tasks.values() if can_access_task(task, session["user"], session.get("role"))]
    visible_tests = [test for test in tests.values() if can_access_test(test, session["user"], session.get("role"))]
    visible_quests = list(quests.values())

    if request.method == "POST":
        title = request.form.get("title", "").strip()
        description = request.form.get("description", "").strip()
        kind = request.form.get("kind", "task").strip()
        group_id = request.form.get("group_id", "").strip()
        item_id = request.form.get("item_id", "").strip()
        due_date = request.form.get("due_date", "").strip()

        if kind not in {"task", "test", "quest"}:
            kind = "task"
        if not title or not group_id or not item_id:
            flash("Нужно указать группу, материал и название назначения.", "warning")
            return render_template(
                "create_assignment.html",
                groups=groups,
                tasks=visible_tasks,
                tests=visible_tests,
                quests=visible_quests,
                selected_group_id=group_id,
                **template_context(),
            )

        target_group = next((group for group in groups if group.get("id") == group_id), None)
        if not target_group:
            flash("Выбранная группа недоступна.", "warning")
            return render_template(
                "create_assignment.html",
                groups=groups,
                tasks=visible_tasks,
                tests=visible_tests,
                quests=visible_quests,
                selected_group_id=group_id,
                **template_context(),
            )

        assignment_id = save_assignment_record(
            {
                "title": title,
                "description": description,
                "kind": kind,
                "item_id": item_id,
                "group_id": group_id,
                "assigned_by": session["user"],
                "due_date": due_date,
                "created_at": now_iso(),
            }
        )
        flash("Материал назначен группе.", "success")
        return redirect(url_for("teacher_group_detail", group_id=group_id, assignment_id=assignment_id))

    selected_group_id = request.args.get("group_id", "").strip()
    return render_template(
        "create_assignment.html",
        groups=groups,
        tasks=visible_tasks,
        tests=visible_tests,
        quests=visible_quests,
        selected_group_id=selected_group_id,
        **template_context(),
    )


@app.route("/teacher/students")
@login_required
@roles_required("teacher", "admin")
def teacher_students():
    stats = build_teacher_stats()
    return render_template("teacher_students.html", students=stats["students"], **template_context())


@app.route("/teacher/students/<username>")
@login_required
@roles_required("teacher", "admin")
def teacher_student_detail(username: str):
    normalized_username = normalize_username(username)
    users = load_users()
    student = users.get(normalized_username)
    if not student or student.get("role") != "student":
        flash("Профиль студента не найден.", "warning")
        return redirect(url_for("teacher_students"))
    review_data = build_student_review(normalized_username)
    return render_template("teacher_student_detail.html", review=review_data, **template_context())


@app.route("/teacher/students/<username>/review/<result_id>", methods=["POST"])
@login_required
@roles_required("teacher", "admin")
def teacher_review_result(username: str, result_id: str):
    normalized_username = normalize_username(username)
    results = load_results()
    items = results.get(normalized_username, [])
    target = next((item for item in items if item.get("result_id") == result_id), None)
    if not target:
        flash("Работа не найдена.", "warning")
        return redirect(url_for("teacher_student_detail", username=normalized_username))
    if target.get("kind") != "task":
        flash("Проверка доступна только для решений задач.", "warning")
        return redirect(url_for("teacher_student_detail", username=normalized_username))

    status = request.form.get("status", "reviewed").strip()
    if status not in {"pending", "reviewed", "needs_revision"}:
        status = "reviewed"
    comment = request.form.get("comment", "").strip()
    rubric = rubric_from_payload({field: request.form.get(field, 0) for field, _label in REVIEW_CRITERIA})
    target["teacher_review"] = {
        "status": status,
        "comment": comment,
        "score": str(rubric["total"]),
        "rubric": rubric,
        "reviewed_by": session.get("user", ""),
        "reviewed_at": now_iso(),
    }
    write_json(RESULTS_PATH, results)
    flash("Проверка сохранена.", "success")
    return redirect(url_for("teacher_student_detail", username=normalized_username))


@app.route("/teacher/profiles/new", methods=["GET", "POST"])
@login_required
@roles_required("teacher", "admin")
def teacher_create_profile():
    creator_role = session.get("role")
    allowed_roles = allowed_roles_for_creator(creator_role)
    role_labels = {role: ROLE_LABELS.get(role, role) for role in allowed_roles}

    if request.method == "POST":
        username = normalize_username(request.form.get("username", ""))
        password = request.form.get("password", "").strip()
        password_confirm = request.form.get("password_confirm", "").strip()
        name = request.form.get("name", "").strip() or username
        selected_role = request.form.get("role", allowed_roles[0] if allowed_roles else "student").strip()
        role = selected_role if selected_role in allowed_roles else (allowed_roles[0] if allowed_roles else "student")

        if not username or not password:
            flash("Укажите логин и пароль для нового профиля.", "warning")
            return render_template("create_profile.html", role_labels=role_labels, **template_context())

        if not re.fullmatch(r"[a-z0-9_.-]{3,32}", username):
            flash("Логин должен быть длиной 3-32 символа и содержать только латинские буквы, цифры, точку, дефис или нижнее подчеркивание.", "warning")
            return render_template("create_profile.html", role_labels=role_labels, **template_context())

        if password != password_confirm:
            flash("Подтверждение пароля не совпадает.", "warning")
            return render_template("create_profile.html", role_labels=role_labels, **template_context())

        password_error = validate_password_strength(password)
        if password_error:
            flash(password_error, "warning")
            return render_template("create_profile.html", role_labels=role_labels, **template_context())

        users = load_users()
        if username in users:
            flash("Пользователь с таким логином уже существует.", "danger")
            return render_template("create_profile.html", role_labels=role_labels, **template_context())

        users[username] = {
            "password": hash_password(password),
            "name": name,
            "role": role,
            "registered_at": now_iso(),
        }
        write_json(USERS_PATH, users)
        flash(f"Профиль '{username}' создан.", "success")
        return redirect(url_for("teacher_students"))

    return render_template("create_profile.html", role_labels=role_labels, **template_context())


@app.route("/crime_analysis")
def crime_analysis_list():
    crimes = list(load_crimes().values())
    query = request.args.get("q", "").strip()
    category_filter = request.args.get("category", "").strip()

    categories = sorted({crime.get("category", "") for crime in crimes if crime.get("category")})

    if query:
        normalized_query = normalize_text(query)
        crimes = [
            crime
            for crime in crimes
            if normalized_query in normalize_text(
                " ".join(
                    [
                        crime.get("number", ""),
                        crime.get("title", ""),
                        crime.get("text", ""),
                        crime.get("category", ""),
                        " ".join(crime.get("clauses", [])),
                    ]
                )
            )
        ]

    if category_filter:
        crimes = [crime for crime in crimes if crime.get("category", "") == category_filter]

    return render_template(
        "crime_analysis_list.html",
        crimes=crimes,
        query=query,
        categories=categories,
        selected_category=category_filter,
        **template_context(),
    )


@app.route("/crime_analysis/<crime_id>")
def crime_analysis(crime_id: str):
    crimes = load_crimes()
    crime = crimes.get(str(crime_id))
    if not crime:
        flash("Разбор по этой статье не найден.", "danger")
        return redirect(url_for("crime_analysis_list"))
    crime["practice_cases"] = practice_cases_for_article(str(crime.get("number", crime_id)), limit=8)
    return render_template("crime_analysis.html", crime=crime, **template_context())


if __name__ == "__main__":
    debug_enabled = os.getenv("FLASK_DEBUG", "0") == "1"
    app.run(debug=debug_enabled, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
