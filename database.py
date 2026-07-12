from __future__ import annotations

import json
import sqlite3
from pathlib import Path
from typing import Any


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DB_PATH = BASE_DIR / "criminal_law.db"


def _connect() -> sqlite3.Connection:
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    return connection


def _json_dumps(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False)


def _json_loads(value: Any, default: Any) -> Any:
    if value in (None, ""):
        return default
    try:
        return json.loads(value)
    except (TypeError, json.JSONDecodeError):
        return default


def _read_json_file(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    try:
        raw = path.read_text(encoding="utf-8").strip()
        if not raw:
            return default
        return json.loads(raw)
    except (OSError, json.JSONDecodeError):
        return default


def init_db() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    with _connect() as conn:
        conn.executescript(
            """
            PRAGMA foreign_keys = ON;

            CREATE TABLE IF NOT EXISTS users (
                username TEXT PRIMARY KEY,
                password TEXT NOT NULL,
                role TEXT NOT NULL,
                name TEXT NOT NULL,
                registered_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS topics (
                slug TEXT PRIMARY KEY,
                title TEXT NOT NULL,
                summary TEXT NOT NULL,
                keywords_json TEXT NOT NULL,
                focus_articles_json TEXT NOT NULL,
                plenum_ids_json TEXT NOT NULL,
                common_errors_json TEXT NOT NULL,
                exam_tips_json TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS plenums (
                id TEXT PRIMARY KEY,
                title TEXT NOT NULL,
                theme TEXT NOT NULL,
                summary TEXT NOT NULL,
                positions_json TEXT NOT NULL,
                source_url TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS crimes (
                article_number TEXT PRIMARY KEY,
                payload_json TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS uk_articles (
                number TEXT PRIMARY KEY,
                title TEXT NOT NULL,
                text TEXT NOT NULL,
                parts_json TEXT NOT NULL,
                notes TEXT,
                section_name TEXT,
                composition_json TEXT NOT NULL,
                source_url TEXT
            );

            CREATE TABLE IF NOT EXISTS tasks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                level TEXT NOT NULL,
                level_name TEXT NOT NULL,
                theme_key TEXT NOT NULL,
                theme TEXT NOT NULL,
                title TEXT NOT NULL,
                text TEXT NOT NULL,
                questions_json TEXT NOT NULL,
                references_json TEXT NOT NULL,
                hint TEXT NOT NULL,
                author TEXT NOT NULL,
                visibility TEXT NOT NULL,
                status TEXT NOT NULL,
                source TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS tests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                description TEXT NOT NULL,
                topic TEXT NOT NULL,
                questions_json TEXT NOT NULL,
                created_by TEXT NOT NULL,
                visibility TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS results (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL,
                kind TEXT NOT NULL,
                task_id INTEGER,
                test_id INTEGER,
                task_title TEXT,
                test_name TEXT,
                theme TEXT,
                topic TEXT,
                score INTEGER NOT NULL,
                passed INTEGER,
                all_correct INTEGER,
                correct_count INTEGER,
                total_questions INTEGER,
                details_json TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            """
        )


def bootstrap_database(seed: dict[str, Any]) -> None:
    init_db()

    if not get_users():
        import_users(seed["users"])
    if not get_topics():
        import_topics(seed["topics"])
    if not get_plenums():
        import_plenums(seed["plenums"])
    if not get_crimes():
        import_crimes(seed["crimes"])
    if not get_uk_articles():
        import_uk_articles(seed["uk_articles"])
    if not get_tasks():
        import_tasks(_load_legacy_tasks(seed["tasks"]))
    if not get_tests():
        import_tests(_load_legacy_tests(seed["tests"]))
    if not get_results():
        import_results(_load_legacy_results())


def _load_legacy_tasks(default_tasks: dict[str, Any]) -> list[dict[str, Any]]:
    seed_values = [dict(item) for item in default_tasks.values()]
    legacy = _read_json_file(DATA_DIR / "tasks.json", {})
    legacy_values = list(legacy.values()) if isinstance(legacy, dict) else list(legacy or [])
    if not legacy_values:
        return seed_values

    existing_ids = {item.get("id") for item in seed_values}
    next_id = max([item.get("id", 0) for item in seed_values] + [0]) + 1
    merged = list(seed_values)
    for item in legacy_values:
        current = dict(item)
        if current.get("id") in existing_ids:
            current["id"] = next_id
            next_id += 1
        merged.append(current)
    return merged


def _load_legacy_tests(default_tests: dict[str, Any]) -> list[dict[str, Any]]:
    tests_path = DATA_DIR / "tests.json"
    legacy_path = DATA_DIR / "test.json"
    seed_values = [dict(item) for item in default_tests.values()]
    if tests_path.exists():
        payload = _read_json_file(tests_path, {})
    else:
        payload = _read_json_file(legacy_path, {})
    values = list(payload.values()) if isinstance(payload, dict) else list(payload or [])
    if not values:
        return seed_values

    existing_ids = {item.get("id") for item in seed_values}
    next_id = max([item.get("id", 0) for item in seed_values] + [0]) + 1
    merged = list(seed_values)
    for item in values:
        current = dict(item)
        if current.get("id") in existing_ids:
            current["id"] = next_id
            next_id += 1
        merged.append(current)
    return merged


def _load_legacy_results() -> list[dict[str, Any]]:
    payload = _read_json_file(DATA_DIR / "results.json", {})
    rows = []
    if isinstance(payload, dict):
        for username, items in payload.items():
            for item in items:
                row = dict(item)
                row["username"] = username
                rows.append(row)
    return rows


def import_users(users: dict[str, dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            "INSERT OR REPLACE INTO users (username, password, role, name, registered_at) VALUES (?, ?, ?, ?, ?)",
            [
                (
                    username,
                    payload.get("password", ""),
                    payload.get("role", "student"),
                    payload.get("name", username),
                    payload.get("registered_at", ""),
                )
                for username, payload in users.items()
            ],
        )


def import_topics(topics: dict[str, dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            """
            INSERT OR REPLACE INTO topics
            (slug, title, summary, keywords_json, focus_articles_json, plenum_ids_json, common_errors_json, exam_tips_json)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    slug,
                    payload.get("title", ""),
                    payload.get("summary", ""),
                    _json_dumps(payload.get("keywords", [])),
                    _json_dumps(payload.get("focus_articles", [])),
                    _json_dumps(payload.get("plenum_ids", [])),
                    _json_dumps(payload.get("common_errors", [])),
                    _json_dumps(payload.get("exam_tips", [])),
                )
                for slug, payload in topics.items()
            ],
        )


def import_plenums(plenums: dict[str, dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            "INSERT OR REPLACE INTO plenums (id, title, theme, summary, positions_json, source_url) VALUES (?, ?, ?, ?, ?, ?)",
            [
                (
                    slug,
                    payload.get("title", ""),
                    payload.get("theme", ""),
                    payload.get("summary", ""),
                    _json_dumps(payload.get("positions", [])),
                    payload.get("source_url", ""),
                )
                for slug, payload in plenums.items()
            ],
        )


def import_crimes(crimes: dict[str, dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            "INSERT OR REPLACE INTO crimes (article_number, payload_json) VALUES (?, ?)",
            [(str(number), _json_dumps(payload)) for number, payload in crimes.items()],
        )


def import_uk_articles(articles: dict[str, dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            """
            INSERT OR REPLACE INTO uk_articles
            (number, title, text, parts_json, notes, section_name, composition_json, source_url)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    str(number),
                    payload.get("title", ""),
                    payload.get("text", ""),
                    _json_dumps(payload.get("parts", [])),
                    payload.get("notes", ""),
                    payload.get("section", ""),
                    _json_dumps(payload.get("composition", {})),
                    payload.get("source_url", ""),
                )
                for number, payload in articles.items()
            ],
        )


def import_tasks(tasks: list[dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            """
            INSERT INTO tasks
            (id, level, level_name, theme_key, theme, title, text, questions_json, references_json, hint, author, visibility, status, source, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    task.get("id"),
                    task.get("level", "easy"),
                    task.get("level_name", "Базовый"),
                    task.get("theme_key", "property"),
                    task.get("theme", ""),
                    task.get("title", ""),
                    task.get("text", ""),
                    _json_dumps(task.get("questions", [])),
                    _json_dumps(task.get("references", [])),
                    task.get("hint", ""),
                    task.get("author", "system"),
                    task.get("visibility", "public"),
                    task.get("status", "published"),
                    task.get("source", "manual"),
                    task.get("created_at", ""),
                )
                for task in tasks
            ],
        )


def import_tests(tests: list[dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            """
            INSERT INTO tests
            (id, name, description, topic, questions_json, created_by, visibility, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    test.get("id"),
                    test.get("name", ""),
                    test.get("description", ""),
                    test.get("topic", ""),
                    _json_dumps(test.get("questions", [])),
                    test.get("created_by", "system"),
                    test.get("visibility", "public"),
                    test.get("created_at", ""),
                )
                for test in tests
            ],
        )


def import_results(results: list[dict[str, Any]]) -> None:
    with _connect() as conn:
        conn.executemany(
            """
            INSERT INTO results
            (username, kind, task_id, test_id, task_title, test_name, theme, topic, score, passed, all_correct, correct_count, total_questions, details_json, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    item.get("username", ""),
                    item.get("kind", "test" if item.get("test_id") is not None else "task"),
                    item.get("task_id"),
                    item.get("test_id"),
                    item.get("task_title"),
                    item.get("test_name"),
                    item.get("theme"),
                    item.get("topic"),
                    item.get("score", 0),
                    1 if item.get("passed") else 0 if item.get("passed") is not None else None,
                    1 if item.get("all_correct") else 0 if item.get("all_correct") is not None else None,
                    item.get("correct_count"),
                    item.get("total_questions"),
                    _json_dumps(item.get("details", [])),
                    item.get("date", ""),
                )
                for item in results
                if item.get("username")
            ],
        )


def get_users() -> dict[str, dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT username, password, role, name, registered_at FROM users ORDER BY username").fetchall()
    return {
        row["username"]: {
            "password": row["password"],
            "role": row["role"],
            "name": row["name"],
            "registered_at": row["registered_at"],
        }
        for row in rows
    }


def create_user(username: str, password: str, role: str, name: str, registered_at: str) -> None:
    with _connect() as conn:
        conn.execute(
            "INSERT INTO users (username, password, role, name, registered_at) VALUES (?, ?, ?, ?, ?)",
            (username, password, role, name, registered_at),
        )


def get_topics() -> dict[str, dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT * FROM topics ORDER BY title").fetchall()
    return {
        row["slug"]: {
            "title": row["title"],
            "summary": row["summary"],
            "keywords": _json_loads(row["keywords_json"], []),
            "focus_articles": _json_loads(row["focus_articles_json"], []),
            "plenum_ids": _json_loads(row["plenum_ids_json"], []),
            "common_errors": _json_loads(row["common_errors_json"], []),
            "exam_tips": _json_loads(row["exam_tips_json"], []),
        }
        for row in rows
    }


def get_plenums() -> dict[str, dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT * FROM plenums ORDER BY title").fetchall()
    return {
        row["id"]: {
            "id": row["id"],
            "title": row["title"],
            "theme": row["theme"],
            "summary": row["summary"],
            "positions": _json_loads(row["positions_json"], []),
            "source_url": row["source_url"],
        }
        for row in rows
    }


def get_crimes() -> dict[str, dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT article_number, payload_json FROM crimes ORDER BY CAST(article_number AS INTEGER)").fetchall()
    return {row["article_number"]: _json_loads(row["payload_json"], {}) for row in rows}


def get_uk_articles() -> dict[str, dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT * FROM uk_articles ORDER BY CAST(number AS INTEGER)").fetchall()
    return {
        row["number"]: {
            "number": row["number"],
            "title": row["title"],
            "text": row["text"],
            "parts": _json_loads(row["parts_json"], []),
            "notes": row["notes"],
            "section": row["section_name"],
            "composition": _json_loads(row["composition_json"], {}),
            "source_url": row["source_url"],
        }
        for row in rows
    }


def get_tasks() -> dict[str, dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT * FROM tasks ORDER BY datetime(created_at) DESC, id DESC").fetchall()
    return {
        str(row["id"]): {
            "id": row["id"],
            "level": row["level"],
            "level_name": row["level_name"],
            "theme_key": row["theme_key"],
            "theme": row["theme"],
            "title": row["title"],
            "text": row["text"],
            "questions": _json_loads(row["questions_json"], []),
            "references": _json_loads(row["references_json"], []),
            "hint": row["hint"],
            "author": row["author"],
            "visibility": row["visibility"],
            "status": row["status"],
            "source": row["source"],
            "created_at": row["created_at"],
        }
        for row in rows
    }


def create_task(task: dict[str, Any]) -> int:
    with _connect() as conn:
        cursor = conn.execute(
            """
            INSERT INTO tasks
            (level, level_name, theme_key, theme, title, text, questions_json, references_json, hint, author, visibility, status, source, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                task.get("level", "easy"),
                task.get("level_name", "Базовый"),
                task.get("theme_key", "property"),
                task.get("theme", ""),
                task.get("title", ""),
                task.get("text", ""),
                _json_dumps(task.get("questions", [])),
                _json_dumps(task.get("references", [])),
                task.get("hint", ""),
                task.get("author", "system"),
                task.get("visibility", "public"),
                task.get("status", "published"),
                task.get("source", "manual"),
                task.get("created_at", ""),
            ),
        )
        return int(cursor.lastrowid)


def get_tests() -> dict[str, dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT * FROM tests ORDER BY datetime(created_at) DESC, id DESC").fetchall()
    return {
        str(row["id"]): {
            "id": row["id"],
            "name": row["name"],
            "description": row["description"],
            "topic": row["topic"],
            "questions": _json_loads(row["questions_json"], []),
            "created_by": row["created_by"],
            "visibility": row["visibility"],
            "created_at": row["created_at"],
        }
        for row in rows
    }


def create_test(test: dict[str, Any]) -> int:
    with _connect() as conn:
        cursor = conn.execute(
            """
            INSERT INTO tests
            (name, description, topic, questions_json, created_by, visibility, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                test.get("name", ""),
                test.get("description", ""),
                test.get("topic", ""),
                _json_dumps(test.get("questions", [])),
                test.get("created_by", "system"),
                test.get("visibility", "public"),
                test.get("created_at", ""),
            ),
        )
        return int(cursor.lastrowid)


def get_results(username: str | None = None) -> dict[str, list[dict[str, Any]]]:
    query = "SELECT * FROM results"
    params: tuple[Any, ...] = ()
    if username:
        query += " WHERE username = ?"
        params = (username,)
    query += " ORDER BY datetime(created_at) DESC, id DESC"

    with _connect() as conn:
        rows = conn.execute(query, params).fetchall()

    data: dict[str, list[dict[str, Any]]] = {}
    for row in rows:
        item = {
            "id": row["id"],
            "kind": row["kind"],
            "task_id": row["task_id"],
            "test_id": row["test_id"],
            "task_title": row["task_title"],
            "test_name": row["test_name"],
            "theme": row["theme"],
            "topic": row["topic"],
            "score": row["score"],
            "passed": bool(row["passed"]) if row["passed"] is not None else None,
            "all_correct": bool(row["all_correct"]) if row["all_correct"] is not None else None,
            "correct_count": row["correct_count"],
            "total_questions": row["total_questions"],
            "details": _json_loads(row["details_json"], []),
            "date": row["created_at"],
        }
        data.setdefault(row["username"], []).append(item)
    return data


def append_result(payload: dict[str, Any]) -> None:
    with _connect() as conn:
        conn.execute(
            """
            INSERT INTO results
            (username, kind, task_id, test_id, task_title, test_name, theme, topic, score, passed, all_correct, correct_count, total_questions, details_json, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                payload.get("username", ""),
                payload.get("kind", "task"),
                payload.get("task_id"),
                payload.get("test_id"),
                payload.get("task_title"),
                payload.get("test_name"),
                payload.get("theme"),
                payload.get("topic"),
                payload.get("score", 0),
                1 if payload.get("passed") else 0 if payload.get("passed") is not None else None,
                1 if payload.get("all_correct") else 0 if payload.get("all_correct") is not None else None,
                payload.get("correct_count"),
                payload.get("total_questions"),
                _json_dumps(payload.get("details", [])),
                payload.get("date", ""),
            ),
        )
