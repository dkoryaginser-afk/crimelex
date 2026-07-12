from __future__ import annotations

import html
import json
import re
import ssl
import urllib.request
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
ROOT_UK_PATH = BASE_DIR / "uk_rf_full.json"
DATA_UK_PATH = DATA_DIR / "uk_rf_full.json"
PLENUMS_PATH = DATA_DIR / "plenums.json"


def read_json(path: Path) -> dict:
    if not path.exists():
        return {}
    raw = path.read_text(encoding="utf-8").strip()
    return json.loads(raw) if raw else {}


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def compact_text(value: str) -> str:
    value = str(value or "").replace("\xa0", " ")
    lines = [re.sub(r"\s+", " ", chunk).strip() for chunk in value.splitlines()]
    return " ".join(chunk for chunk in lines if chunk).strip()


def compact_paragraphs(values: list[str]) -> list[str]:
    paragraphs = []
    for value in values or []:
        text = compact_text(value)
        if text and text not in paragraphs:
            paragraphs.append(text)
    return paragraphs


def normalize_article(number: str, payload: dict) -> dict:
    number = str(number)
    title = compact_text(payload.get("title", ""))
    title = re.sub(r"^_?\d+(?:\.\d+)?\.?\s*", "", title).strip(" -")
    section = compact_text(payload.get("section", "")) or ("Общая часть" if int(number.split(".")[0]) <= 104 else "Особенная часть")
    return {
        "number": number,
        "title": title or f"Статья {number}",
        "text": compact_text(payload.get("text", "")),
        "parts": compact_paragraphs(payload.get("parts", [])),
        "notes": compact_text(payload.get("notes", "")),
        "section": section,
        "composition": payload.get("composition", {}),
        "source_url": "https://pravo.gov.ru/proxy/ips/?docbody=&nd=102041891",
    }


def extract_preformatted_text(source: str) -> list[str]:
    match = re.search(r'<div class="vs-content vs-text">\s*<pre>(.*?)</pre>', source, re.S)
    if not match:
        return []
    raw = html.unescape(match.group(1)).replace("\r", "")
    blocks = [compact_text(block) for block in re.split(r"\n\s*\n", raw)]
    return [block for block in blocks if block]


def extract_paragraph_text(source: str) -> list[str]:
    match = re.search(r'<div class="vs-text">(.*?)</div>\s*</div>', source, re.S)
    if not match:
        return []
    block = match.group(1)
    paragraphs = re.findall(r"<p[^>]*>(.*?)</p>", block, re.S)
    cleaned = []
    for paragraph in paragraphs:
        text = re.sub(r"<[^>]+>", " ", paragraph)
        text = html.unescape(text)
        text = compact_text(text)
        if text:
            cleaned.append(text)
    return cleaned


def fetch_text(url: str) -> str:
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0",
            "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
        },
    )
    context = ssl.create_default_context()
    with urllib.request.urlopen(request, context=context, timeout=30) as response:
        return response.read().decode("utf-8", errors="replace")


def enrich_plenum(plenum_id: str, payload: dict) -> dict:
    source_url = payload.get("source_url", "")
    paragraphs = compact_paragraphs(payload.get("paragraphs", []))
    full_text = compact_text(payload.get("full_text", ""))

    if source_url:
        try:
            source = fetch_text(source_url)
            extracted = extract_preformatted_text(source) or extract_paragraph_text(source)
            if extracted:
                paragraphs = extracted
                full_text = "\n\n".join(extracted)
        except Exception:
            pass

    return {
        "id": payload.get("id", plenum_id),
        "title": compact_text(payload.get("title", "")),
        "theme": compact_text(payload.get("theme", "")),
        "summary": compact_text(payload.get("summary", "")),
        "positions": compact_paragraphs(payload.get("positions", [])),
        "paragraphs": paragraphs,
        "full_text": full_text,
        "source_url": source_url,
    }


def sync_uk() -> None:
    source = read_json(ROOT_UK_PATH)
    if not source:
        return
    normalized = {str(number): normalize_article(str(number), payload) for number, payload in source.items()}
    write_json(DATA_UK_PATH, normalized)


def sync_plenums() -> None:
    plenums = read_json(PLENUMS_PATH)
    if not plenums:
        return
    enriched = {str(plenum_id): enrich_plenum(str(plenum_id), payload) for plenum_id, payload in plenums.items()}
    write_json(PLENUMS_PATH, enriched)


if __name__ == "__main__":
    sync_uk()
    sync_plenums()
    print("Legal data synchronized.")
