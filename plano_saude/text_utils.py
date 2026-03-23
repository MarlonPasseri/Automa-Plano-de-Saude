from __future__ import annotations

import datetime as dt
import re
import unicodedata
from typing import Callable

from openpyxl.utils.datetime import from_excel

STOPWORDS = {
    "DA",
    "DE",
    "DO",
    "DAS",
    "DOS",
    "E",
    "DI",
    "DU",
    "DEL",
    "LA",
    "LE",
    "VON",
    "VAN",
    "FILHO",
    "JUNIOR",
}

COMPETENCE_MM_YYYY_RE = re.compile(r"(\d{2}/\d{4})")


def strip_accents(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in normalized if not unicodedata.combining(ch))


def normalize_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def normalize_name(text: str) -> str:
    return normalize_spaces(strip_accents(text or "")).upper()


def name_tokens(text: str) -> tuple[str, ...]:
    tokens = re.findall(r"[A-Z0-9]+", normalize_name(text))
    return tuple(token for token in tokens if len(token) > 1 and token not in STOPWORDS)


def parse_money(raw: str) -> float:
    return float(raw.replace(".", "").replace(",", "."))


def month_from_mm_yyyy(raw: str) -> dt.date:
    month, year = raw.split("/")
    return dt.date(int(year), int(month), 1)


def month_from_range(raw: str) -> dt.date:
    day, month, year = raw.split("/")
    return dt.date(int(year), int(month), 1)


def month_key(value: dt.date) -> tuple[int, int]:
    return value.year, value.month


def normalize_for_matching(text: str) -> str:
    return normalize_name(text)


def emit_log(logger: Callable[[str], None] | None, message: str) -> None:
    if logger is not None:
        logger(message)


def excel_month(value: object) -> dt.date | None:
    if value is None:
        return None
    if isinstance(value, dt.datetime):
        return dt.date(value.year, value.month, 1)
    if isinstance(value, dt.date):
        return dt.date(value.year, value.month, 1)
    if isinstance(value, (int, float)):
        converted = from_excel(value)
        if isinstance(converted, dt.datetime):
            return dt.date(converted.year, converted.month, 1)
        if isinstance(converted, dt.date):
            return dt.date(converted.year, converted.month, 1)
    if isinstance(value, str):
        value = value.strip()
        mm_yyyy = COMPETENCE_MM_YYYY_RE.fullmatch(value)
        if mm_yyyy:
            return month_from_mm_yyyy(mm_yyyy.group(1))
        full_date = re.fullmatch(r"\d{2}/\d{2}/\d{4}", value)
        if full_date:
            return month_from_range(value)
    return None
