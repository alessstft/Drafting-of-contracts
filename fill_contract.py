#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Автозаполнение шаблона договора для физического лица.

Источники данных:
  * шаблон договора .docx (жёлтым выделены изменяемые поля, бирюзовым — программа);
  * коммерческое предложение .docx (каталог всех программ и их стоимость);
  * заявка «Приложение ОТ» .xlsx (данные слушателей).

Пример:
  python fill_contract.py \
      --template "Договор ... ШАБЛОН.docx" \
      --programs "КП.docx" \
      --listeners "ОТ Приложение ... ШАБЛОН.xlsx" \
      --outdir output
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Iterable, Optional

import docx
from docx.oxml.ns import qn

try:
    import openpyxl
except ImportError as exc:  # pragma: no cover
    raise SystemExit("Не установлен openpyxl. Выполните: pip install -r requirements.txt") from exc


# ---------------------------------------------------------------------------
# Константы
# ---------------------------------------------------------------------------

MONTHS_GENITIVE = [
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
]

KNOWN_LABELS = (
    "Заказчик:", "Серия и номер:", "Кем выдан:", "Дата выдачи:",
    "Код подразделения", "СНИЛС", "Дата рождения:",
)


class ContractFillError(RuntimeError):
    """Ошибка заполнения договора."""


@dataclass
class Program:
    number: str
    short_name: str
    full_name: str
    price: Decimal


@dataclass
class PassportData:
    series: str
    number: str
    issued_by: str
    issue_date: str
    department_code: str

    @property
    def series_and_number(self) -> str:
        return f"серия {self.series} № {self.number}"


@dataclass
class Listener:
    row_number: int
    full_name: str
    birth_date: str
    snils: str
    position: str
    program_raw: str
    knowledge_check_date: str
    passport: PassportData
    email: str
    organization: str = ""
    organization_inn: str = ""

    @property
    def fio_parts(self) -> list[str]:
        return self.full_name.split()


# ---------------------------------------------------------------------------
# Русский язык: склонение ФИО, числительные прописью
# ---------------------------------------------------------------------------

_FEMALE_NAME_EXCEPTIONS = {
    "любовь": "любови",
    "нинель": "нинели",
    "рахиль": "рахили",
    "ассоль": "ассоли",
}
_MALE_NAME_EXCEPTIONS = {
    "павел": "павла",
    "пётр": "петра",
    "петр": "петра",
    "лев": "льва",
    "пётр": "петра",
}


def _detect_gender(surname: str, name: str, patronymic: str) -> str:
    p = patronymic.lower()
    if p.endswith(("вна", "ична", "инична")):
        return "female"
    if p.endswith(("вич", "ич")):
        return "male"
    sl = surname.lower()
    if sl.endswith(("ова", "ева", "ёва", "ина", "ына", "ая", "яя")):
        return "female"
    if sl.endswith(("ов", "ев", "ёв", "ин", "ын", "ий", "ый", "ой")):
        return "male"
    if name.lower() in _MALE_NAME_EXCEPTIONS:
        return "male"
    if name.lower() in _FEMALE_NAME_EXCEPTIONS:
        return "female"
    if name.lower().endswith(("а", "я")):
        # Никита, Илья, Кузьма, Фома, Данила, Савва — мужские имена
        if name.lower() in {"никита", "илья", "кузьма", "фома", "данила", "савва", "лука", "никита"}:
            return "male"
        return "female"
    return "male"


def _decline_name(name: str, gender: str) -> str:
    low = name.lower()
    if gender == "female":
        if low in _FEMALE_NAME_EXCEPTIONS:
            res = _FEMALE_NAME_EXCEPTIONS[low]
            return res.capitalize() if name[:1].isupper() else res
        if low.endswith("ия"):
            res = name[:-1] + "и"
        elif low.endswith("я"):
            res = name[:-1] + "и"
        elif low.endswith("а"):
            base = name[:-1]
            last = base[-1].lower() if base else ""
            res = base + ("и" if last in "гкхжчшщ" else "ы")
        else:
            # женские имена на согласный/ь (Любовь, Юдифь) — как правило, на -и
            res = name + ("и" if low.endswith("ь") else "и")
            if low.endswith("ь"):
                res = name[:-1] + "и"
        return res

    # male
    if low in _MALE_NAME_EXCEPTIONS:
        res = _MALE_NAME_EXCEPTIONS[low]
        return res.capitalize() if name[:1].isupper() else res
    if low.endswith("й"):
        return name[:-1] + "я"
    if low.endswith("ь"):
        return name[:-1] + "я"
    if low.endswith("а"):
        base = name[:-1]
        last = base[-1].lower() if base else ""
        return base + ("и" if last in "гкхжчшщ" else "ы")
    if low.endswith("я"):
        return name[:-1] + "и"
    return name + "а"


def _decline_surname(surname: str, gender: str) -> str:
    low = surname.lower()
    if gender == "female":
        if low.endswith(("ова", "ева", "ёва", "ина", "ына")):
            return surname[:-1] + "ой"
        if low.endswith("ая"):
            return surname[:-2] + "ой"
        if low.endswith("яя"):
            return surname[:-2] + "ей"
        if low.endswith("а"):
            base = surname[:-1]
            last = base[-1].lower() if base else ""
            return base + ("и" if last in "гкхжчшщ" else "ы")
        if low.endswith("я"):
            return surname[:-1] + "и"
        # женские фамилии на согласный, -й, -ь, -о, -е, -у, -ю, -ых/-их не склоняются
        return surname

    # male
    if low.endswith(("ых", "их")):
        return surname
    if low.endswith(("ий", "ый", "ой")):
        return surname[:-2] + "ого"
    if low.endswith("й"):
        return surname[:-1] + "я"
    if low.endswith(("а", "я")):
        base = surname[:-1]
        if low.endswith("я"):
            return base + "и"
        last = base[-1].lower() if base else ""
        return base + ("и" if last in "гкхжчшщ" else "ы")
    if low.endswith("ь"):
        return surname[:-1] + "я"
    if low[-1:].isalpha() and low[-1] not in "аеёиоуыэюя":
        return surname + "а"
    # -о, -е, -у, -ю, -и и т.п. — не склоняются
    return surname


def _decline_patronymic(patronymic: str, gender: str) -> str:
    if not patronymic:
        return ""
    low = patronymic.lower()
    if gender == "female":
        if low.endswith("на"):
            return patronymic[:-1] + "ы"
        if low.endswith("а"):
            return patronymic[:-1] + "ы"
        return patronymic
    if low.endswith("ич"):
        return patronymic + "а"
    if low.endswith("а"):
        return patronymic[:-1] + "ы"
    return patronymic + "а" if low[-1:].isalpha() and low[-1] not in "аеёиоуыэюя" else patronymic


def split_fio(full_name: str) -> tuple[str, str, str]:
    parts = full_name.strip().split()
    if len(parts) == 0:
        raise ContractFillError("Пустая ФИО слушателя")
    surname = parts[0]
    name = parts[1] if len(parts) > 1 else ""
    patronymic = " ".join(parts[2:]) if len(parts) > 2 else ""
    return surname, name, patronymic


def fio_genitive(full_name: str) -> str:
    surname, name, patronymic = split_fio(full_name)
    gender = _detect_gender(surname, name, patronymic)
    res = [_decline_surname(surname, gender)]
    if name:
        res.append(_decline_name(name, gender))
    if patronymic:
        res.append(_decline_patronymic(patronymic, gender))
    return " ".join(res)


def initials(full_name: str) -> str:
    _, name, patronymic = split_fio(full_name)
    result = ""
    if name:
        result += name[0].upper() + "."
    if patronymic:
        result += patronymic[0].upper() + "."
    return result


def signature_name(full_name: str) -> str:
    surname, _, _ = split_fio(full_name)
    ini = initials(full_name)
    return f"{ini} {surname}".strip()


# --- Числа прописью -------------------------------------------------------

_UNITS_M = ["", "один", "два", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять"]
_UNITS_F = ["", "одна", "две", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять"]
_TEENS = [
    "десять", "одиннадцать", "двенадцать", "тринадцать", "четырнадцать",
    "пятнадцать", "шестнадцать", "семнадцать", "восемнадцать", "девятнадцать",
]
_TENS = [
    "", "", "двадцать", "тридцать", "сорок", "пятьдесят",
    "шестьдесят", "семьдесят", "восемьдесят", "девяносто",
]
_HUNDREDS = [
    "", "сто", "двести", "триста", "четыреста",
    "пятьсот", "шестьсот", "семьсот", "восемьсот", "девятьсот",
]


def _plural(n: int, forms: tuple[str, str, str]) -> str:
    n = abs(n) % 100
    if 11 <= n <= 19:
        return forms[2]
    last = n % 10
    if last == 1:
        return forms[0]
    if 2 <= last <= 4:
        return forms[1]
    return forms[2]


def _triad_to_words(n: int, feminine_units: bool = False) -> list[str]:
    words: list[str] = []
    h = n // 100
    t = (n // 10) % 10
    u = n % 10
    if h:
        words.append(_HUNDREDS[h])
    if t == 1:
        words.append(_TEENS[u])
        return words
    if t > 1:
        words.append(_TENS[t])
    if u:
        words.append((_UNITS_F if feminine_units else _UNITS_M)[u])
    return words


def int_to_russian_words(n: int) -> str:
    if n == 0:
        return "ноль"
    if n < 0:
        return "минус " + int_to_russian_words(-n)

    scales = [
        (1_000_000_000, ("миллиард", "миллиарда", "миллиардов"), False),
        (1_000_000, ("миллион", "миллиона", "миллионов"), False),
        (1_000, ("тысяча", "тысячи", "тысяч"), True),
    ]
    words: list[str] = []
    remainder = n
    for value, forms, feminine in scales:
        count = remainder // value
        if count:
            words.extend(_triad_to_words(count, feminine_units=feminine))
            words.append(_plural(count, forms))
            remainder %= value
    if remainder:
        words.extend(_triad_to_words(remainder, feminine_units=False))
    return " ".join(w for w in words if w)


def _capitalize_first(text: str) -> str:
    return text[:1].upper() + text[1:] if text else text


def amount_to_words(amount: Decimal) -> tuple[str, str, str, str]:
    """Возвращает (целые_рубли, слова_рублей, копейки, слово_копейки)."""
    amount = Decimal(amount).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    rubles = int(amount)
    kopecks = int((amount - rubles) * 100)
    rub_words = _capitalize_first(int_to_russian_words(rubles))
    kop_word = _plural(kopecks, ("копейка", "копейки", "копеек"))
    return str(rubles), rub_words, f"{kopecks:02d}", kop_word


def amount_phrase(amount: Decimal) -> str:
    rubles, words, kop, kop_word = amount_to_words(amount)
    rub_word = _plural(int(rubles), ("рубль", "рубля", "рублей"))
    return f"{rubles} ({words}) {rub_word} {kop} {kop_word}"


def format_money_plain(amount: Decimal) -> str:
    amount = Decimal(amount).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if amount == amount.to_integral_value():
        return str(int(amount))
    return f"{amount:.2f}".replace(".", ",")


# ---------------------------------------------------------------------------
# Чтение КП (программы)
# ---------------------------------------------------------------------------

def _normalize_program_name(value: str) -> str:
    value = value.replace("ё", "е").replace("Ё", "Е").lower()
    value = re.sub(r"^\s*\d+\.\s*", "", value)
    value = value.replace("«", "").replace("»", "").replace('"', "")
    value = re.sub(r"[–—−]", "-", value)
    value = re.sub(r"\s+", " ", value)
    value = value.strip(" .,;")
    return value


def read_programs(programs_docx: Path) -> list[Program]:
    document = docx.Document(str(programs_docx))
    table = None
    for t in document.tables:
        if len(t.columns) < 4:
            continue
        header_text = " ".join(cell.text.strip().lower() for cell in t.rows[0].cells)
        if "наименование программы" in header_text and "стоимост" in header_text:
            table = t
            break
    if table is None:
        raise ContractFillError(f"В файле КП не найдена таблица программ: {programs_docx}")

    programs: list[Program] = []
    for row in table.rows[1:]:
        cells = row.cells
        if len(cells) < 4:
            continue
        number = cells[0].text.strip()
        short_name = " ".join(cells[1].text.split())
        full_name = " ".join(cells[2].text.split())
        price_raw = cells[3].text.strip().replace("\xa0", " ").replace(" ", "")
        if not full_name or not re.search(r"\d", price_raw):
            continue
        price_raw = price_raw.replace(",", ".")
        try:
            price = Decimal(price_raw)
        except Exception as exc:
            raise ContractFillError(f"Не удалось разобрать стоимость программы {full_name!r}: {price_raw!r}") from exc
        programs.append(Program(number=number, short_name=short_name, full_name=full_name, price=price))
    if not programs:
        raise ContractFillError(f"В файле КП не найдено ни одной программы: {programs_docx}")
    return programs


def match_program(programs: list[Program], query: str) -> Program:
    """Находит программу из КП по значению поля заявки."""
    q = _normalize_program_name(query)
    if not q:
        raise ContractFillError("Не выбрана программа")

    def norm(value: str) -> str:
        return _normalize_program_name(value)

    # 1. Точное совпадение с полным или сокращённым названием.
    exact = [p for p in programs if norm(p.full_name) == q or norm(p.short_name) == q]
    if len(exact) == 1:
        return exact[0]

    # 2. Запрос является началом полного названия (например, «... 8ч. (протокол)»
    #    в КП дописано к короткому названию из выпадающего списка).
    starts = [p for p in programs if norm(p.full_name).startswith(q)]
    if len(starts) == 1:
        return starts[0]

    # 3. Полное название из КП начинается с запроса с учётом обрезанного хвоста
    #    или наоборот — запрос содержит полное название.
    contains = [p for p in programs if q in norm(p.full_name) or norm(p.full_name) in q]
    if len(contains) == 1:
        return contains[0]

    # 4. Нечёткое сравнение по словам (на случай небольших расхождений).
    from difflib import SequenceMatcher

    def similarity(a: str, b: str) -> float:
        return SequenceMatcher(None, a, b).ratio()

    scored = sorted(
        ((similarity(q, norm(p.full_name)), p) for p in programs),
        key=lambda x: x[0],
        reverse=True,
    )
    if scored and scored[0][0] >= 0.86:
        if len(scored) == 1 or scored[0][0] - scored[1][0] >= 0.03:
            return scored[0][1]

    candidates = starts or contains
    if not candidates and scored:
        candidates = [p for score, p in scored[:5] if score >= 0.6]
    lines = "\n".join(f"  • {p.full_name} — {format_money_plain(p.price)} руб." for p in candidates[:10])
    if lines:
        raise ContractFillError(
            f"Программа {query!r} не найдена однозначно в КП. Подходящие варианты:\n{lines}\n"
            "Укажите в заявке полное название программы из КП."
        )
    raise ContractFillError(f"Программа {query!r} не найдена в КП")


# ---------------------------------------------------------------------------
# Чтение заявки .xlsx
# ---------------------------------------------------------------------------

def _format_date(value) -> str:
    if value is None or str(value).strip() == "":
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    text = str(value).strip()
    m = re.fullmatch(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:\s+0{1,2}:0{1,2}.*)?", text)
    if m:
        return f"{int(m.group(1)):02d}.{int(m.group(2)):02d}.{m.group(3)}"
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})(?:[ T].*)?", text)
    if m:
        return f"{m.group(3)}.{m.group(2)}.{m.group(1)}"
    return text


def _format_snils(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        digits = str(int(value))
    else:
        text = str(value).strip()
        digits = re.sub(r"\D", "", text)
        if len(digits) != 11:
            return text
    if len(digits) == 11:
        return f"{digits[0:3]}-{digits[3:6]}-{digits[6:9]} {digits[9:11]}"
    return str(value).strip()


def parse_passport(raw: str) -> PassportData:
    text = " ".join(str(raw or "").replace("\xa0", " ").split())
    if not text:
        raise ContractFillError("Не заполнены паспортные данные")

    m_series = re.search(r"сери[яю]\s*[:№]?\s*(\d{4})", text, re.IGNORECASE)
    m_number = re.search(r"№\s*(\d{6})", text)
    if not m_series or not m_number:
        # Запасной вариант: «4021 931039» или «4021 № 931039» без слова «серия».
        m_pair = re.search(r"\b(\d{4})\s*(?:№\s*)?(\d{6})\b", text)
        if m_pair:
            m_series = m_series or m_pair
            m_number = m_number or m_pair
            series = m_series.group(1)
            number = m_number.group(2) if m_number is m_pair else m_number.group(1)
        else:
            series = m_series.group(1) if m_series else ""
            number = m_number.group(1) if m_number else ""
    else:
        series = m_series.group(1)
        number = m_number.group(1)
    if not series or not number:
        raise ContractFillError(f"Не удалось выделить серию и номер паспорта из: {raw!r}")

    m_issue = re.search(r"(?:выдан[а]?)?\s*(\d{1,2}\.\d{1,2}\.\d{4})", text, re.IGNORECASE)
    issue_date = _format_date(m_issue.group(1)) if m_issue else ""

    m_code = re.search(r"код\s+подразделени[я]\s*[:№]?\s*(\d{3}[- ]?\d{3})", text, re.IGNORECASE)
    code = m_code.group(1).replace(" ", "-") if m_code else ""
    if code and "-" not in code and len(code) == 6:
        code = code[:3] + "-" + code[3:]

    # Кем выдан: текст между датой выдачи и «код подразделения».
    issued_by = ""
    if m_issue:
        start = m_issue.end()
        end = m_code.start() if m_code else len(text)
        issued_by = text[start:end].strip(" ,;")
        # Убираем возможные знаки препинания по краям.
        issued_by = issued_by.strip(" ,;.")
    else:
        m_issued = re.search(r"выдан[а]?\s+(.+?)(?=,?\s*код\s+подразделени|$)", text, re.IGNORECASE)
        if m_issued:
            issued_by = m_issued.group(1).strip(" ,;.")
    if not issued_by:
        # Если паспорт записан в формате «выдан ...» без даты — берём остаток после «выдан» до кода.
        m_issued = re.search(r"выдан[а]?\s+(.+?)(?=,?\s*код\s+подразделени|$)", text, re.IGNORECASE)
        if m_issued:
            issued_by = m_issued.group(1).strip(" ,;.")

    return PassportData(
        series=series,
        number=number,
        issued_by=issued_by,
        issue_date=issue_date,
        department_code=code,
    )


def read_listeners(listeners_xlsx: Path, sheet_name: Optional[str] = None) -> list[Listener]:
    wb = openpyxl.load_workbook(str(listeners_xlsx), data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.worksheets[0]

    # Находим строку заголовков: в ней есть «ФИО» и «Дата рождения».
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30)):
        values = [str(c.value).strip().lower() if c.value is not None else "" for c in row]
        if any(v == "фио" for v in values) and any("дата рождения" in v for v in values):
            header_row = row[0].row
            break
    if header_row is None:
        raise ContractFillError(f"В заявке не найдена строка заголовков (ФИО / Дата рождения): {listeners_xlsx}")

    headers: dict[str, int] = {}
    for cell in ws[header_row]:
        if cell.value is None:
            continue
        title = " ".join(str(cell.value).split()).lower()
        headers[title] = cell.column

    def col(*names: str) -> Optional[int]:
        for name in names:
            for title, index in headers.items():
                if title == name or title.startswith(name):
                    return index
        return None

    c_fio = col("фио")
    c_birth = col("дата рождения")
    c_snils = col("снилс")
    c_position = col("должность")
    c_program = col("выберите программу", "программа")
    c_check = col("дата проверки знаний")
    c_passport = col("паспортные данные")
    c_email = col("эл. почта", "электронная почта", "email")
    if not c_fio or not c_program or not c_passport:
        raise ContractFillError("В заявке не найдены обязательные колонки: ФИО, программа, паспортные данные")

    org_name = ""
    org_inn = ""
    for r in range(1, header_row):
        label = str(ws.cell(row=r, column=2).value or "").strip().lower()
        val = ws.cell(row=r, column=3).value
        if "наименование организации" in label and val is not None:
            org_name = str(val).strip()
        if "инн организации" in label and val is not None:
            org_inn = str(val).strip()

    def get(row_idx: int, column_idx: Optional[int]):
        if column_idx is None:
            return None
        return ws.cell(row=row_idx, column=column_idx).value

    listeners: list[Listener] = []
    for r in range(header_row + 1, ws.max_row + 1):
        fio_raw = get(r, c_fio)
        if fio_raw is None or not str(fio_raw).strip():
            continue
        full_name = " ".join(str(fio_raw).split())
        program_raw = get(r, c_program)
        program_raw = "" if program_raw is None else str(program_raw).strip()
        if not program_raw:
            raise ContractFillError(f"Строка {r}: не выбрана программа для {full_name}")
        passport_raw = get(r, c_passport)
        passport = parse_passport(passport_raw)
        listener = Listener(
            row_number=r,
            full_name=full_name,
            birth_date=_format_date(get(r, c_birth)),
            snils=_format_snils(get(r, c_snils)),
            position=str(get(r, c_position) or "").strip(),
            program_raw=program_raw,
            knowledge_check_date=_format_date(get(r, c_check)),
            passport=passport,
            email=str(get(r, c_email) or "").strip(),
            organization=org_name,
            organization_inn=org_inn,
        )
        if not listener.birth_date:
            raise ContractFillError(f"Строка {r}: не заполнена дата рождения")
        if not listener.snils:
            raise ContractFillError(f"Строка {r}: не заполнен СНИЛС")
        listeners.append(listener)

    if not listeners:
        raise ContractFillError(f"В заявке не найдено ни одного заполненного слушателя: {listeners_xlsx}")
    return listeners


# ---------------------------------------------------------------------------
# Работа с .docx: замена текста с сохранением форматирования
# ---------------------------------------------------------------------------

def _iter_paragraphs(container) -> Iterable[docx.text.paragraph.Paragraph]:
    for p in container.paragraphs:
        yield p
    for table in getattr(container, "tables", []):
        for row in table.rows:
            seen = set()
            for cell in row.cells:
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                yield from _iter_paragraphs(cell)


def _run_offsets(paragraph) -> tuple[str, list[tuple[int, int]]]:
    text = ""
    spans: list[tuple[int, int]] = []
    for run in paragraph.runs:
        start = len(text)
        text += run.text
        spans.append((start, len(text)))
    return text, spans


def replace_range(paragraph, start: int, end: int, new_text: str) -> None:
    """Заменяет диапазон символов [start, end) в абзаце.

    Новый текст записывается в первый затронутый run, поэтому оформление
    (шрифт, жирность и т.п.) сохраняется таким же, как у заменяемого фрагмента.
    """
    text, spans = _run_offsets(paragraph)
    if start < 0 or end > len(text) or start > end:
        raise ContractFillError(f"Некорректный диапазон замены {start}:{end} в абзаце {text!r}")

    if start == end:
        # Вставка в позицию start: пишем в run, содержащий позицию.
        target = None
        for idx, (s, e) in enumerate(spans):
            if s <= start <= e:
                target = idx
                break
        if target is None:
            raise ContractFillError("Не найден run для вставки")
        run = paragraph.runs[target]
        local = start - spans[target][0]
        run.text = run.text[:local] + new_text + run.text[local:]
        return

    first_idx = None
    last_idx = None
    for idx, (s, e) in enumerate(spans):
        if first_idx is None and e > start and s < end:
            first_idx = idx
        if e >= start and s < end:
            last_idx = idx
    if first_idx is None or last_idx is None:
        # Пустые run в конце/начале
        raise ContractFillError(f"Не удалось найти runs для диапазона {start}:{end} в {text!r}")

    first_run = paragraph.runs[first_idx]
    first_start, first_end = spans[first_idx]
    local_start = max(start, first_start) - first_start
    prefix = first_run.text[:local_start]

    if first_idx == last_idx:
        suffix = first_run.text[max(end, first_start) - first_start:]
        first_run.text = prefix + new_text + suffix
        return

    first_run.text = prefix + new_text
    for idx in range(first_idx + 1, last_idx):
        paragraph.runs[idx].text = ""
    last_run = paragraph.runs[last_idx]
    last_start, last_end = spans[last_idx]
    local_end = min(end, last_end) - last_start
    last_run.text = last_run.text[local_end:]


def replace_text(paragraph, old: str, new: str, *, required: bool = True) -> bool:
    text = paragraph.text
    idx = text.find(old)
    if idx == -1:
        if required:
            raise ContractFillError(f"В шаблоне не найден ожидаемый фрагмент: {old!r} (абзац: {text!r})")
        return False
    replace_range(paragraph, idx, idx + len(old), new)
    return True


def replace_regex(paragraph, pattern: str, replacement: str, *, required: bool = True, flags: int = 0) -> bool:
    text = paragraph.text
    m = re.search(pattern, text, flags)
    if not m:
        if required:
            raise ContractFillError(f"В шаблоне не найден ожидаемый фрагмент по шаблону {pattern!r} (абзац: {text!r})")
        return False
    if m.re.groups:
        # В replacement можно использовать \1, \2; заменяем только всю найденную область.
        new_value = m.expand(replacement)
        # Если в шаблоне замены участвуют только некоторые группы, проще передать
        # функцию, но для наших задач достаточно заменить весь match.
    else:
        new_value = replacement
    replace_range(paragraph, m.start(), m.end(), new_value)
    return True


def set_paragraph_text(paragraph, new_text: str) -> None:
    """Полностью заменяет текст абзаца, сохраняя формат первого run."""
    text, spans = _run_offsets(paragraph)
    if not paragraph.runs:
        paragraph.add_run(new_text)
        return
    replace_range(paragraph, 0, len(text), new_text)


def set_value_after_label(paragraph, label: str, new_remainder: str) -> None:
    text = paragraph.text
    if not text.startswith(label):
        raise ContractFillError(f"Абзац не начинается с метки {label!r}: {text!r}")
    replace_range(paragraph, len(label), len(text), new_remainder)


def remove_paragraph(paragraph) -> None:
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def remove_all_highlights(document) -> None:
    """Убирает цветную заливку-маркировку шаблона из готового документа."""
    parts = [document.element.body]
    for section in document.sections:
        for part in (
            section.header, section.footer,
            section.first_page_header, section.first_page_footer,
            section.even_page_header, section.even_page_footer,
        ):
            try:
                parts.append(part._element)
            except Exception:
                pass
    for root in parts:
        for hl in list(root.iter(qn("w:highlight"))):
            parent = hl.getparent()
            if parent is not None:
                parent.remove(hl)


# ---------------------------------------------------------------------------
# Извлечение параметров шаблона
# ---------------------------------------------------------------------------

def _find_paragraph(document, predicate, description: str):
    for p in _iter_paragraphs(document):
        if predicate(p.text):
            return p
    raise ContractFillError(f"В шаблоне не найден абзац: {description}")


def extract_template_number(document) -> str:
    p = _find_paragraph(document, lambda t: t.strip().startswith("ДОГОВОР №"), "заголовок с номером договора")
    m = re.search(r"ДОГОВОР\s*№\s*(\S+)", p.text)
    if not m:
        raise ContractFillError(f"Не удалось определить номер договора из шаблона: {p.text!r}")
    return m.group(1)


def extract_template_date(document) -> date:
    p = _find_paragraph(
        document,
        lambda t: "Санкт-Петербург" in t and re.search(r"\d{1,2}\.\d{2}\.\d{4}", t) is not None,
        "дата договора",
    )
    m = re.search(r"\b(\d{1,2})\.(\d{2})\.(\d{4})\b", p.text)
    if not m:
        raise ContractFillError(f"Не удалось определить дату договора из шаблона: {p.text!r}")
    return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))


def parse_cli_date(value: Optional[str]) -> Optional[date]:
    if not value:
        return None
    text = value.strip()
    m = re.fullmatch(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", text)
    if m:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", text)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    raise ContractFillError(f"Дата должна быть в формате ДД.ММ.ГГГГ или ГГГГ-ММ-ДД: {value!r}")


def format_date_dotted(d: date) -> str:
    return d.strftime("%d.%m.%Y")


def format_date_long(d: date) -> str:
    return f"{d.day} {MONTHS_GENITIVE[d.month - 1]} {d.year}"


def increment_contract_number(number: str, offset: int) -> str:
    if offset == 0:
        return number
    m = re.search(r"(\d+)$", number)
    if not m:
        return f"{number}-{offset + 1}"
    digits = m.group(1)
    new_num = str(int(digits) + offset).zfill(len(digits))
    return number[:m.start(1)] + new_num + number[m.end(1):]


# ---------------------------------------------------------------------------
# Заполнение договора
# ---------------------------------------------------------------------------

def fill_contract(
    template_path: Path,
    output_path: Path,
    listener: Listener,
    program: Program,
    contract_number: str,
    contract_date: date,
    keep_highlights: bool = False,
) -> None:
    document = docx.Document(str(template_path))
    genitive_fio = fio_genitive(listener.full_name)
    sig = signature_name(listener.full_name)
    phrase = amount_phrase(program.price)
    cost_plain = format_money_plain(program.price)
    date_dotted = format_date_dotted(contract_date)
    date_long = format_date_long(contract_date)

    # 1. Заголовок: номер договора.
    p = _find_paragraph(document, lambda t: t.strip().startswith("ДОГОВОР №"), "заголовок договора")
    m = re.search(r"ДОГОВОР\s*№\s*(\S+)", p.text)
    if not m:
        raise ContractFillError("Не удалось найти номер договора в заголовке")
    replace_range(p, m.start(1), m.end(1), contract_number)

    # 2. Дата договора в шапке (г. Санкт-Петербург ... 16.12.2026 г.).
    p = _find_paragraph(
        document,
        lambda t: "Санкт-Петербург" in t and re.search(r"\d{1,2}\.\d{2}\.\d{4}", t) is not None,
        "строка с датой договора",
    )
    m = re.search(r"\b\d{1,2}\.\d{2}\.\d{4}\b", p.text)
    replace_range(p, m.start(), m.end(), date_dotted)

    # 3. Преамбула: ФИО заказчика в родительном падеже.
    p = _find_paragraph(document, lambda t: "заключили настоящий Договор" in t, "преамбула договора")
    m = re.search(r"(Устава,\s*и\s+)(.+?)(\s+именуемое\s+в\s+дальнейшем)", p.text)
    if not m:
        raise ContractFillError(f"Не удалось найти ФИО заказчика в преамбуле: {p.text!r}")
    replace_range(p, m.start(2), m.end(2), genitive_fio)

    # 4. Пункт 4.1: цена договора.
    p = _find_paragraph(document, lambda t: t.strip().startswith("4.1.") and "Цена договора составляет" in t, "пункт 4.1")
    m = re.search(r"(4\.1\.\s*Цена договора составляет\s+)(.+?)\s*$", p.text)
    if not m:
        raise ContractFillError(f"Не удалось разобрать пункт 4.1: {p.text!r}")
    replace_range(p, m.start(2), m.end(2), phrase)

    # 5. Приложение № 1: номер и дата договора.
    p = _find_paragraph(document, lambda t: "к Договору №" in t and "от" in t, "шапка приложения № 1")
    m = re.search(r"(к\s+Договору\s*№\s*)(\S+)(\s+от\s+)(.+?)(\s+г\.?)\s*$", p.text)
    if not m:
        raise ContractFillError(f"Не удалось разобрать шапку приложения № 1: {p.text!r}")
    # Заменяем справа налево, чтобы не сбить смещения.
    replace_range(p, m.start(4), m.end(4), date_long)
    replace_range(p, m.start(2), m.end(2), contract_number)

    # 6. Реквизиты сторон.
    req_table = None
    for t in document.tables:
        if len(t.rows) >= 1 and len(t.columns) >= 2:
            if t.cell(0, 0).text.strip().startswith("Исполнитель") and t.cell(0, 1).text.strip().startswith("Заказчик"):
                req_table = t
                break
    if req_table is None:
        raise ContractFillError("В шаблоне не найдена таблица «Адреса и реквизиты сторон»")

    customer_cell = req_table.cell(0, 1)
    paras = customer_cell.paragraphs
    label_para = None
    for p in paras:
        if p.text.strip().startswith("Заказчик:"):
            label_para = p
            break
    if label_para is None:
        raise ContractFillError("В таблице реквизитов не найден блок «Заказчик:»")

    # ФИО в реквизитах: абзац после «Заказчик:» и пустого абзаца.
    idx_label = paras.index(label_para)
    fio_para = None
    for p in paras[idx_label + 1:]:
        if p.text.strip() and not any(p.text.strip().startswith(lbl) for lbl in KNOWN_LABELS):
            fio_para = p
            break
    if fio_para is None:
        raise ContractFillError("В реквизитах заказчика не найден абзац с ФИО")
    set_paragraph_text(fio_para, listener.full_name)

    passport = listener.passport
    customer_paras = list(customer_cell.paragraphs)
    idx = 0
    while idx < len(customer_paras):
        p = customer_paras[idx]
        text = p.text
        stripped = text.lstrip()
        if stripped.startswith("Серия и номер:"):
            set_value_after_label(p, "Серия и номер:", " " + passport.series_and_number)
        elif stripped.startswith("Кем выдан:"):
            set_value_after_label(p, "Кем выдан:", " " + passport.issued_by)
            # В шаблоне продолжение «Кем выдан» вынесено в следующий абзац.
            # Если следующий абзац — не новая метка, переносим его текст в текущий и удаляем.
            if idx + 1 < len(customer_paras):
                nxt = customer_paras[idx + 1]
                nxt_text = nxt.text.strip()
                if nxt_text and not any(nxt_text.startswith(lbl) for lbl in KNOWN_LABELS):
                    remove_paragraph(nxt)
                    customer_paras.pop(idx + 1)
        elif stripped.startswith("Дата выдачи:"):
            set_value_after_label(p, "Дата выдачи:", " " + passport.issue_date)
        elif stripped.startswith("Код подразделения"):
            set_value_after_label(p, "Код подразделения", " " + passport.department_code)
        elif stripped.startswith("СНИЛС"):
            set_value_after_label(p, "СНИЛС", " " + listener.snils)
        elif stripped.startswith("Дата рождения:"):
            set_value_after_label(p, "Дата рождения:", " " + listener.birth_date)
        idx += 1

    # Подпись заказчика в таблице реквизитов.
    if len(req_table.rows) > 1 and len(req_table.columns) > 1:
        for p in req_table.cell(1, 1).paragraphs:
            if "/" in p.text:
                m = re.search(r"(/[^/]*?)([А-ЯЁ]\.\s*[А-ЯЁ]\.\s*[А-ЯЁ][а-яёА-ЯЁ-]+)(\s*/)", p.text)
                if m:
                    replace_range(p, m.start(2), m.end(2), sig)
                    break

    # 7. Приложение № 1: таблица расчёта стоимости.
    calc_table = None
    for t in document.tables:
        if len(t.rows) >= 4 and len(t.columns) >= 5:
            header = " ".join(c.text.strip().lower() for c in t.rows[1].cells)
            if "наименование программы" in header and "стоимость" in header:
                calc_table = t
                break
    if calc_table is None:
        raise ContractFillError("В шаблоне не найдена таблица «Расчет стоимости договора»")

    # Строка 2 — первая строка с данными (индекс 2 в шаблоне: 0 пустая, 1 заголовки, 2 данные).
    data_row_idx = None
    for ri, row in enumerate(calc_table.rows):
        if ri < 2:
            continue
        if row.cells[1].text.strip() and not row.cells[0].text.strip().startswith("Итого"):
            data_row_idx = ri
            break
    if data_row_idx is None:
        raise ContractFillError("В таблице расчёта стоимости не найдена строка с программой")

    row = calc_table.rows[data_row_idx]
    for p in row.cells[0].paragraphs:
        set_paragraph_text(p, "1")
    for p in row.cells[1].paragraphs:
        set_paragraph_text(p, program.full_name)
    for p in row.cells[2].paragraphs:
        set_paragraph_text(p, cost_plain)
    for p in row.cells[3].paragraphs:
        set_paragraph_text(p, "1")
    for p in row.cells[4].paragraphs:
        set_paragraph_text(p, cost_plain)

    # Строка «Итого».
    total_para = None
    for row in calc_table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                if p.text.strip().startswith("Итого:"):
                    total_para = p
                    break
            if total_para:
                break
        if total_para:
            break
    if total_para is None:
        raise ContractFillError("В таблице расчёта стоимости не найдена строка «Итого»")
    m = re.search(r"(Итого:.*?составляет\s+)(.+?)(\.?)\s*$", total_para.text)
    if not m:
        raise ContractFillError(f"Не удалось разобрать строку «Итого»: {total_para.text!r}")
    replace_range(total_para, m.start(2), m.end(2), phrase)

    # 8. Подпись в приложении (таблица «Директор ... / Заказчик»).
    sign_table = None
    for t in document.tables:
        if len(t.rows) >= 1 and len(t.columns) >= 2:
            if "Директор" in t.cell(0, 0).text:
                sign_table = t
                break
    if sign_table is None:
        raise ContractFillError("В шаблоне не найдена таблица подписей приложения")
    sign_cell = sign_table.cell(0, 1)
    name_set = False
    for p in sign_cell.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        if "/" in text:
            m = re.search(r"(/[^/]*?)([А-ЯЁ]\.\s*[А-ЯЁ]\.\s*[А-ЯЁ][а-яёА-ЯЁ-]+)(\s*/)", p.text)
            if m:
                replace_range(p, m.start(2), m.end(2), sig)
        elif not name_set and not any(word in text for word in ("Директор", "М.П.")):
            # Строка с ФИО заказчика в блоке подписи.
            set_paragraph_text(p, listener.full_name)
            name_set = True

    if not keep_highlights:
        remove_all_highlights(document)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_path))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def build_output_filename(contract_number: str, full_name: str, suffix: str = "") -> str:
    safe_name = re.sub(r'[\\/:*?"<>|]+', "", full_name).strip()
    safe_number = re.sub(r'[\\/:*?"<>|]+', "", contract_number).strip()
    return f"Договор № {safe_number} {safe_name}{suffix}.docx"


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Заполнение шаблона договора для физического лица")
    parser.add_argument("--template", required=True, help="Шаблон договора .docx")
    parser.add_argument("--programs", required=True, help="Коммерческое предложение (КП) .docx с программами")
    parser.add_argument("--listeners", required=True, help="Заявка «Приложение ОТ» .xlsx со слушателями")
    parser.add_argument("--outdir", default="output", help="Папка для готовых договоров (по умолчанию: output)")
    parser.add_argument("--sheet", default=None, help="Лист заявки (по умолчанию первый лист)")
    parser.add_argument("--date", default=None, help="Дата договора ДД.ММ.ГГГГ (по умолчанию — из шаблона)")
    parser.add_argument("--number", default=None, help="Номер первого договора (по умолчанию — из шаблона)")
    parser.add_argument("--row", type=int, default=None, help="Сформировать только для строки заявки с данным номером")
    parser.add_argument("--program", default=None, help="Явно указать название программы из КП (например, при неоднозначности)")
    parser.add_argument("--keep-highlights", action="store_true", help="Сохранить цветную заливку шаблона")
    args = parser.parse_args(argv)

    template_path = Path(args.template).expanduser().resolve()
    programs_path = Path(args.programs).expanduser().resolve()
    listeners_path = Path(args.listeners).expanduser().resolve()
    outdir = Path(args.outdir).expanduser().resolve()

    for path, label in ((template_path, "шаблон"), (programs_path, "КП"), (listeners_path, "заявка")):
        if not path.exists():
            print(f"Ошибка: файл ({label}) не найден: {path}", file=sys.stderr)
            return 2

    template_doc = docx.Document(str(template_path))
    base_number = args.number or extract_template_number(template_doc)
    contract_date = parse_cli_date(args.date) or extract_template_date(template_doc)

    programs = read_programs(programs_path)
    listeners = read_listeners(listeners_path, sheet_name=args.sheet)
    if args.row is not None:
        listeners = [l for l in listeners if l.row_number == args.row]
        if not listeners:
            print(f"Ошибка: в заявке нет заполненной строки {args.row}", file=sys.stderr)
            return 2

    outdir.mkdir(parents=True, exist_ok=True)
    print(f"Шаблон: {template_path.name}")
    print(f"КП: {programs_path.name} — программ: {len(programs)}")
    print(f"Заявка: {listeners_path.name} — слушателей: {len(listeners)}")
    print(f"Номер: {base_number}; дата: {format_date_dotted(contract_date)}")
    print()

    for offset, listener in enumerate(listeners):
        contract_number = increment_contract_number(base_number, offset)
        query = args.program or listener.program_raw
        program = match_program(programs, query)
        filename = build_output_filename(contract_number, listener.full_name)
        output_path = outdir / filename
        fill_contract(
            template_path=template_path,
            output_path=output_path,
            listener=listener,
            program=program,
            contract_number=contract_number,
            contract_date=contract_date,
            keep_highlights=args.keep_highlights,
        )
        print(f"✓ Строка {listener.row_number}: {listener.full_name}")
        print(f"  договор: {contract_number} от {format_date_dotted(contract_date)}")
        print(f"  программа: {program.full_name}")
        print(f"  стоимость: {format_money_plain(program.price)} руб. ({amount_to_words(program.price)[1]} рублей)")
        print(f"  файл: {output_path}")

    print("\nГотово.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except ContractFillError as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        raise SystemExit(1)
