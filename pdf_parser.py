"""Разбор PDF-детализаций и сбор итоговых сумм по филиалам.

Логика взята из скрипта «Разбивка по филиалам» (pdfplumber + re) без изменений:
  - «Итого по филиалу» — для обычных филиалов;
  - «Итого по договору» — только для блока «Москва»: первое → «Москва»,
    второе и далее → «Москва, SMS»;
  - «Итого по филиалу» для Москвы не используется.

Вместо pdfplumber текст PDF читает pymupdf: так пакет работает без интернета
и без сторонних зависимостей.
"""

from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pymupdf

VAT_RATE = 22
MOSCOW_NAME = "Москва"
MOSCOW_SMS_NAME = "Москва, SMS"

# Строки, которые точно НЕ являются заголовками филиалов.
SKIP_KEYWORDS = (
    "Итого", "Лист", "Приложение", "Дата выставления", "Лицевой счет",
    "Начисления", "связи", "роуминга", "надбавк", "Тарифный",
    "Абонентская", "Разовые", "Телефонный", "Договор / Группа",
    "Счет-фактура", "Универсальный", "передаточный", "Продавец",
    "Покупатель", "Грузоотправитель", "Грузополучатель", "Валюта",
    "Код", "товара", "работ", "услуг", "Наименование", "Единица",
    "Количество", "Цена", "Стоимость", "измерения", "объем",
    "статус", "Статус", "Исправление", "постановлению",
    "Правительства", "Российской", "Федерации", "ПАО", "АО",
    "г. Москва", "наб.", "ул.", "ИНН", "КПП", "документ",
    "акт", "счет-фактура", "расчетному", "отгрузке", "оплате",
    "поставок", "имущественных", "права", "акциза", "номер",
    "план", "плата", "начисления", "скидок", "учетом",
    "Консолидированного", "счёта", "руб.", "Группа",
    "Контролировать", "Информация", "Благодарим", "shop.beeline",
    "my.beeline", "beeline.ru", "Счет утвержден", "Уважаемый",
    "Покупка телефона", "Расшифровка", "Облачная АТС", "Мобильное",
    "Номер АТС", "Период", "Тип начисления", "Корр-ка",
)

# Как в скрипте: строка итога в начале строки, сумма — последнее число
# после метки, десятичный разделитель обязателен.
CONTRACT_TOTAL_RE = re.compile(r"Итого\s+по\s+договору\s+(.*)$", re.IGNORECASE)
FILIAL_TOTAL_RE = re.compile(r"Итого\s+по\s+филиалу\s+(.*)$", re.IGNORECASE)
MONEY_RE = re.compile(r"-?\d[\d\s]*[.,]\d+")

# Для запасного разбора, если структура не распознана.
BRANCH_RE = re.compile(
    r"(?:^|\n)[ \t]*(?:Филиал|ФИЛИАЛ|Обособленное\s+подразделение|"
    r"ОБОСОБЛЕННОЕ\s+ПОДРАЗДЕЛЕНИЕ|Подразделение|ПОДРАЗДЕЛЕНИЕ)"
    r"(?:\s*№)?\s*[:\-–—]?[ \t]*(.*)"
)
TOTAL_LABEL_RE = re.compile(
    r"(итоговая\s+стоимость|итого|всего|итог|общая\s+стоимость)", re.IGNORECASE
)
NUMBER_RE = re.compile(
    r"(?<![\d.,])"
    r"(-?\d{1,3}(?:[ \u00A0\u202F]\d{3})+(?:[.,]\d{1,2})?|-?\d+(?:[.,]\d{1,2})?)"
    r"(?![\d.,])"
)


def clean_space(value: str) -> str:
    text = (
        str(value)
        .replace("\u00ad", "-")
        .replace("\u00a0", " ")
        .replace("\u202f", " ")
    )
    text = re.sub(r"-{2,}", "-", text)
    return re.sub(r"\s+", " ", text).strip()


def to_decimal(text: str) -> Decimal | None:
    """'1 234,56' -> Decimal('1234.56'); '0.00' -> Decimal('0.00')."""
    value = clean_space(text).replace(" ", "")
    if not value or value == "-":
        return None
    value = value.replace(",", ".")
    try:
        return Decimal(value)
    except Exception:
        return None


def round2(value: float) -> float:
    return float(Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money_from_line(line: str) -> float | None:
    """Последнее денежное число в строке, как в скрипте."""
    numbers = MONEY_RE.findall(clean_space(line))
    if not numbers:
        return None
    value = to_decimal(numbers[-1])
    return None if value is None else float(value)


def extract_lines(pdf_path: str | Path) -> list[str]:
    """Возвращает строки текста PDF (по словам, слева направо, сверху вниз)."""
    lines: list[str] = []
    with pymupdf.open(str(pdf_path)) as doc:
        for page in doc:
            # word = (x0, y0, x1, y1, text, block_no, line_no, word_no)
            grouped: dict[tuple[int, int], list[tuple[float, float, str]]] = {}
            for x0, y0, _x1, _y1, word, block_no, line_no, _word_no in page.get_text("words"):
                grouped.setdefault((block_no, line_no), []).append((x0, y0, word))
            page_rows: list[tuple[float, str]] = []
            for words in grouped.values():
                words.sort(key=lambda item: item[0])
                text = clean_space(" ".join(item[2] for item in words))
                if text:
                    page_rows.append((min(item[1] for item in words), text))
            page_rows.sort(key=lambda item: item[0])
            lines.extend(text for _y, text in page_rows)
    return lines


def is_branch_header(line: str) -> bool:
    """Как в скрипте: короткая строка с «ф-л», «Москва» или «Санкт-Петербург»."""
    text = clean_space(line)
    if not text or len(text) > 60:
        return False
    if re.search(r"\d{9,}", text):
        return False
    for keyword in SKIP_KEYWORDS:
        if keyword in text:
            return False
    return "ф-л" in text or "Москва" in text or "Санкт-Петербург" in text


def is_moscow(branch: str) -> bool:
    return clean_space(branch) == MOSCOW_NAME


def branch_key(branch: str) -> str:
    return clean_space(branch).lower()


def fallback_parse(lines: list[str], file_path: str | Path) -> dict:
    """Запасной разбор: ищет филиал и итог по общим правилам."""
    text = "\n".join(lines)
    branch: str | None = None

    for match in BRANCH_RE.finditer(text):
        value = clean_space(match.group(1) or "")
        value = re.sub(r"^[:\-–—]\s*", "", value)
        value = re.sub(r"[;,]+$", "", value).strip()
        if not value:
            rest = text[match.end():].split("\n")
            for line in rest[1:4]:
                if line and not TOTAL_LABEL_RE.search(line) and not re.fullmatch(r"\d+", line):
                    value = clean_space(line)
                    break
        if value and len(value) <= 120 and not re.fullmatch(r"\d+", value):
            branch = value
            break

    amount: float | None = None
    for index, line in enumerate(lines):
        if not TOTAL_LABEL_RE.search(line):
            continue
        found = money_from_line(line)
        if found is None and index + 1 < len(lines):
            found = money_from_line(lines[index + 1])
        if found is not None:
            amount = found
    if amount is None:
        amounts = [value for value in (money_from_line(line) for line in lines) if value is not None]
        if amounts:
            amount = max(amounts)

    fallback_name = clean_space(Path(file_path).stem) or "Филиал"
    return {
        "rows": [
            {
                "branch": branch or fallback_name,
                "amount": amount,
                "source": "fallback",
                "note": "Использовано общее правило разбора.",
            }
        ],
        "warnings": ["Структура детализации не распознана, применено общее правило."],
    }


def parse_pdf_file(file_path: str | Path) -> dict:
    """Суммы по филиалам — тот же алгоритм, что в скрипте «Разбивка по филиалам»."""
    file_path = Path(file_path)
    lines = extract_lines(file_path)
    warnings: list[str] = []

    totals: dict[str, float] = {}
    sources: dict[str, str] = {}
    order: list[str] = []

    current_branch: str | None = None
    moscow_contract_totals: list[float] = []
    moscow_filial_seen: float | None = None

    def add_branch(name: str, value: float, source: str) -> None:
        if name not in totals:
            totals[name] = 0.0
            sources[name] = source
            order.append(name)
        totals[name] += value

    def finalize_moscow() -> None:
        nonlocal moscow_contract_totals, moscow_filial_seen
        if not moscow_contract_totals:
            if moscow_filial_seen is not None:
                warnings.append(
                    "Москва: не найдено «Итого по договору», "
                    "использовано значение «Итого по филиалу»."
                )
                add_branch(MOSCOW_NAME, moscow_filial_seen, "filial")
            else:
                warnings.append("Москва: не найдена итоговая сумма.")
            moscow_contract_totals = []
            moscow_filial_seen = None
            return
        add_branch(MOSCOW_NAME, moscow_contract_totals[0], "contract")
        rest = moscow_contract_totals[1:]
        if rest:
            add_branch(MOSCOW_SMS_NAME, sum(rest), "contract")
        if moscow_filial_seen is not None:
            contracts_sum = round2(sum(moscow_contract_totals))
            if abs(contracts_sum - round2(moscow_filial_seen)) > 0.01:
                warnings.append(
                    f"Москва: «Итого по договору» ({contracts_sum:.2f}) "
                    f"не совпадает с «Итого по филиалу» ({moscow_filial_seen:.2f})."
                )
        moscow_contract_totals = []
        moscow_filial_seen = None

    for line in lines:
        if not line:
            continue

        if is_branch_header(line):
            if current_branch == MOSCOW_NAME:
                finalize_moscow()
            current_branch = line
            continue

        if current_branch is None:
            continue

        match_contract = CONTRACT_TOTAL_RE.match(line)
        if match_contract:
            value = money_from_line(match_contract.group(1))
            if value is not None and current_branch == MOSCOW_NAME:
                moscow_contract_totals.append(value)
            continue

        match_filial = FILIAL_TOTAL_RE.match(line)
        if match_filial:
            if current_branch == MOSCOW_NAME:
                value = money_from_line(match_filial.group(1))
                if value is not None:
                    moscow_filial_seen = value
                continue
            value = money_from_line(match_filial.group(1))
            if value is not None:
                add_branch(current_branch, value, "filial")
            continue

    if current_branch == MOSCOW_NAME:
        finalize_moscow()

    rows: list[dict] = [
        {"branch": name, "amount": round2(totals[name]), "source": sources[name], "note": None}
        for name in order
    ]

    if not rows:
        fallback = fallback_parse(lines, file_path)
        rows = fallback["rows"]
        warnings.extend(fallback["warnings"])

    for row in rows:
        if row["amount"] is None and not row["note"]:
            row["note"] = "Не найдена итоговая сумма."

    return {
        "file": str(file_path),
        "file_name": file_path.name,
        "rows": rows,
        "warnings": warnings,
        "line_count": len(lines),
        "sample_lines": lines[:20],
    }


def list_pdf_files(directory: str | Path, recursive: bool = False) -> list[Path]:
    base = Path(directory)
    result: list[Path] = []
    for entry in sorted(base.iterdir(), key=lambda item: item.name.lower()):
        if entry.name.startswith("."):
            continue
        if entry.is_dir():
            if recursive:
                result.extend(list_pdf_files(entry, True))
        elif entry.is_file() and entry.suffix.lower() == ".pdf":
            result.append(entry)
    return result
