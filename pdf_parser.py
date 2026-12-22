"""Разбор PDF-детализаций и сбор итоговых сумм по филиалам."""

from __future__ import annotations

import re
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pymupdf

VAT_RATE = 22
MOSCOW_NAME = "Москва"
MOSCOW_SMS_NAME = "Москва, SMS"

# Служебные строки из детализации: они не могут быть заголовком филиала.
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

NUMBER_RE = re.compile(
    r"(?<![\d.,])"
    r"(-?\d{1,3}(?:[ \u00A0\u202F]\d{3})+(?:[.,]\d{1,2})?|-?\d+(?:[.,]\d{1,2})?)"
    r"(?![\d.,])"
)

# Общее правило — запасной вариант, если структура не распознана.
BRANCH_RE = re.compile(
    r"(?:^|\n)[ \t]*(?:Филиал|ФИЛИАЛ|Обособленное\s+подразделение|"
    r"ОБОСОБЛЕННОЕ\s+ПОДРАЗДЕЛЕНИЕ|Подразделение|ПОДРАЗДЕЛЕНИЕ)"
    r"(?:\s*№)?\s*[:\-–—]?[ \t]*(.*)"
)
TOTAL_LABEL_RE = re.compile(
    r"(итоговая\s+стоимость|итого|всего|итог|общая\s+стоимость)", re.IGNORECASE
)

# Как в branches.py: после слова «договору»/«филиалу» может стоять пробел или двоеточие.
CONTRACT_TOTAL_RE = re.compile(r"^Итого\s+по\s+договору(?=[\s:]|$)(.*)$", re.IGNORECASE)
FILIAL_TOTAL_RE = re.compile(r"^Итого\s+по\s+филиалу(?=[\s:]|$)(.*)$", re.IGNORECASE)

# «ф-л», «ф л», «фл», «филиал»; дефис бывает разный или потерян.
FL_LABEL_RE = re.compile(
    r"(?:^|[\s(])(?:ф[\s\-\u2010\u2011\u2012\u2013\u2014]*л|филиал)(?=[\s.,:;)]|$)",
    re.IGNORECASE,
)

# Денежная сумма: как в branches.py, нужен десятичный разделитель.
MONEY_RE = re.compile(
    r"(?<![\d.,])[-+\u2212]? *(?:\d{1,3}(?:[ \u00A0\u202F]\d{3})+|\d+)[.,]\d+(?!\d)"
)
CONTRACT_ID_RE = re.compile(r"№ *\d+(?= )")


def clean_space(value: str) -> str:
    text = (
        str(value)
        .replace("\u00ad", "-")
        .replace("\u00a0", " ")
        .replace("\u202f", " ")
    )
    text = re.sub(r"-{2,}", "-", text)
    return re.sub(r"\s+", " ", text).strip()


def round2(value: float) -> float:
    return float(Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def parse_amount(raw: str | None) -> float | None:
    if raw is None:
        return None
    text = clean_space(raw).replace(" ", "")
    if not text:
        return None
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    else:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def money_from_line(line: str) -> float | None:
    text = clean_space(line)
    exact: list[float] = []
    for match in MONEY_RE.finditer(CONTRACT_ID_RE.sub("", text)):
        number = parse_amount(match.group())
        if number is not None:
            exact.append(number)
    if exact:
        return exact[-1]

    values: list[float] = []
    for match in NUMBER_RE.finditer(line):
        token = match.group(1)
        before = line[: match.start()]
        after = line[match.end():]
        if re.match(r"^\s*%", after):
            continue
        if re.search(r"(?:НДС|ставка|налог)\s*$", before, re.IGNORECASE):
            continue
        has_decimals = bool(re.search(r"[.,]\d{1,2}$", token))
        has_spaces = bool(re.search(r"\s", token))
        digits_only = re.sub(r"\D", "", token)
        if not has_decimals and not has_spaces and len(digits_only) > 9:
            continue
        if (
            not has_decimals
            and not has_spaces
            and len(digits_only) >= 4
            and re.match(r"^\s*\d{2}[./]\d{2}[./]\d{4}", after + before)
        ):
            continue
        number = parse_amount(token)
        if number is not None:
            values.append(number)
    return values[-1] if values else None


ROW_TOLERANCE = 3.0


def extract_lines(pdf_path: str | Path) -> list[str]:
    """Возвращает строки текста PDF (по словам, слева направо, сверху вниз).

    Слова объединяются по высоте: колонки таблицы лежат в разных блоках PDF,
    но на одной высоте — это одна строка таблицы.
    """
    lines: list[str] = []
    with pymupdf.open(str(pdf_path)) as doc:
        for page in doc:
            # word = (x0, y0, x1, y1, text, block_no, line_no, word_no)
            words = [(x0, y0, text) for x0, y0, _x1, _y1, text, *_ in page.get_text("words")]
            words.sort(key=lambda item: (item[1], item[0]))

            rows: list[list[tuple[float, float, str]]] = []
            for word in words:
                if rows and abs(word[1] - rows[-1][0][1]) <= ROW_TOLERANCE:
                    rows[-1].append(word)
                else:
                    rows.append([word])

            page_rows: list[tuple[float, str]] = []
            for row in rows:
                row.sort(key=lambda item: item[0])
                text = clean_space(" ".join(item[2] for item in row))
                if text:
                    page_rows.append((min(item[1] for item in row), text))
            page_rows.sort(key=lambda item: item[0])
            lines.extend(text for _y, text in page_rows)
    return lines


def is_branch_header(line: str) -> bool:
    text = clean_space(line)
    if not text or len(text) > 60:
        return False
    if re.search(r"\d{9,}", text):
        return False
    # Как в branches.py: служебные слова сравниваются без учёта регистра,
    # иначе строка «итого по филиалу» может стать заголовком филиала.
    lower = text.casefold()
    for keyword in SKIP_KEYWORDS:
        if keyword.casefold() in lower:
            return False
    return "Москва" in text or "Санкт-Петербург" in text or bool(FL_LABEL_RE.search(text))


def is_moscow(branch: str) -> bool:
    """В branches.py особая логика работает только для строки-заголовка «Москва»."""
    return clean_space(branch).casefold() == MOSCOW_NAME.casefold()


def normalize_branch(branch: str) -> str:
    return MOSCOW_NAME if is_moscow(branch) else clean_space(branch)


def branch_key(branch: str) -> str:
    return clean_space(branch).lower()


def add_row(
    rows: list[dict],
    branch: str,
    amount: float | None,
    source: str = "none",
    note: str | None = None,
) -> dict:
    key = branch_key(branch)
    row = next((item for item in rows if branch_key(item["branch"]) == key), None)
    if row is None:
        row = {"branch": branch, "amount": None, "source": source, "note": note}
        rows.append(row)
    if amount is not None:
        row["amount"] = (row["amount"] or 0) + amount
    if note and not row["note"]:
        row["note"] = note
    return row


def amount_after_label(lines: list[str], index: int, rest: str) -> float | None:
    amount = money_from_line(rest)
    if amount is None and index + 1 < len(lines):
        nxt = lines[index + 1]
        if (
            not is_branch_header(nxt)
            and not CONTRACT_TOTAL_RE.match(nxt)
            and not FILIAL_TOTAL_RE.match(nxt)
        ):
            amount = money_from_line(nxt)
    return amount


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
    file_path = Path(file_path)
    lines = extract_lines(file_path)
    rows: list[dict] = []
    warnings: list[str] = []
    current: dict | None = None
    closed = False
    moscow_contract_totals: list[float] = []
    moscow_filial_fallback: float | None = None

    def finalize_moscow() -> None:
        nonlocal moscow_contract_totals, moscow_filial_fallback
        if not current or not current["is_moscow"]:
            return
        if moscow_contract_totals:
            add_row(rows, MOSCOW_NAME, moscow_contract_totals[0], "contract")
            if len(moscow_contract_totals) > 1:
                add_row(rows, MOSCOW_SMS_NAME, sum(moscow_contract_totals[1:]), "contract")
            if moscow_filial_fallback is not None:
                contracts_sum = sum(moscow_contract_totals)
                if abs(contracts_sum - moscow_filial_fallback) > 0.01:
                    warnings.append(
                        "Москва: сумма «Итого по договору» "
                        f"({contracts_sum:.2f}) отличается от «Итого по филиалу» "
                        f"({moscow_filial_fallback:.2f})."
                    )
        elif moscow_filial_fallback is not None:
            add_row(
                rows,
                MOSCOW_NAME,
                moscow_filial_fallback,
                "filial",
                "Для Москвы не найдено «Итого по договору», использовано «Итого по филиалу».",
            )
            warnings.append(
                "Москва: не найдено «Итого по договору», использовано «Итого по филиалу»."
            )
        else:
            add_row(rows, MOSCOW_NAME, None, "none", "Не найдена итоговая сумма для Москвы.")
            warnings.append("Москва: не найдено ни «Итого по договору», ни «Итого по филиалу».")
        moscow_contract_totals = []
        moscow_filial_fallback = None

    def finish_block() -> None:
        """Закрывает блок текущего филиала и очищает накопленные суммы."""
        nonlocal current, closed, moscow_contract_totals, moscow_filial_fallback
        if current and current["is_moscow"]:
            finalize_moscow()
        current = None
        closed = False
        moscow_contract_totals = []
        moscow_filial_fallback = None

    for index, line in enumerate(lines):
        if is_branch_header(line):
            name = normalize_branch(line)
            # Как в branches.py: повтор того же заголовка до итога продолжает блок.
            if current and name == current["name"] and not closed:
                continue
            finish_block()
            current = {"name": name, "is_moscow": is_moscow(line)}
            if not current["is_moscow"]:
                add_row(rows, name, None, "pending")
            continue

        if not current:
            continue

        match_contract = CONTRACT_TOTAL_RE.match(line)
        if match_contract:
            amount = amount_after_label(lines, index, match_contract.group(1))
            if amount is not None and current["is_moscow"]:
                moscow_contract_totals.append(amount)
            # Для остальных филиалов «Итого по договору» не используется.
            continue

        match_filial = FILIAL_TOTAL_RE.match(line)
        if match_filial:
            # В branches.py строка «Итого по филиалу» закрывает блок «Москва».
            closed = True
            amount = amount_after_label(lines, index, match_filial.group(1))
            if amount is None:
                continue
            if current["is_moscow"]:
                moscow_filial_fallback = amount
            else:
                add_row(rows, current["name"], amount, "filial")

    finish_block()

    if not rows:
        # Запасной разбор нужен только когда не найдено ни одного филиала.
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
