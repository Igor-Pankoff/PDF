"""Сохранение итоговой таблицы в файл Excel (.xlsx)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from pdf_parser import VAT_RATE, round2

HEADER_FILL = PatternFill("solid", fgColor="FF1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFFFF", size=11)
MONEY_FORMAT = "#,##0.00"


def export_summary(rows: list[dict], output_dir: str | Path, vat_rate: float = VAT_RATE) -> Path:
    """Записывает таблицу и возвращает путь к готовому файлу."""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Итоговая стоимость"
    sheet.freeze_panes = "A2"

    headers = [
        ("Филиал", 42),
        ("Итоговая стоимость", 22),
        (f"С НДС {vat_rate:g}%", 22),
        ("БЗ", 28),
    ]
    for column, (title, width) in enumerate(headers, start=1):
        cell = sheet.cell(row=1, column=column, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.row_dimensions[1].height = 28

    for index, row in enumerate(rows, start=2):
        amount = row.get("amount")
        sheet.cell(row=index, column=1, value=row.get("branch") or "")
        cell_amount = sheet.cell(
            row=index, column=2, value=None if amount is None else round2(amount)
        )
        cell_vat = sheet.cell(
            row=index,
            column=3,
            value=None if amount is None else round2(amount * (1 + vat_rate / 100)),
        )
        sheet.cell(row=index, column=4, value="" if row.get("bz") is None else str(row["bz"]))
        cell_amount.number_format = MONEY_FORMAT
        cell_vat.number_format = MONEY_FORMAT
        sheet.cell(row=index, column=1).alignment = Alignment(vertical="center", wrap_text=True)
        sheet.cell(row=index, column=4).alignment = Alignment(vertical="center", wrap_text=True)
        sheet.row_dimensions[index].height = 20

    last_data_row = len(rows) + 1
    thin_top = Border(top=Side(style="thin", color="FF1F4E79"))

    if rows:
        total_amount = sum(row["amount"] for row in rows if row.get("amount") is not None)
        total_row = last_data_row + 1
        sheet.cell(row=total_row, column=1, value="Итого")
        cell_total = sheet.cell(row=total_row, column=2, value=round2(total_amount))
        cell_total_vat = sheet.cell(
            row=total_row, column=3, value=round2(total_amount * (1 + vat_rate / 100))
        )
        cell_total.number_format = MONEY_FORMAT
        cell_total_vat.number_format = MONEY_FORMAT
        for column in range(1, 5):
            cell = sheet.cell(row=total_row, column=column)
            cell.font = Font(bold=True)
            cell.border = thin_top

    sheet.auto_filter.ref = f"A1:D{max(1, last_data_row)}"

    stamp = datetime.now()
    name = f"Итоговая_стоимость_филиалов_{stamp:%Y-%m-%d_%H-%M-%S}.xlsx"
    out_path = output_dir / name
    workbook.save(out_path)
    return out_path
