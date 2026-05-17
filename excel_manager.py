"""
excel_manager.py — Moliyaviy yozuvlarni Excel ga saqlash
"""

from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path


HEADERS = ["#", "Sana", "Vaqt", "Tur", "Summa", "Valyuta", "Kategoriya", "Tavsif"]

COLORS = {
    "header_bg":  "1F4E79",
    "header_fg":  "FFFFFF",
    "daromad_bg": "E2EFDA",
    "xarajat_bg": "FCE4D6",
    "row_alt":    "F2F2F2",
    "total_bg":   "FFF2CC",
}

def _make_border():
    thin = Side(style="thin", color="CCCCCC")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def _header_style(cell, bg=COLORS["header_bg"], fg=COLORS["header_fg"]):
    cell.font      = Font(bold=True, color=fg, name="Arial", size=11)
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = _make_border()

def _data_style(cell, bg="FFFFFF"):
    cell.font      = Font(name="Arial", size=10)
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border    = _make_border()

def _number_style(cell, bg="FFFFFF"):
    cell.font         = Font(name="Arial", size=10)
    cell.fill         = PatternFill("solid", start_color=bg)
    cell.alignment    = Alignment(horizontal="right", vertical="center")
    cell.number_format = "#,##0.00"
    cell.border        = _make_border()


class ExcelManager:
    def __init__(self, filepath: str):
        self.filepath = filepath
        self._init_workbook()

    def _init_workbook(self):
        if Path(self.filepath).exists():
            return
        wb = Workbook()

        # ---- Yozuvlar varag'i ----
        ws = wb.active
        ws.title = "Yozuvlar"
        ws.append(HEADERS)
        for col_idx, _ in enumerate(HEADERS, 1):
            _header_style(ws.cell(1, col_idx))

        col_widths = [5, 12, 8, 10, 14, 9, 16, 40]
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 28
        ws.freeze_panes = "A2"

        # ---- Oy xisoboti varag'i ----
        ws2 = wb.create_sheet("Oy xisoboti")
        ws2.column_dimensions["A"].width = 20
        ws2.column_dimensions["B"].width = 16
        ws2.column_dimensions["C"].width = 16
        ws2.column_dimensions["D"].width = 16

        summary_headers = ["Oy", "Daromad (USD)", "Xarajat (USD)", "Sof foyda (USD)"]
        ws2.append(summary_headers)
        for i, _ in enumerate(summary_headers, 1):
            _header_style(ws2.cell(1, i))
        ws2.freeze_panes = "A2"

        wb.save(self.filepath)

    def add_entry(self, entry_type: str, amount: float, currency: str,
                  description: str, category: str) -> int:
        wb = load_workbook(self.filepath)
        ws = wb["Yozuvlar"]

        now    = datetime.now()
        row_n  = ws.max_row           # satır № (1-based, 1 = header)
        entry  = row_n                # data row number
        bg     = COLORS["daromad_bg"] if entry_type == "daromad" else COLORS["xarajat_bg"]
        alt_bg = COLORS["row_alt"]    if entry % 2 == 0 else "FFFFFF"
        row_bg = bg  # type colour takes priority

        row_data = [
            entry,
            now.strftime("%d.%m.%Y"),
            now.strftime("%H:%M"),
            entry_type.capitalize(),
            amount,
            currency.upper(),
            category,
            description,
        ]
        ws.append(row_data)
        new_row = ws.max_row

        for col_idx, value in enumerate(row_data, 1):
            cell = ws.cell(new_row, col_idx)
            if col_idx == 5:   # Summa
                _number_style(cell, row_bg)
            else:
                _data_style(cell, row_bg)

        ws.row_dimensions[new_row].height = 22
        self._update_monthly_summary(wb, entry_type, amount, currency, now)
        wb.save(self.filepath)
        return entry

    def _update_monthly_summary(self, wb, entry_type, amount, currency, dt):
        ws2 = wb["Oy xisoboti"]
        month_label = dt.strftime("%Y-%m")
        usd_amount  = amount if currency == "USD" else (
            amount / 13000 if currency == "UZS" else amount * 1.08
        )

        # Ushbu oy satırini izla
        for row in ws2.iter_rows(min_row=2, values_only=False):
            if row[0].value == month_label:
                if entry_type == "daromad":
                    row[1].value = (row[1].value or 0) + usd_amount
                else:
                    row[2].value = (row[2].value or 0) + usd_amount
                row[3].value = (row[1].value or 0) - (row[2].value or 0)
                for cell in row:
                    if cell.column == 1:
                        _data_style(cell, COLORS["total_bg"])
                    else:
                        _number_style(cell, COLORS["total_bg"])
                return

        # Yangi oy qatori qo'sh
        income  = usd_amount if entry_type == "daromad" else 0
        expense = usd_amount if entry_type == "xarajat"  else 0
        profit  = income - expense
        ws2.append([month_label, income, expense, profit])
        new_row = ws2.max_row
        for col_idx, _ in enumerate(range(4), 1):
            cell = ws2.cell(new_row, col_idx)
            if col_idx == 1:
                _data_style(cell, COLORS["total_bg"])
            else:
                _number_style(cell, COLORS["total_bg"])

    def get_monthly_summary(self) -> dict | None:
        if not Path(self.filepath).exists():
            return None
        wb   = load_workbook(self.filepath, data_only=True)
        ws   = wb["Yozuvlar"]
        now  = datetime.now()
        month = now.strftime("%Y-%m")

        income = expense = count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row[1]:
                continue
            date_str = str(row[1])
            if date_str[6:] == month[5:] and date_str[3:5] == month[:4][-2:]:
                pass
            # Sana formatı dd.mm.yyyy → tekshirish
            try:
                row_month = datetime.strptime(str(row[1]), "%d.%m.%Y").strftime("%Y-%m")
            except Exception:
                continue
            if row_month != month:
                continue
            count += 1
            amount = float(row[4] or 0)
            if str(row[3]).lower() == "daromad":
                income += amount
            else:
                expense += amount

        if count == 0:
            return None
        return {
            "month":    now.strftime("%B %Y"),
            "income":   income,
            "expense":  expense,
            "profit":   income - expense,
            "currency": "USD",
            "count":    count,
        }
