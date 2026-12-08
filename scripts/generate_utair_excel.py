#!/usr/bin/env python3
"""Excel workbook for the Utair 2026 client summary."""

from __future__ import annotations

import importlib.util
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "Utair_svodka_2026.xlsx"

NAVY = "022F40"
CYAN = "D5FBFF"
ZEBRA = "F4FAFB"
LATE = "F8D4CC"
WARN = "FFF4E0"
TOTAL = "E8F2F5"
WHITE = "FFFFFF"
MUTED = "5C6B73"

thin = Border(
    left=Side(style="thin", color="E1EBEF"),
    right=Side(style="thin", color="E1EBEF"),
    top=Side(style="thin", color="E1EBEF"),
    bottom=Side(style="thin", color="E1EBEF"),
)
header_fill = PatternFill("solid", fgColor=NAVY)
header_font = Font(name="Calibri", bold=True, color=WHITE, size=11)
title_font = Font(name="Calibri", bold=True, color=NAVY, size=18)
section_font = Font(name="Calibri", bold=True, color=NAVY, size=13)
label_font = Font(name="Calibri", size=11, color="202020")
bold_font = Font(name="Calibri", bold=True, size=11)
muted_font = Font(name="Calibri", size=10, italic=True, color=MUTED)
link_font = Font(name="Calibri", size=11, color=NAVY, underline="single")
late_fill = PatternFill("solid", fgColor=LATE)
warn_fill = PatternFill("solid", fgColor=WARN)
total_fill = PatternFill("solid", fgColor=TOTAL)
cyan_fill = PatternFill("solid", fgColor=CYAN)
wrap = Alignment(wrap_text=True, vertical="center")
center = Alignment(vertical="center")
big_font = Font(name="Calibri", bold=True, color=NAVY, size=22)
card_title = Font(name="Calibri", bold=True, color=NAVY, size=12)
debt_title = Font(name="Calibri", bold=True, color="9C2F1A", size=14)
advance_title = Font(name="Calibri", bold=True, color="8A5A12", size=14)
no_side = Side(style=None)


def is_shipped(row):
    return bool(row.get("fact")) or "SHIPPED" in str(row.get("status", "")).upper()


def is_receivable(row):
    return (
        row["count_money"]
        and row["bucket"] not in ("cancelled", "refund")
        and is_shipped(row)
        and row["rem"] > 0.01
    )


def is_advance(row):
    return (
        row["count_money"]
        and row["bucket"] not in ("cancelled", "refund")
        and not is_shipped(row)
        and row["paid"] > 0.01
    )


def debt_pack(rows):
    receivables = [row for row in rows if is_receivable(row)]
    advances = [row for row in rows if is_advance(row)]

    def pack(part, amount_key):
        return {
            "rows": part,
            "n": len(part),
            "amount": round(sum(row[amount_key] for row in part), 2),
            "sale": round(sum(row["sale"] for row in part), 2),
            "paid": round(sum(row["paid"] for row in part), 2),
            "rem": round(sum(row["rem"] for row in part), 2),
            "unpaid": sum(1 for row in part if row["paid"] <= 0.01),
            "partial": sum(1 for row in part if row["paid"] > 0.01 and row["rem"] > 0.01),
            "full": sum(1 for row in part if row["paid"] > 0.01 and row["rem"] <= 0.01),
        }

    return {"ar": pack(receivables, "rem"), "adv": pack(advances, "paid")}


def fill_block(ws, row, col, height, width, fill, edge):
    border_color = Side(style="medium", color=edge)
    for r in range(row, row + height):
        for c in range(col, col + width):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.border = Border(
                left=border_color if c == col else no_side,
                right=border_color if c == col + width - 1 else no_side,
                top=border_color if r == row else no_side,
                bottom=border_color if r == row + height - 1 else no_side,
            )


def put(ws, row, col, width, value, font, fmt=None, align=None):
    cell = ws.cell(row, col, value)
    cell.font = font
    cell.alignment = align or Alignment(vertical="center", wrap_text=True)
    if fmt:
        cell.number_format = fmt
    if width > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + width - 1)
    return cell


def load_summary():
    path = ROOT / "scripts" / "generate_utair_client_summary.py"
    spec = importlib.util.spec_from_file_location("utair_summary", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def as_excel_date(value):
    if not value:
        return None
    return datetime.strptime(value, "%Y-%m-%d").date()


def bucket_label(bucket):
    return {
        "finished": "Закрыт",
        "active": "Актуальный",
        "cancelled": "Отменён",
        "refund": "Возврат",
    }.get(bucket, bucket)


def prepare(row):
    item = dict(row)
    item["start_d"] = as_excel_date(row["start"])
    item["plan_d"] = as_excel_date(row["plan"])
    item["fact_d"] = as_excel_date(row["fact"])
    item["pay1d_d"] = as_excel_date(row["pay1d"])
    item["pay2d_d"] = as_excel_date(row["pay2d"])
    item["bucket_label"] = bucket_label(row["bucket"])
    item["in_totals"] = "да" if row["count_money"] else "нет"
    item["in_lead_label"] = "да" if row["in_lead"] else ""
    if row["overdue"] == "strong":
        item["late_class"] = "14+ дней"
    elif row["overdue"] == "mild":
        item["late_class"] = "до 14 дней"
    else:
        item["late_class"] = ""
    item["pay1_show"] = row["pay1"] if row["pay1d"] or row["pay1"] else None
    item["pay2_show"] = row["pay2"] if row["pay2d"] or row["pay2"] else None
    return item


ORDER_COLUMNS = [
    ("Счёт", "inv", 16, "text"),
    ("P/N", "pn", 18, "text"),
    ("Описание", "desc", 36, "text"),
    ("Кол-во", "qty", 10, "qty"),
    ("Категория", "cat", 14, "text"),
    ("Статус", "status", 16, "text"),
    ("Группа", "bucket_label", 14, "text"),
    ("Тип ВС", "ac", 14, "text"),
    ("Поставщик", "supplier", 18, "text"),
    ("PO", "po", 18, "text"),
    ("Приоритет", "prio", 14, "text"),
    ("Lead time", "lead", 12, "text"),
    ("Взят в работу", "start_d", 15, "date"),
    ("Крайняя дата", "plan_d", 15, "date"),
    ("Факт", "fact_d", 13, "date"),
    ("Срок, дн.", "days_fact", 12, "int"),
    ("План, дн.", "days_plan", 12, "int"),
    ("Отклонение, дн.", "slip_fact", 16, "int"),
    ("Просрочка на 08.12, дн.", "slip_open", 18, "int"),
    ("Сумма, USD", "sale", 14, "money"),
    ("Дата оплаты 1", "pay1d_d", 15, "date"),
    ("Платёж 1, USD", "pay1_show", 14, "money"),
    ("Дата оплаты 2", "pay2d_d", 15, "date"),
    ("Платёж 2, USD", "pay2_show", 14, "money"),
    ("Оплачено, USD", "paid", 15, "money"),
    ("Остаток, USD", "rem", 14, "money"),
    ("Тип оплаты", "pay_type", 22, "text"),
    ("В итогах", "in_totals", 12, "text"),
    ("В среднем сроке", "in_lead_label", 16, "text"),
    ("Класс просрочки", "late_class", 16, "text"),
    ("Примечание", "note", 42, "text"),
]


def style_header(cell):
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = thin


def apply_value(cell, kind):
    cell.font = label_font
    cell.border = thin
    cell.alignment = Alignment(vertical="center", wrap_text=(kind == "text"))
    if kind == "money":
        cell.number_format = '#,##0.00'
    elif kind == "date":
        cell.number_format = "DD.MM.YYYY"
    elif kind == "int":
        cell.number_format = "0"
    elif kind == "qty":
        cell.number_format = "0.##"
    elif kind == "days":
        cell.number_format = "0.0"
    elif kind == "pct":
        cell.number_format = '0.0"%"'


def row_fill(row):
    slip = row.get("slip_open") or 0
    if row.get("overdue") == "strong" and slip >= 60:
        return late_fill
    if row.get("overdue") == "strong":
        return warn_fill
    if row.get("overdue") == "mild":
        return PatternFill("solid", fgColor="FFF9EE")
    return None


def write_orders(ws, rows, title, note):
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = title_font
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
    ws["A2"] = note
    ws["A2"].font = muted_font
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=8)
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 32
    header_row = 4
    for col, (name, _key, width, _kind) in enumerate(ORDER_COLUMNS, 1):
        style_header(ws.cell(header_row, col, name))
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[header_row].height = 30
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = (
        f"A{header_row}:{get_column_letter(len(ORDER_COLUMNS))}{header_row + max(len(rows), 1)}"
    )
    for offset, row in enumerate(rows):
        excel_row = header_row + 1 + offset
        fill = row_fill(row)
        for col, (_name, key, _width, kind) in enumerate(ORDER_COLUMNS, 1):
            value = row.get(key)
            if value == "":
                value = None
            cell = ws.cell(excel_row, col, value)
            apply_value(cell, kind)
            if fill is not None:
                cell.fill = fill
            elif offset % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
            if not row["count_money"]:
                cell.font = Font(name="Calibri", size=11, color="6D7A82")
        ws.row_dimensions[excel_row].height = 18
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddHeader.left.text = title
    ws.print_title_rows = "4:4"
    if not rows:
        ws.cell(5, 1, "Таких заказов нет.").font = muted_font


def kpi_block(ws, start, year, autumn, year_debt, autumn_debt):
    headers = ["Показатель", "Весь 2026", "Осень и декабрь 2026"]
    for col, name in enumerate(headers, 1):
        style_header(ws.cell(start, col, name))
    rows = [
        ("Позиций в сумме заказов", year["book_n"], autumn["book_n"], "int"),
        ("Счетов", year["invoices"], autumn["invoices"], "int"),
        ("Сумма заказов, USD", year["sale"], autumn["sale"], "money"),
        ("Оплачено клиентом, USD", year["paid"], autumn["paid"], "money"),
        ("Остаток к оплате, USD", year["rem"], autumn["rem"], "money"),
        ("Дебиторская задолженность, USD", year_debt["ar"]["amount"], autumn_debt["ar"]["amount"], "money"),
        ("Дебиторская, позиций", year_debt["ar"]["n"], autumn_debt["ar"]["n"], "int"),
        ("Кредиторская задолженность, USD", year_debt["adv"]["amount"], autumn_debt["adv"]["amount"], "money"),
        ("Кредиторская, позиций", year_debt["adv"]["n"], autumn_debt["adv"]["n"], "int"),
        ("Закрытые, позиций", year["finished_n"], autumn["finished_n"], "int"),
        ("Закрытые, сумма", year["finished_sale"], autumn["finished_sale"], "money"),
        ("Закрытые, оплачено", year["finished_paid"], autumn["finished_paid"], "money"),
        ("Закрытые, остаток", year["finished_rem"], autumn["finished_rem"], "money"),
        ("Актуальные, позиций", year["active_n"], autumn["active_n"], "int"),
        ("Актуальные, сумма", year["active_sale"], autumn["active_sale"], "money"),
        ("Актуальные, оплачено", year["active_paid"], autumn["active_paid"], "money"),
        ("Актуальные, остаток", year["active_rem"], autumn["active_rem"], "money"),
        ("Средний фактический срок, дн.", year["lead_avg"], autumn["lead_avg"], "days"),
        ("Медиана срока, дн.", year["lead_med"], autumn["lead_med"], "days"),
        ("Позиций в среднем сроке", year["lead_n"], autumn["lead_n"], "int"),
        ("Не вошли: продажа со склада", year["lead_skip_stock_n"], autumn["lead_skip_stock_n"], "int"),
        ("Не вошли: lead time > 5", year["lead_skip_long_n"], autumn["lead_skip_long_n"], "int"),
        ("Обещанный срок, дн.", year["plan_avg"], autumn["plan_avg"], "days"),
        ("Опоздание к плану, дн.", year["slip_avg"], autumn["slip_avg"], "days"),
        ("В срок, %", year["ontime_pct"], autumn["ontime_pct"], "pct"),
        ("В срок, позиций", year["ontime_n"], autumn["ontime_n"], "int"),
        ("Rotable, средний срок", year["rotable"]["avg"], autumn["rotable"]["avg"], "days"),
        ("Rotable, позиций", year["rotable"]["n"], autumn["rotable"]["n"], "int"),
        ("Expendable, средний срок", year["expendable"]["avg"], autumn["expendable"]["avg"], "days"),
        ("Expendable, позиций", year["expendable"]["n"], autumn["expendable"]["n"], "int"),
        ("Только Lead time = STK, дн.", year["stk_avg"], autumn["stk_avg"], "days"),
        ("STK, позиций", year["stk_n"], autumn["stk_n"], "int"),
        ("Не FINISHED, но с фактом", year["open_ship_n"], autumn["open_ship_n"], "int"),
        ("Их средний срок, дн.", year["open_ship_avg"], autumn["open_ship_avg"], "days"),
        ("Сильно просрочены, 14+ дн.", year["strong_n"], autumn["strong_n"], "int"),
        ("Сильно просрочены, сумма", year["strong_sale"], autumn["strong_sale"], "money"),
        ("Сильно просрочены, остаток", year["strong_rem"], autumn["strong_rem"], "money"),
        ("Актуальные ещё в срок", year["active_ok"], autumn["active_ok"], "int"),
        ("Отставание меньше 14 дней", year["mild_n"], autumn["mild_n"], "int"),
        ("Актуальные уже с фактом", year["active_fact"], autumn["active_fact"], "int"),
        ("Отменённые, позиций", year["cancel_n"], autumn["cancel_n"], "int"),
        ("Отменённые, сумма", year["cancel_sale"], autumn["cancel_sale"], "money"),
        ("Отменённые, оплачено", year["cancel_paid"], autumn["cancel_paid"], "money"),
        ("Возвраты, позиций", year["refund_n"], autumn["refund_n"], "int"),
        ("Возвраты, сумма", year["refund_sale"], autumn["refund_sale"], "money"),
        ("Возвраты, оплачено", year["refund_paid"], autumn["refund_paid"], "money"),
        ("Повторы вне сумм", year["shadow_n"], autumn["shadow_n"], "int"),
    ]
    for offset, (label, left, right, kind) in enumerate(rows):
        excel_row = start + 1 + offset
        label_cell = ws.cell(excel_row, 1, label)
        label_cell.font = bold_font if "Сильно" in label or label.startswith("Сумма") or label.startswith("Оплачено") else label_font
        label_cell.alignment = center
        label_cell.border = thin
        for col, value in ((2, left), (3, right)):
            cell = ws.cell(excel_row, col, value)
            apply_value(cell, kind)
            cell.font = bold_font if "Сильно" in label or label in ("Сумма заказов, USD", "Оплачено клиентом, USD", "Остаток к оплате, USD") else label_font
        if "Дебитор" in label:
            tone = late_fill
        elif "Кредитор" in label:
            tone = warn_fill
        elif "Сильно" in label:
            tone = late_fill
        elif label in ("Сумма заказов, USD", "Оплачено клиентом, USD", "Остаток к оплате, USD", "Средний фактический срок, дн."):
            tone = total_fill
        else:
            tone = None
        if tone is not None:
            for col in range(1, 4):
                ws.cell(excel_row, col).fill = tone
    return start + len(rows)


def write_headline(ws, year, autumn, year_debt, autumn_debt):
    cards = [
        (1, "E8F6F8", NAVY, "Сумма заказов", year["sale"], autumn["sale"], '#,##0', "без отмен и возвратов", f"{year['book_n']} поз. · {year['invoices']} счетов"),
        (3, "E5F6EC", "1D6B45", "Оплачено клиентом", year["paid"], autumn["paid"], '#,##0', "первая группа + завершающий", "деньги, которые уже пришли"),
        (5, "FFF6E8", "8A5A12", "Остаток клиенту", year["rem"], autumn["rem"], '#,##0', "столбец остатка к оплате", "по закрытым и актуальным"),
        (7, "F4FAFB", NAVY, "Средний срок", year["lead_avg"], autumn["lead_avg"], '0.0" дн."', f"медиана {year['lead_med']} · {year['lead_n']} поз.", "без склада и без lead time > 5"),
    ]
    for col, color, edge, title, value, autumn_value, fmt, hint, foot in cards:
        fill = PatternFill("solid", fgColor=color)
        fill_block(ws, 4, col, 5, 2, fill, edge)
        put(ws, 4, col, 2, title, card_title)
        number = put(ws, 5, col, 2, value, big_font, fmt)
        number.font = Font(name="Calibri", bold=True, color=edge, size=22)
        put(ws, 6, col, 2, hint, muted_font)
        put(ws, 7, col, 2, foot, muted_font)
    captions = [
        (1, f"осень {autumn['sale']:,.0f} USD".replace(",", " ")),
        (3, f"осень {autumn['paid']:,.0f} USD".replace(",", " ")),
        (5, f"осень {autumn['rem']:,.0f} USD".replace(",", " ")),
        (7, f"осень {autumn['lead_avg']:.1f} дн."),
    ]
    for col, text in captions:
        put(ws, 8, col, 2, text, Font(name="Calibri", bold=True, color=NAVY, size=12))

    ar, adv = year_debt["ar"], year_debt["adv"]
    ar_a, adv_a = autumn_debt["ar"], autumn_debt["adv"]
    fill_block(ws, 10, 1, 7, 4, PatternFill("solid", fgColor="FDE8E4"), "9C2F1A")
    fill_block(ws, 10, 5, 7, 4, PatternFill("solid", fgColor="FFF4E0"), "8A5A12")
    put(ws, 10, 1, 4, "ДЕБИТОРСКАЯ ЗАДОЛЖЕННОСТЬ", debt_title)
    put(ws, 10, 5, 4, "КРЕДИТОРСКАЯ ЗАДОЛЖЕННОСТЬ", advance_title)
    put(ws, 11, 1, 4, "Уже отгружено, оплата в наш адрес ещё не закрыта", muted_font)
    put(ws, 11, 5, 4, "Оплачено частично или полностью, ещё не отгружено", muted_font)
    put(ws, 12, 1, 4, ar["amount"], Font(name="Calibri", bold=True, color="9C2F1A", size=26), '#,##0" USD"')
    put(ws, 12, 5, 4, adv["amount"], Font(name="Calibri", bold=True, color="8A5A12", size=26), '#,##0" USD"')
    put(ws, 13, 1, 4, f"{ar['n']} позиций · без оплаты {ar['unpaid']} · частично {ar['partial']}", label_font)
    put(ws, 13, 5, 4, f"{adv['n']} позиций · частично {adv['partial']} · полностью {adv['full']}", label_font)
    put(ws, 14, 1, 4, f"осень {ar_a['amount']:,.0f} USD · {ar_a['n']} поз.".replace(",", " "), bold_font)
    put(ws, 14, 5, 4, f"осень {adv_a['amount']:,.0f} USD · {adv_a['n']} поз.".replace(",", " "), bold_font)
    put(ws, 15, 1, 4, "Сумма блока — остаток к оплате клиентом", muted_font)
    put(ws, 15, 5, 4, f"Сумма блока — уже полученные деньги · заказы на {adv['sale']:,.0f} USD".replace(",", " "), muted_font)
    for col, target, label in (
        (1, "Дебиторка 2026", "Список 2026"),
        (3, "Дебиторка осень", "Список осени"),
        (5, "Кредиторка 2026", "Список 2026"),
        (7, "Кредиторка осень", "Список осени"),
    ):
        link = ws.cell(16, col, label)
        link.font = Font(name="Calibri", color="1F4E79", size=11, underline="single", bold=True)
        link.alignment = center
        link.hyperlink = Hyperlink(ref=link.coordinate, location=f"'{target}'!A1")
    for row in range(4, 9):
        ws.row_dimensions[row].height = 20
    ws.row_dimensions[5].height = 30
    ws.row_dimensions[12].height = 34
    for row in (10, 11, 13, 14, 15, 16):
        ws.row_dimensions[row].height = 18


def write_summary(ws, year, autumn, method, year_debt, autumn_debt):
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Utair · сводка по клиенту"
    ws["A1"].font = title_font
    ws.merge_cells("A1:H1")
    ws["A2"] = (
        "Заказы, взятые в работу в 2026 году. Осень и декабрь — с 1 сентября по 31 декабря. "
        "Срез просрочки — 8 декабря 2026. Деньги в USD."
    )
    ws["A2"].font = muted_font
    ws["A2"].alignment = wrap
    ws.merge_cells("A2:H2")
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 32
    for letter, width in {
        "A": 28, "B": 16, "C": 24, "D": 16, "E": 24, "F": 16, "G": 20, "H": 16, "J": 28, "K": 58
    }.items():
        ws.column_dimensions[letter].width = width

    write_headline(ws, year, autumn, year_debt, autumn_debt)
    ws.cell(18, 1, "Подробно").font = section_font
    ws.merge_cells("A18:C18")
    end = kpi_block(ws, 19, year, autumn, year_debt, autumn_debt)

    note_row = end + 2
    ws.cell(note_row, 1, "Как посчитано").font = section_font
    for index, paragraph in enumerate(method):
        cell = ws.cell(note_row + 1 + index, 1, paragraph)
        cell.font = label_font
        cell.alignment = wrap
        ws.merge_cells(start_row=note_row + 1 + index, start_column=1, end_row=note_row + 1 + index, end_column=8)
        ws.row_dimensions[note_row + 1 + index].height = 36

    month_row = note_row + len(method) + 3
    ws.cell(month_row, 1, "По месяцам взятия в работу, весь 2026").font = section_font
    month_headers = ["Месяц", "Позиций", "Сумма, USD", "Оплачено, USD", "Остаток, USD", "С фактом", "Средний срок, дн."]
    for col, name in enumerate(month_headers, 1):
        style_header(ws.cell(month_row + 1, col, name))
    for offset, item in enumerate(year["months"]):
        excel_row = month_row + 2 + offset
        values = [
            (item["label"], "text"),
            (item["n"], "int"),
            (item["sale"], "money"),
            (item["paid"], "money"),
            (item["rem"], "money"),
            (item["lead_n"], "int"),
            (item["lead_avg"], "days"),
        ]
        for col, (value, kind) in enumerate(values, 1):
            cell = ws.cell(excel_row, col, value)
            apply_value(cell, kind)
    ws.cell(
        month_row + 2 + len(year["months"]) + 1,
        1,
        "Месяц — дата взятия в работу. Средний срок только по позициям этого месяца, у которых уже есть фактическая дата.",
    ).font = muted_font

    status_row = month_row + len(year["months"]) + 5
    ws.cell(status_row, 1, "Актуальные по статусам").font = section_font
    for col, name in enumerate(["Статус", "Весь 2026, поз.", "Весь 2026, сумма", "Осень, поз.", "Осень, сумма"], 1):
        style_header(ws.cell(status_row + 1, col, name))
    autumn_by_status = {item["status"]: item for item in autumn["statuses"]}
    statuses = []
    seen = set()
    for item in year["statuses"] + autumn["statuses"]:
        if item["status"] not in seen:
            statuses.append(item["status"])
            seen.add(item["status"])
    year_by_status = {item["status"]: item for item in year["statuses"]}
    for offset, status in enumerate(statuses):
        excel_row = status_row + 2 + offset
        left = year_by_status.get(status, {"n": 0, "sale": 0})
        right = autumn_by_status.get(status, {"n": 0, "sale": 0})
        values = [(status, "text"), (left["n"], "int"), (left["sale"], "money"), (right["n"], "int"), (right["sale"], "money")]
        for col, (value, kind) in enumerate(values, 1):
            cell = ws.cell(excel_row, col, value)
            apply_value(cell, kind)

    ws.oddHeader.left.text = "Utair · сводка 2026"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.tabColor = NAVY


def add_sheet_list(ws):
    ws["J4"] = "Листы"
    ws["J4"].font = section_font
    links = [
        ("Дебиторка 2026", "Отгружено, клиент ещё должен"),
        ("Дебиторка осень", "Та же дебиторка за сентябрь–декабрь"),
        ("Кредиторка 2026", "Оплачено нам, ещё не отгружено"),
        ("Кредиторка осень", "Те же авансы за сентябрь–декабрь"),
        ("Заказы 2026", "Все позиции, взятые в работу в 2026"),
        ("Заказы осень+дек", "Те же поля, только сентябрь–декабрь"),
        ("Сроки 2026", "Позиции, из которых посчитан средний срок"),
        ("Сроки осень+дек", "Средний срок осени и декабря"),
        ("Просрочка 2026", "Актуальные без факта, план уже прошёл"),
        ("Просрочка осень+дек", "То же за осень и декабрь"),
        ("Оплаты 2026", "Даты и суммы платежей клиента"),
        ("Оплаты осень+дек", "Платежи осени и декабря"),
        ("Актуальные 2026", "Любой статус, кроме FINISHED, отмены и возврата"),
        ("Актуальные осень+дек", "Актуальные, взятые с сентября"),
        ("Отменённые", "5 CANCELLED и 7 REFUND за оба периода"),
        ("Повторы вне сумм", "Вторые строки одного счёта, в итог не входят"),
    ]
    for offset, (name, about) in enumerate(links):
        cell = ws.cell(5 + offset, 10, name)
        cell.font = link_font
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{name}'!A1")
        cell.alignment = center
        about_cell = ws.cell(5 + offset, 11, about)
        about_cell.font = muted_font
        about_cell.alignment = center


def build(rows, year_kpis, autumn_kpis, method):
    prepared = [prepare(row) for row in rows]
    year = prepared
    autumn = [row for row in prepared if row["month"] >= 9]
    year_debt = debt_pack(year)
    autumn_debt = debt_pack(autumn)

    book = Workbook()
    summary = book.active
    summary.title = "Сводка"
    write_summary(summary, year_kpis, autumn_kpis, method, year_debt, autumn_debt)

    def dated(part, key):
        return sorted(part, key=lambda row: (row[key] is None, -(row[key] or 0), row["start"] or ""))

    sheets = [
        (
            "Дебиторка 2026",
            sorted(year_debt["ar"]["rows"], key=lambda row: -row["rem"]),
            "Дебиторская задолженность · весь 2026",
            "Уже отгружено (есть фактическая дата или статус 3 SHIPPED), остаток к оплате клиентом больше нуля. Сумма задолженности — столбец «Остаток». Отмены и возвраты не входят.",
        ),
        (
            "Дебиторка осень",
            sorted(autumn_debt["ar"]["rows"], key=lambda row: -row["rem"]),
            "Дебиторская задолженность · осень и декабрь 2026",
            "Те же правила. Дата взятия в работу с 1 сентября по 31 декабря.",
        ),
        (
            "Кредиторка 2026",
            sorted(year_debt["adv"]["rows"], key=lambda row: -row["paid"]),
            "Кредиторская задолженность · весь 2026",
            "Оплачено частично или полностью, фактической даты нет и статус не SHIPPED. Сумма блока на сводке — уже полученные деньги, столбец «Оплачено».",
        ),
        (
            "Кредиторка осень",
            sorted(autumn_debt["adv"]["rows"], key=lambda row: -row["paid"]),
            "Кредиторская задолженность · осень и декабрь 2026",
            "Те же правила. Дата взятия в работу с 1 сентября по 31 декабря.",
        ),
        (
            "Заказы 2026",
            year,
            "Все позиции Utair, взятые в работу в 2026 году",
            "Фильтр в заголовке. Красным и жёлтым подсвечены актуальные заказы без фактической даты, у которых крайняя дата уже прошла. «В итогах = нет» — повтор одного счёта, в суммы не входит.",
        ),
        (
            "Заказы осень+дек",
            autumn,
            "Позиции, взятые в работу с 1 сентября по 31 декабря 2026",
            "Тот же состав столбцов, что на листе «Заказы 2026».",
        ),
        (
            "Сроки 2026",
            sorted([row for row in year if row["in_lead"]], key=lambda row: -(row["days_fact"] or 0)),
            "Позиции, из которых посчитан средний срок за 2026",
            "Есть фактическая дата, срок от нуля дней, статус не отмена и не возврат. Сюда входят и 4 FINISHED, и отгруженные. Продажа со склада и Lead time больше 5 не входят.",
        ),
        (
            "Сроки осень+дек",
            sorted([row for row in autumn if row["in_lead"]], key=lambda row: -(row["days_fact"] or 0)),
            "Позиции среднего срока за осень и декабрь 2026",
            "Те же правила, включая исключение склада и Lead time больше 5. Дата взятия в работу с 1 сентября по 31 декабря.",
        ),
        (
            "Просрочка 2026",
            dated([row for row in year if row["overdue"]], "slip_open"),
            "Актуальные заказы без фактической даты, крайняя дата уже прошла",
            "Класс «14+ дней» — сильно просрочены на 8 декабря 2026. «До 14 дней» — небольшое отставание. Статусы 3 SHIPPED без факта тоже здесь, если план прошёл.",
        ),
        (
            "Просрочка осень+дек",
            dated([row for row in autumn if row["overdue"]], "slip_open"),
            "Просрочка по заказам, взятым с сентября по декабрь 2026",
            "Те же правила, что на листе «Просрочка 2026».",
        ),
        (
            "Оплаты 2026",
            [row for row in year if row["count_money"]],
            "Оплаты клиента по позициям 2026, которые входят в суммы",
            "Оплачено = платёж 1 + платёж 2. Остаток — столбец «остаток к оплате клиентом». По закрытым и актуальным оплачено + остаток = сумма заказа.",
        ),
        (
            "Оплаты осень+дек",
            [row for row in autumn if row["count_money"]],
            "Оплаты по заказам осени и декабря",
            "Те же столбцы. Отменённые и возвраты включены отдельными строками, их сумма не входит в «сумму заказов» на листе «Сводка».",
        ),
        (
            "Актуальные 2026",
            [row for row in year if row["bucket"] == "active" and row["count_money"]],
            "Актуальные заказы 2026",
            "Любой статус, кроме 4 FINISHED, 5 CANCELLED и 7 REFUND.",
        ),
        (
            "Актуальные осень+дек",
            [row for row in autumn if row["bucket"] == "active" and row["count_money"]],
            "Актуальные заказы, взятые с сентября по декабрь 2026",
            "Те же правила статуса.",
        ),
        (
            "Отменённые",
            [row for row in year if row["count_money"] and row["bucket"] in ("cancelled", "refund")],
            "Отменённые и возвраты за 2026",
            "Осенние строки тоже здесь: отфильтруйте «Взят в работу» с 01.09.2026. В сумму заказов на сводке эти строки не входят.",
        ),
        (
            "Повторы вне сумм",
            [row for row in year if row["shadow"]],
            "Повторы одного счёта и P/N",
            "Сумма и оплата уже учтены в другой строке. Поэтому здесь «В итогах» = нет.",
        ),
    ]
    for name, part, title, note in sheets:
        ws = book.create_sheet(name)
        write_orders(ws, part, title, note)
        if name.startswith("Просрочка") or name.startswith("Дебиторка"):
            ws.sheet_properties.tabColor = "9C2F1A"
        elif name.startswith("Кредиторка"):
            ws.sheet_properties.tabColor = "8A5A12"
        elif name.startswith("Сроки"):
            ws.sheet_properties.tabColor = "1D6B45"
        elif name.startswith("Отмен"):
            ws.sheet_properties.tabColor = "8A5A12"
        elif name.startswith("Оплаты"):
            ws.sheet_properties.tabColor = "022F40"

    add_sheet_list(summary)
    book.properties.title = "Utair · сводка 2026"
    book.properties.creator = "FastAir"
    OUT.parent.mkdir(parents=True, exist_ok=True)
    book.save(OUT)
    return OUT


def main():
    summary = load_summary()
    source = summary.DEFAULT_XLSX
    rows, meta = summary.load_rows(source)
    summary.mark_shadows(rows)
    summary.tie_rounding(rows)
    summary.mark_flags(rows)
    _year_rows, year_kpis = summary.period_payload(rows, lambda row: True)
    _autumn_rows, autumn_kpis = summary.period_payload(rows, lambda row: row["month"] >= 9)
    method = summary.build_method(meta, year_kpis["shadow_n"])
    # Drop the HTML-only sentence about the on-page threshold switch.
    method[2] = (
        f"Актуальный заказ — любой статус, кроме 4 FINISHED, 5 CANCELLED и 7 REFUND. "
        f"Сильно просрочен на срезе {summary.AS_OF.strftime('%d.%m.%Y')}: актуальный, без фактической даты, "
        f"и крайняя дата была {summary.STRONG_DAYS} дней назад или раньше. "
        "Позиции 3 SHIPPED без фактической даты в средний срок не попадают и, если план уже прошёл, стоят на листе просрочки."
    )
    method.append(
        "Дебиторская задолженность — уже отгруженные позиции (есть фактическая дата или статус 3 SHIPPED), "
        "кроме отменённых и возвратов, по которым остаток к оплате клиентом больше нуля. Сумма — этот остаток. "
        "Кредиторская задолженность — аванс клиента: оплаты уже есть, а отгрузки ещё нет "
        "(нет фактической даты и статус не SHIPPED). Сумма — уже полученные деньги. "
        "Повторы одного счёта в обе суммы не входят."
    )
    path = build(rows, year_kpis, autumn_kpis, method)
    print(f"wrote {path} bytes {path.stat().st_size}")
    print(f"year sale {year_kpis['sale']} paid {year_kpis['paid']} rem {year_kpis['rem']} lead {year_kpis['lead_avg']}")
    print(f"autumn sale {autumn_kpis['sale']} strong {autumn_kpis['strong_n']}")


if __name__ == "__main__":
    main()
