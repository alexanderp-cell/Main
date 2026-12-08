#!/usr/bin/env python3
"""Utair client summary for 2026, plus autumn+December.

Source columns (TAZ / ut.xlsx):
  Q  date the order was taken into work
  V  promised delivery date (крайняя дата поставки)
  W  actual delivery date
  AH–AL client payments: first date, first amount, final date, final amount, balance

Scope: client Utair, work-start date in 2026.
Autumn view: work-start in September–December 2026.

Lead time (actual) = W − Q, in days. The average includes every non-cancelled
row that has both dates, so FINISHED and shipped-but-not-closed sit together.
Warehouse sales (column X, «продажа со склада») and rows whose column S lead
time is a number above 5 are left out of that average.
Promised lead time = V − Q. Lateness vs plan = W − V for delivered rows, and
as-of date − V for rows that are still open.

Active = any status other than FINISHED, CANCELLED and REFUND.
"""

from __future__ import annotations

import json
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from statistics import mean, median

AS_OF = date(2026, 12, 8)
STRONG_DAYS = 14

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "apps" / "utair-summary" / "index.html"
DEFAULT_XLSX = Path(
    "/home/ubuntu/.cursor/projects/agent-repos-Main/uploads/ut_1565.xlsx"
)

MONTHS = [
    "",
    "январь",
    "февраль",
    "март",
    "апрель",
    "май",
    "июнь",
    "июль",
    "август",
    "сентябрь",
    "октябрь",
    "ноябрь",
    "декабрь",
]


def as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def as_num(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    return None


def money_or_zero(value):
    number = as_num(value)
    return 0.0 if number is None else number


def text(value):
    if value is None:
        return ""
    return " ".join(str(value).replace("\n", " ").split())


def iso(value):
    found = as_date(value)
    return found.isoformat() if found else None


def days_between(start, end):
    if start is None or end is None:
        return None
    return (end - start).days


def bucket_of(status: str) -> str:
    upper = status.upper()
    if "FINISHED" in upper:
        return "finished"
    if "CANCEL" in upper:
        return "cancelled"
    if "REFUND" in upper:
        return "refund"
    return "active"


def lead_number(value):
    """Largest figure in column S. Excel sometimes stores 6 as 1900-01-06."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, datetime):
        if value.year == 1900 and value.month == 1:
            return float(value.day)
        return None
    if isinstance(value, (int, float)):
        return float(value)
    found = [float(piece.replace(",", ".")) for piece in re.findall(r"\d+(?:[.,]\d+)?", str(value))]
    if not found:
        return None
    return max(found)


def lead_label(value) -> str:
    if isinstance(value, datetime):
        number = lead_number(value)
        if number is not None:
            return str(int(number)) if number.is_integer() else str(number)
        return value.strftime("%d.%m.%Y")
    if value is None:
        return ""
    return text(value)


def warehouse_sale(row) -> bool:
    supply = row.get("supply", "").lower().replace("ё", "е")
    return "со склада" in supply


def long_catalog_lead(row) -> bool:
    number = row.get("lead_num")
    return number is not None and number > 5


def load_rows(path: Path):
    import openpyxl

    workbook = openpyxl.load_workbook(path, data_only=True)
    sheet = workbook.active
    skipped_no_start = 0
    skipped_other_year = 0
    skipped_client = 0
    records = []
    for raw in sheet.iter_rows(min_row=2, values_only=True):
        if all(cell is None for cell in raw):
            continue
        client = text(raw[6])
        if "utair" not in client.lower():
            skipped_client += 1
            continue
        start = as_date(raw[16])
        if start is None:
            skipped_no_start += 1
            continue
        if start.year != 2026:
            skipped_other_year += 1
            continue
        status = text(raw[4]) or "—"
        plan = as_date(raw[21])
        fact = as_date(raw[22])
        sale = money_or_zero(raw[33])
        pay1 = money_or_zero(raw[44])
        pay2 = money_or_zero(raw[46])
        rem_raw = as_num(raw[47])
        rem = 0.0 if rem_raw is None else rem_raw
        days_fact = days_between(start, fact)
        days_plan = days_between(start, plan)
        slip_fact = days_between(plan, fact)
        slip_open = None
        if fact is None and plan is not None and plan < AS_OF:
            slip_open = (AS_OF - plan).days
        unit = text(raw[28])
        comment = text(raw[5])
        records.append(
            {
                "inv": text(raw[0]) or "—",
                "pn": text(raw[10]) or "—",
                "desc": text(raw[12]),
                "qty": as_num(raw[13]),
                "cat": text(raw[15]) or "—",
                "status": status,
                "bucket": bucket_of(status),
                "supplier": text(raw[25]) or "—",
                "ac": text(raw[9]) or "—",
                "buyer": text(raw[3]) or "—",
                "po": text(raw[27]) or "—",
                "sn": text(raw[29]),
                "unit": unit,
                "comment": comment,
                "start": start.isoformat(),
                "plan": plan.isoformat() if plan else None,
                "fact": fact.isoformat() if fact else None,
                "month": start.month,
                "days_fact": days_fact,
                "days_plan": days_plan if days_plan is not None and days_plan >= 0 else None,
                "slip_fact": slip_fact,
                "slip_open": slip_open,
                "sale": round(sale, 2),
                "pay1": round(pay1, 2),
                "pay2": round(pay2, 2),
                "paid": round(pay1 + pay2, 2),
                "rem": round(rem, 2),
                "pay1d": iso(raw[43]),
                "pay2d": iso(raw[45]),
                "pay_type": text(raw[42]) or "—",
                "supply": text(raw[23]),
                "lead": lead_label(raw[18]),
                "lead_num": lead_number(raw[18]),
                "prio": text(raw[20]),
                "count_money": True,
                "in_lead": False,
                "overdue": None,
                "shadow": False,
                "note": "",
            }
        )
    meta = {
        "skipped_no_start": skipped_no_start,
        "skipped_other_year": skipped_other_year,
        "skipped_client": skipped_client,
        "source_rows": len(records),
    }
    return records, meta


def _cancelled_attempt(row) -> bool:
    blob = f"{row['unit']} {row['comment']} {row['po']}".lower()
    return "cancel" in blob or "refund" in blob


def mark_shadows(rows):
    """Drop repeated commercial amounts that the sheet copied onto a second line."""
    groups = defaultdict(list)
    for row in rows:
        groups[(row["inv"], row["pn"], row["sale"])].append(row)

    for group in groups.values():
        if len(group) < 2:
            continue
        live = [row for row in group if row["bucket"] in ("active", "finished")]
        dead = [row for row in group if row["bucket"] in ("cancelled", "refund")]
        if live and dead:
            for row in dead:
                if row["paid"] == 0 and row["rem"] == 0:
                    row["count_money"] = False
                    row["shadow"] = True
                    row["note"] = (
                        "Отменённая попытка по тому же счёту и P/N. "
                        "Сумма заказа учтена в живой строке."
                    )

        clusters = defaultdict(list)
        for row in group:
            if not row["count_money"]:
                continue
            key = (row["qty"], row["pay1"], row["pay2"], row["rem"])
            clusters[key].append(row)
        for cluster in clusters.values():
            if len(cluster) < 2:
                continue
            delivered = [row for row in cluster if row["fact"]]
            still_open = [row for row in cluster if not row["fact"]]
            if delivered and still_open:
                for row in still_open:
                    row["count_money"] = False
                    row["shadow"] = True
                    row["note"] = (
                        "Перезаказ по тому же счёту и P/N. Сумма и оплата "
                        "учтены в строке, у которой уже есть фактическая дата."
                    )
                continue
            if still_open and not delivered:
                primary_pool = [row for row in still_open if not _cancelled_attempt(row)]
                primary = primary_pool[0] if primary_pool else still_open[0]
                extras = [row for row in still_open if row is not primary]
                if not extras:
                    continue
                if not any(_cancelled_attempt(row) for row in still_open):
                    continue
                for row in extras:
                    row["count_money"] = False
                    row["shadow"] = True
                    row["note"] = (
                        "Повтор открытой строки по тому же счёту и P/N "
                        "(в коде позиции есть отмена). Сумма и оплата учтены один раз."
                    )


def tie_rounding(rows):
    """One source row splits a cent across the two payment halves."""
    for row in rows:
        if not row["count_money"] or row["bucket"] not in ("active", "finished"):
            continue
        gap = round(row["sale"] - row["paid"] - row["rem"], 2)
        if gap and abs(gap) <= 0.02:
            row["rem"] = round(row["sale"] - row["paid"], 2)


def mark_flags(rows):
    for row in rows:
        in_book = row["count_money"] and row["bucket"] in ("active", "finished")
        fact_days = row["days_fact"]
        row["in_lead"] = bool(
            in_book
            and fact_days is not None
            and fact_days >= 0
            and row["fact"]
            and not warehouse_sale(row)
            and not long_catalog_lead(row)
        )
        row["overdue"] = None
        if (
            row["bucket"] == "active"
            and row["count_money"]
            and not row["fact"]
            and row["slip_open"] is not None
        ):
            if row["slip_open"] >= STRONG_DAYS:
                row["overdue"] = "strong"
            elif row["slip_open"] >= 1:
                row["overdue"] = "mild"


def _avg(values):
    if not values:
        return None
    return round(mean(values), 1)


def _med(values):
    if not values:
        return None
    return round(float(median(values)), 1)


def aggregate(rows):
    book = [row for row in rows if row["count_money"] and row["bucket"] in ("active", "finished")]
    cancelled = [row for row in rows if row["count_money"] and row["bucket"] == "cancelled"]
    refunds = [row for row in rows if row["count_money"] and row["bucket"] == "refund"]
    lead_pool = [
        row
        for row in rows
        if row["count_money"]
        and row["bucket"] in ("active", "finished")
        and row["fact"]
        and row["days_fact"] is not None
        and row["days_fact"] >= 0
    ]
    skip_stock = [row for row in lead_pool if warehouse_sale(row)]
    skip_long = [row for row in lead_pool if not warehouse_sale(row) and long_catalog_lead(row)]
    lead = [row for row in rows if row["in_lead"]]
    if len(lead) + len(skip_stock) + len(skip_long) != len(lead_pool):
        raise SystemExit("lead exclusion does not match the rows that have a fact date")
    strong = [row for row in rows if row["overdue"] == "strong"]
    mild = [row for row in rows if row["overdue"] == "mild"]
    active = [row for row in book if row["bucket"] == "active"]
    finished = [row for row in book if row["bucket"] == "finished"]

    def total(part, key):
        return round(sum(row[key] for row in part), 2)

    lead_days = [row["days_fact"] for row in lead]
    plan_days = [row["days_plan"] for row in lead if row["days_plan"] is not None]
    slip_days = [row["slip_fact"] for row in lead if row["slip_fact"] is not None]
    on_time_base = [row for row in lead if row["slip_fact"] is not None]
    on_time = [row for row in on_time_base if row["slip_fact"] <= 0]

    def cat_stats(name):
        part = [row["days_fact"] for row in lead if row["cat"] == name]
        return {"avg": _avg(part), "med": _med(part), "n": len(part)}

    stk = [row["days_fact"] for row in lead if row["lead"].upper() == "STK"]
    not_closed = [row for row in lead if row["bucket"] != "finished"]
    not_closed_days = [row["days_fact"] for row in not_closed]

    active_fact = [row for row in active if row["fact"]]
    active_ok = [
        row
        for row in active
        if not row["fact"] and row["overdue"] is None
    ]

    def status_rows(part):
        grouped = defaultdict(list)
        for row in part:
            grouped[row["status"]].append(row)
        items = []
        for status, group in sorted(grouped.items(), key=lambda item: (-len(item[1]), item[0])):
            items.append(
                {
                    "status": status,
                    "n": len(group),
                    "sale": total(group, "sale"),
                    "paid": total(group, "paid"),
                    "rem": total(group, "rem"),
                }
            )
        return items

    months = []
    for month in range(1, 13):
        part = [row for row in book if row["month"] == month]
        delivered = [row for row in lead if row["month"] == month]
        if not part and not delivered:
            continue
        months.append(
            {
                "month": month,
                "label": MONTHS[month],
                "n": len(part),
                "sale": total(part, "sale"),
                "paid": total(part, "paid"),
                "rem": total(part, "rem"),
                "lead_n": len(delivered),
                "lead_avg": _avg([row["days_fact"] for row in delivered]),
            }
        )

    invoices = {row["inv"] for row in book if row["inv"] != "—"}
    return {
        "lines": len(rows),
        "book_n": len(book),
        "invoices": len(invoices),
        "sale": total(book, "sale"),
        "paid": total(book, "paid"),
        "rem": total(book, "rem"),
        "finished_n": len(finished),
        "finished_sale": total(finished, "sale"),
        "finished_paid": total(finished, "paid"),
        "finished_rem": total(finished, "rem"),
        "active_n": len(active),
        "active_sale": total(active, "sale"),
        "active_paid": total(active, "paid"),
        "active_rem": total(active, "rem"),
        "active_ok": len(active_ok),
        "active_fact": len(active_fact),
        "cancel_n": len(cancelled),
        "cancel_sale": total(cancelled, "sale"),
        "cancel_paid": total(cancelled, "paid"),
        "refund_n": len(refunds),
        "refund_sale": total(refunds, "sale"),
        "refund_paid": total(refunds, "paid"),
        "shadow_n": sum(1 for row in rows if row["shadow"]),
        "lead_n": len(lead),
        "lead_skip_stock_n": len(skip_stock),
        "lead_skip_long_n": len(skip_long),
        "lead_avg": _avg(lead_days),
        "lead_med": _med(lead_days),
        "plan_avg": _avg(plan_days),
        "plan_n": len(plan_days),
        "slip_avg": _avg(slip_days),
        "slip_med": _med(slip_days),
        "ontime_n": len(on_time),
        "ontime_base": len(on_time_base),
        "ontime_pct": round(100 * len(on_time) / len(on_time_base), 1) if on_time_base else None,
        "rotable": cat_stats("ROTABLE"),
        "expendable": cat_stats("EXPENDABLE"),
        "stk_avg": _avg(stk),
        "stk_n": len(stk),
        "open_ship_n": len(not_closed),
        "open_ship_avg": _avg(not_closed_days),
        "strong_n": len(strong),
        "strong_sale": total(strong, "sale"),
        "strong_paid": total(strong, "paid"),
        "strong_rem": total(strong, "rem"),
        "strong_prio": sum(1 for row in strong if "PRIORITY" in row["prio"].upper()),
        "mild_n": len(mild),
        "mild_sale": total(mild, "sale"),
        "statuses": status_rows(active),
        "months": months,
    }


def assert_consistent(rows, kpis):
    book = [row for row in rows if row["count_money"] and row["bucket"] in ("active", "finished")]
    gaps = []
    for row in book:
        gap = round(row["sale"] - row["paid"] - row["rem"], 2)
        if abs(gap) > 0.05:
            gaps.append((row["inv"], row["pn"], row["status"], gap))
    if gaps:
        raise SystemExit(f"sale != paid + balance on {len(gaps)} rows, e.g. {gaps[:5]}")
    if abs(sum(row["sale"] for row in book) - kpis["sale"]) > 0.05:
        raise SystemExit("sale kpi drift")
    if abs(kpis["paid"] + kpis["rem"] - kpis["sale"]) > 0.001:
        raise SystemExit("paid + balance != sale")
    if kpis["active_ok"] + kpis["mild_n"] + kpis["strong_n"] + kpis["active_fact"] != kpis["active_n"]:
        raise SystemExit(
            "active split does not add up: "
            f"{kpis['active_ok']}+{kpis['mild_n']}+{kpis['strong_n']}+{kpis['active_fact']} != {kpis['active_n']}"
        )
    for row in rows:
        if row["overdue"] and (row["fact"] or row["bucket"] != "active" or not row["count_money"]):
            raise SystemExit(f"bad overdue flag {row['inv']} {row['pn']}")
        if row["in_lead"] and (
            not row["fact"]
            or not row["count_money"]
            or warehouse_sale(row)
            or long_catalog_lead(row)
        ):
            raise SystemExit(f"bad lead flag {row['inv']} {row['pn']}")
    month_sale = round(sum(item["sale"] for item in kpis["months"]), 2)
    if abs(month_sale - kpis["sale"]) > 0.05:
        raise SystemExit(f"month sale {month_sale} != {kpis['sale']}")


def period_payload(all_rows, predicate):
    chosen = [row for row in all_rows if predicate(row)]
    kpis = aggregate(chosen)
    assert_consistent(chosen, kpis)
    return chosen, kpis


HTML = r"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>Utair — сводка по клиенту, 2026</title>
<style>
:root {
  --bg:#e7ecef; --card:#fff; --ink:#202020; --muted:#5c6b73;
  --navy:#022f40; --cyan:#d5fbff; --line:#d5dee3; --zebra:#f4fafb;
  --late:#9c2f1a; --late-bg:#fde8e4; --warn:#8a5a12; --warn-bg:#fff4e0;
  --ok:#1d6b45;
}
* { box-sizing:border-box; }
body {
  margin:0; color:var(--ink); background:var(--bg);
  font-family: Arial, Calibri, Helvetica, sans-serif; line-height:1.45;
}
.topbar { background:var(--navy); color:#fff; }
.top-inner, .wrap { max-width:1180px; margin:0 auto; padding:22px 20px; }
.top-inner { padding-bottom:16px; }
.brand {
  display:inline-block; background:var(--cyan); color:var(--navy);
  font-size:12px; letter-spacing:.12em; text-transform:uppercase;
  font-weight:700; padding:5px 10px; margin-bottom:12px;
}
h1 { margin:0 0 6px; font-size:28px; font-weight:700; }
.sub { margin:0 0 14px; color:#d5fbff; font-size:14px; }
.switch, .jump { display:flex; flex-wrap:wrap; gap:8px; }
.switch { margin-bottom:12px; }
.switch button, .jump button {
  border:1px solid rgba(213,251,255,.7); background:transparent; color:#fff;
  border-radius:999px; padding:8px 14px; font-weight:700; cursor:pointer; font-size:14px;
}
.switch button.on { background:var(--cyan); color:var(--navy); border-color:var(--cyan); }
.jump button { font-weight:600; font-size:13px; padding:6px 10px; }
.wrap { padding-top:18px; padding-bottom:64px; }
.kpis { display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:10px; margin-bottom:12px; }
.kpi { background:var(--card); border:1px solid var(--line); border-radius:8px; padding:12px 14px; }
.kpi.alert { border-color:#e7b2a8; background:#fff8f6; }
.label { font-size:11px; text-transform:uppercase; letter-spacing:.04em; color:#757575; }
.kpi .value, .split .value { font-weight:700; margin-top:4px; color:var(--navy); font-variant-numeric:tabular-nums; }
.kpi .value { font-size:22px; }
.split .value { font-size:20px; }
table.totals tbody tr:nth-child(3) td { font-weight:700; background:#e8f2f5; }
.kpi .muted, .note, .hint, .method { color:var(--muted); font-size:13px; }
.note {
  background:#f7fbfc; border:1px solid var(--line); border-radius:8px;
  padding:10px 14px; margin-bottom:14px;
}
.card { background:var(--card); border:1px solid var(--line); border-radius:8px; padding:16px; margin:12px 0; }
.card.alert { border-color:#e7b2a8; }
.card h2 { margin:0 0 8px; font-size:18px; color:var(--navy); }
.split { display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:10px; margin:10px 0 12px; }
.split div { background:#f7fbfc; border:1px solid #e1ebef; border-radius:8px; padding:10px 12px; }
.split .value { font-size:20px; }
.table-wrap { overflow:auto; max-height:560px; border:1px solid var(--line); border-radius:8px; }
table { width:100%; border-collapse:collapse; font-size:13px; }
th, td { padding:8px 10px; border-bottom:1px solid #e8eef0; text-align:left; vertical-align:top; white-space:nowrap; }
.card { scroll-margin-top: 12px; }
th {
  position:sticky; top:0; background:var(--navy); color:#fff; font-size:11px;
  text-transform:uppercase; letter-spacing:.03em; cursor:pointer; white-space:nowrap; z-index:1;
}
td.num { text-align:right; font-variant-numeric:tabular-nums; white-space:nowrap; }
td.clip { max-width:240px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
tbody tr:nth-child(even) { background:var(--zebra); }
tbody tr.late60 { background:#f8d4cc; }
tbody tr.late14 { background:var(--warn-bg); }
tbody tr.shadow td { color:#6d7a82; }
.tag {
  display:inline-block; padding:1px 6px; border-radius:999px; font-size:11px; font-weight:700;
  background:#e7eef1; color:var(--navy); white-space:nowrap;
}
.tag.bad { background:#f8d4cc; color:var(--late); }
.tag.warn { background:#ffe6bf; color:var(--warn); }
.tag.ok { background:#e5f6ec; color:var(--ok); }
details.block { background:var(--card); border:1px solid var(--line); border-radius:8px; margin:10px 0; }
details.block > summary {
  cursor:pointer; padding:12px 14px; font-weight:700; color:var(--navy);
  display:flex; gap:8px; align-items:baseline; list-style:none;
}
details.block > summary span:last-child { margin-left:auto; font-weight:600; text-align:right; }
details.block > summary::-webkit-details-marker { display:none; }
details.block > summary::before { content:"▸"; margin-right:8px; }
details.block[open] > summary::before { content:"▾"; }
details.block .body { padding:0 14px 14px; }
details.nested { border:1px solid #e1ebef; border-radius:8px; margin:8px 0; background:#fbfefe; }
details.nested > summary { padding:10px 12px; font-weight:700; cursor:pointer; }
.filters { display:flex; flex-wrap:wrap; gap:8px; margin:0 0 10px; }
.filters input, .filters select, .threshold {
  border:1px solid #c9d5db; border-radius:6px; padding:7px 8px; font:inherit; background:#fff;
}
.filters input { min-width:220px; }
.method p { margin:0 0 8px; }
.check { display:none; margin:0 0 12px; padding:10px 12px; background:#fde8e4; color:var(--late); border-radius:8px; font-weight:700; }
.check.show { display:block; }
@media (max-width:900px) {
  .kpis, .split { grid-template-columns:1fr 1fr; }
  h1 { font-size:22px; }
}
@media (max-width:560px) {
  .kpis, .split { grid-template-columns:1fr; }
}
</style>
</head>
<body>
<div class="topbar">
  <div class="top-inner">
    <div class="brand">not so fastair</div>
    <h1>Utair · сводка по клиенту</h1>
    <p class="sub" id="sub"></p>
    <div class="switch" id="switch"></div>
    <div class="jump" id="jump"></div>
  </div>
</div>
<div class="wrap">
  <div class="check" id="check"></div>
  <div id="app"></div>
</div>
<script id="payload" type="application/json">/*__DATA__*/</script>
<script>
const DATA = JSON.parse(document.getElementById("payload").textContent);
const app = document.getElementById("app");
const check = document.getElementById("check");
let periodKey = location.hash === "#autumn" ? "autumn" : "year";
let threshold = 14;

function el(tag, cls, text) {
  const node = document.createElement(tag);
  if (cls) node.className = cls;
  if (text != null) node.textContent = text;
  return node;
}
function money(value) {
  if (value == null || Number.isNaN(value)) return "—";
  const rounded = Math.round(value * 100) / 100;
  return rounded.toLocaleString("ru-RU", {
    minimumFractionDigits: Number.isInteger(rounded) ? 0 : 2,
    maximumFractionDigits: 2
  });
}
function num(value, digits) {
  if (value == null || Number.isNaN(value)) return "—";
  return value.toLocaleString("ru-RU", { minimumFractionDigits: digits, maximumFractionDigits: digits });
}
function int(value) {
  if (value == null) return "—";
  return Math.round(value).toLocaleString("ru-RU");
}
function fmtDate(iso) {
  if (!iso) return "—";
  const [y, m, d] = iso.split("-");
  return d + "." + m + "." + y;
}
function signed(value) {
  if (value == null) return "—";
  if (value > 0) return "+" + int(value);
  return int(value);
}
function rowsOf(key) {
  return DATA.rows.filter((row) => key === "year" || row.month >= 9);
}
function bookRows(rows) {
  return rows.filter((row) => row.count_money && (row.bucket === "active" || row.bucket === "finished"));
}
function kpi(label, value, muted, extra) {
  const card = el("div", "kpi" + (extra || ""));
  card.append(el("div", "label", label), el("div", "value", value), el("div", "muted", muted));
  return card;
}
function section(id, title) {
  const card = el("section", "card");
  card.id = id;
  card.append(el("h2", null, title));
  return card;
}
function detailsBlock(title, meta, open) {
  const node = el("details", "block");
  if (open) node.open = true;
  const summary = el("summary");
  summary.append(el("span", null, title), el("span", "muted", meta));
  const body = el("div", "body");
  node.append(summary, body);
  return { node, body };
}
function mountTable(host, columns, rows, tint) {
  host.replaceChildren();
  if (!rows.length) {
    host.append(el("p", "muted", "Таких заказов нет."));
    return;
  }
  const wrap = el("div", "table-wrap");
  const table = el("table");
  const thead = el("thead");
  const hr = el("tr");
  columns.forEach((column, index) => {
    const th = el("th", null, column.label);
    th.addEventListener("click", () => sortBy(index));
    hr.append(th);
  });
  thead.append(hr);
  const tbody = el("tbody");
  let sortIndex = null;
  let ascending = true;

  function valueOf(row, column) {
    const raw = column.value(row);
    if (raw == null || raw === "") return null;
    return raw;
  }
  function paint(list) {
    tbody.replaceChildren();
    list.forEach((row) => {
      const tr = el("tr", tint ? tint(row) : "");
      columns.forEach((column) => {
        const td = el("td", column.num ? "num" : (column.clip ? "clip" : ""));
        const shown = column.text ? column.text(row) : valueOf(row, column);
        td.textContent = shown == null || shown === "" ? "—" : String(shown);
        if (column.clip) td.title = td.textContent;
        tr.append(td);
      });
      tbody.append(tr);
    });
  }
  function sortBy(index) {
    const column = columns[index];
    ascending = sortIndex === index ? !ascending : column.num;
    sortIndex = index;
    const next = rows.slice().sort((a, b) => {
      const av = valueOf(a, column);
      const bv = valueOf(b, column);
      if (av == null && bv == null) return 0;
      if (av == null) return 1;
      if (bv == null) return -1;
      let cmp = 0;
      if (typeof av === "number" && typeof bv === "number") cmp = av - bv;
      else cmp = String(av).localeCompare(String(bv), "ru");
      return ascending ? cmp : -cmp;
    });
    paint(next);
  }
  paint(rows);
  table.append(thead, tbody);
  wrap.append(table);
  host.append(wrap);
}

const COL_ORDER = [
  { label: "Счёт", value: (r) => r.inv },
  { label: "P/N", value: (r) => r.pn },
  { label: "Описание", value: (r) => r.desc, clip: true, text: (r) => r.desc || "—" },
  { label: "Кат.", value: (r) => r.cat },
  { label: "Статус", value: (r) => r.status },
  { label: "Взят", value: (r) => r.start, text: (r) => fmtDate(r.start) },
  { label: "План", value: (r) => r.plan, text: (r) => fmtDate(r.plan) },
  { label: "Факт", value: (r) => r.fact, text: (r) => fmtDate(r.fact) },
  { label: "Срок, дн.", value: (r) => r.days_fact, num: true, text: (r) => int(r.days_fact) },
  { label: "К плану, дн.", value: (r) => r.fact ? r.slip_fact : r.slip_open, num: true, text: (r) => signed(r.fact ? r.slip_fact : r.slip_open) },
  { label: "Сумма", value: (r) => r.sale, num: true, text: (r) => money(r.sale) },
  { label: "Оплачено", value: (r) => r.paid, num: true, text: (r) => money(r.paid) },
  { label: "Остаток", value: (r) => r.rem, num: true, text: (r) => money(r.rem) },
  { label: "Поставщик", value: (r) => r.supplier }
];
const COL_LEAD = [
  { label: "Счёт", value: (r) => r.inv },
  { label: "P/N", value: (r) => r.pn },
  { label: "Описание", value: (r) => r.desc, clip: true, text: (r) => r.desc || "—" },
  { label: "Кат.", value: (r) => r.cat },
  { label: "Статус", value: (r) => r.status },
  { label: "Lead time", value: (r) => r.lead },
  { label: "Взят", value: (r) => r.start, text: (r) => fmtDate(r.start) },
  { label: "План", value: (r) => r.plan, text: (r) => fmtDate(r.plan) },
  { label: "Факт", value: (r) => r.fact, text: (r) => fmtDate(r.fact) },
  { label: "Факт, дн.", value: (r) => r.days_fact, num: true, text: (r) => int(r.days_fact) },
  { label: "План, дн.", value: (r) => r.days_plan, num: true, text: (r) => int(r.days_plan) },
  { label: "Отклонение", value: (r) => r.slip_fact, num: true, text: (r) => signed(r.slip_fact) },
  { label: "Сумма", value: (r) => r.sale, num: true, text: (r) => money(r.sale) }
];
const COL_LATE = [
  { label: "Счёт", value: (r) => r.inv },
  { label: "P/N", value: (r) => r.pn },
  { label: "Описание", value: (r) => r.desc, clip: true, text: (r) => r.desc || "—" },
  { label: "Статус", value: (r) => r.status },
  { label: "Кат.", value: (r) => r.cat },
  { label: "Приоритет", value: (r) => r.prio },
  { label: "Взят", value: (r) => r.start, text: (r) => fmtDate(r.start) },
  { label: "Крайняя дата", value: (r) => r.plan, text: (r) => fmtDate(r.plan) },
  { label: "Просрочка, дн.", value: (r) => r.slip_open, num: true, text: (r) => int(r.slip_open) },
  { label: "Сумма", value: (r) => r.sale, num: true, text: (r) => money(r.sale) },
  { label: "Оплачено", value: (r) => r.paid, num: true, text: (r) => money(r.paid) },
  { label: "Остаток", value: (r) => r.rem, num: true, text: (r) => money(r.rem) },
  { label: "Поставщик", value: (r) => r.supplier },
  { label: "PO", value: (r) => r.po }
];
const COL_PAY = [
  { label: "Счёт", value: (r) => r.inv },
  { label: "P/N", value: (r) => r.pn },
  { label: "Описание", value: (r) => r.desc, clip: true, text: (r) => r.desc || "—" },
  { label: "Статус", value: (r) => r.status },
  { label: "Тип оплаты", value: (r) => r.pay_type },
  { label: "Сумма", value: (r) => r.sale, num: true, text: (r) => money(r.sale) },
  { label: "Дата 1", value: (r) => r.pay1d, text: (r) => fmtDate(r.pay1d) },
  { label: "Платёж 1", value: (r) => r.pay1, num: true, text: (r) => (r.pay1d || r.pay1) ? money(r.pay1) : "—" },
  { label: "Дата 2", value: (r) => r.pay2d, text: (r) => fmtDate(r.pay2d) },
  { label: "Платёж 2", value: (r) => r.pay2, num: true, text: (r) => (r.pay2d || r.pay2) ? money(r.pay2) : "—" },
  { label: "Остаток", value: (r) => r.rem, num: true, text: (r) => money(r.rem) }
];
const COL_CANCEL = COL_ORDER.concat([
  { label: "Примечание", value: (r) => r.note, clip: true, text: (r) => r.note || "—" }
]);

function tintLate(row) {
  if (row.slip_open >= 60) return "late60";
  if (row.slip_open >= 14) return "late14";
  return "";
}
function sum(rows, key) {
  return rows.reduce((total, row) => total + (row[key] || 0), 0);
}
function metaMoney(rows) {
  return int(rows.length) + " поз. · " + money(sum(rows, "sale")) + " USD";
}

function renderKpis(kpis) {
  const grid = el("div", "kpis");
  grid.append(
    kpi("Сумма заказов", money(kpis.sale) + " USD", int(kpis.book_n) + " поз. · " + int(kpis.invoices) + " счетов, без отмен и возвратов"),
    kpi("Оплачено клиентом", money(kpis.paid) + " USD", "первая группа + завершающий платёж"),
    kpi("Остаток к оплате", money(kpis.rem) + " USD", "столбец «остаток к оплате клиентом»"),
    kpi("Средний срок поставки", num(kpis.lead_avg, 1) + " дн.", "медиана " + num(kpis.lead_med, 1) + " · " + int(kpis.lead_n) + " поз., без склада и без lead time > 5"),
    kpi("Обещанный срок", num(kpis.plan_avg, 1) + " дн.", "крайняя дата − взятие в работу, те же позиции"),
    kpi("Опоздание к плану", (kpis.slip_avg > 0 ? "+" : "") + num(kpis.slip_avg, 1) + " дн.", "в срок " + num(kpis.ontime_pct, 1) + "% · " + int(kpis.ontime_n) + " из " + int(kpis.ontime_base)),
    kpi("Сильно просрочены, 14+ дн.", int(kpis.strong_n) + " поз.", money(kpis.strong_sale) + " USD · остаток " + money(kpis.strong_rem), " alert"),
    kpi("Актуальные", int(kpis.active_n) + " поз.", "в срок " + int(kpis.active_ok) + " · до 14 дн. " + int(kpis.mild_n) + " · сильно " + int(kpis.strong_n) + " · уже с фактом " + int(kpis.active_fact))
  );
  const note = el("div", "note");
  note.textContent =
    "Отменённые: " + int(kpis.cancel_n) + " поз. на " + money(kpis.cancel_sale) +
    " USD, клиент по ним оплатил " + money(kpis.cancel_paid) +
    " USD. Возвраты: " + int(kpis.refund_n) + " поз. на " + money(kpis.refund_sale) +
    " USD, оплачено " + money(kpis.refund_paid) +
    " USD. Эти суммы не входят в «сумму заказов» и в средний срок. По закрытым и актуальным оплачено + остаток сходится с суммой заказов.";
  return [grid, note];
}

function renderLead(rows, kpis) {
  const card = section("lead", "Сроки поставки");
  const split = el("div", "split");
  [
    ["В среднем, факт", num(kpis.lead_avg, 1) + " дн.", "медиана " + num(kpis.lead_med, 1) + " · " + int(kpis.lead_n) + " позиций"],
    ["Rotable", num(kpis.rotable.avg, 1) + " дн.", int(kpis.rotable.n) + " поз. · медиана " + num(kpis.rotable.med, 1)],
    ["Expendable", num(kpis.expendable.avg, 1) + " дн.", int(kpis.expendable.n) + " поз. · медиана " + num(kpis.expendable.med, 1)]
  ].forEach(([label, value, muted]) => {
    const box = el("div");
    box.append(el("div", "label", label), el("div", "value", value), el("div", "muted", muted));
    split.append(box);
  });
  card.append(split);
  const extra = el("p", "muted");
  extra.textContent =
    "В средний входят и закрытые (4 FINISHED), и отгруженные с фактической датой, но ещё не FINISHED: " +
    int(kpis.open_ship_n) + " поз., их собственный средний " + num(kpis.open_ship_avg, 1) +
    " дн. Не входят продажи со склада (столбец «Тип поставки») и позиции, у которых в Lead time цифра больше 5: " +
    int(kpis.lead_skip_stock_n) + " и " + int(kpis.lead_skip_long_n) +
    " поз. Только Lead time = STK: " + num(kpis.stk_avg, 1) + " дн. (" + int(kpis.stk_n) +
    " поз.) — справочная цифра внутри того же отбора. Статус 3 SHIPPED без фактической даты в средний не входит.";
  card.append(extra);

  const leadRows = rows.filter((row) => row.in_lead);
  const blocks = [
    ["Позиции, из которых посчитан средний срок", leadRows, false],
    ["Не FINISHED, но факт уже есть", leadRows.filter((row) => row.bucket !== "finished"), false],
    ["Уже поставлены позже плана на 14+ дней", leadRows.filter((row) => row.slip_fact != null && row.slip_fact >= 14), false]
  ];
  blocks.forEach(([title, list]) => {
    const block = detailsBlock(title, metaMoney(list), false);
    mountTable(block.body, COL_LEAD, list, (row) => (row.slip_fact >= 14 ? "late14" : ""));
    card.append(block.node);
  });
  return card;
}

function renderOverdue(rows) {
  const card = section("late", "Сильно просрочены, ещё актуальны");
  card.classList.add("alert");
  const controls = el("div", "filters");
  controls.append(el("span", "muted", "Порог, дней после крайней даты"));
  const select = el("select", "threshold");
  [7, 14, 30, 60].forEach((days) => {
    const option = el("option", null, String(days));
    option.value = String(days);
    if (days === threshold) option.selected = true;
    select.append(option);
  });
  controls.append(select);
  card.append(controls);
  const intro = el("p", "muted");
  const host = el("div");
  card.append(intro, host);

  function paint() {
    const list = rows
      .filter((row) => row.bucket === "active" && row.count_money && !row.fact && row.slip_open >= threshold)
      .sort((a, b) => b.slip_open - a.slip_open);
    intro.textContent =
      "Актуальный статус (не FINISHED, не отмена и не возврат), фактической даты нет, крайняя дата поставки была " +
      threshold + " дней назад или раньше. Срез — " + fmtDate(DATA.as_of) +
      ". В списке " + int(list.length) + " поз. на " + money(sum(list, "sale")) +
      " USD, остаток " + money(sum(list, "rem")) + " USD.";
    mountTable(host, COL_LATE, list, tintLate);
  }
  select.addEventListener("change", () => {
    threshold = Number(select.value);
    paint();
  });
  paint();

  const mild = rows.filter((row) => row.overdue === "mild").sort((a, b) => b.slip_open - a.slip_open);
  const mildBlock = detailsBlock("Отставание меньше 14 дней, заказ ещё актуален", metaMoney(mild), false);
  mountTable(mildBlock.body, COL_LATE, mild, tintLate);
  card.append(mildBlock.node);
  return card;
}

function renderPay(rows, kpis) {
  const card = section("pay", "Оплаты клиента");
  const mini = el("table", "totals");
  const head = el("tr");
  ["Группа", "Позиций", "Сумма заказа", "Оплачено", "Остаток"].forEach((label) => head.append(el("th", null, label)));
  const thead = el("thead");
  thead.append(head);
  const body = el("tbody");
  [
    ["Закрытые, 4 FINISHED", kpis.finished_n, kpis.finished_sale, kpis.finished_paid, kpis.finished_rem],
    ["Актуальные", kpis.active_n, kpis.active_sale, kpis.active_paid, kpis.active_rem],
    ["Итого в сумме заказов", kpis.book_n, kpis.sale, kpis.paid, kpis.rem],
    ["Отменённые", kpis.cancel_n, kpis.cancel_sale, kpis.cancel_paid, 0],
    ["Возвраты", kpis.refund_n, kpis.refund_sale, kpis.refund_paid, 0]
  ].forEach((line) => {
    const tr = el("tr");
    tr.append(el("td", null, line[0]));
    [line[1], line[2], line[3], line[4]].forEach((value, index) => {
      tr.append(el("td", "num", index === 0 ? int(value) : money(value)));
    });
    body.append(tr);
  });
  mini.append(thead, body);
  const wrap = el("div", "table-wrap");
  wrap.append(mini);
  card.append(wrap);

  const payRows = rows.filter((row) => row.count_money);
  const filters = el("div", "filters");
  const search = el("input");
  search.placeholder = "Счёт, P/N, описание";
  const select = el("select");
  [
    ["all", "Все позиции периода"],
    ["paid", "Оплачены полностью"],
    ["part", "Частично оплачены"],
    ["none", "Без оплаты клиента"],
    ["cancel", "Только отменённые и возвраты"]
  ].forEach(([value, label]) => {
    const option = el("option", null, label);
    option.value = value;
    select.append(option);
  });
  filters.append(search, select);
  const host = el("div");
  card.append(el("p", "muted", "Ниже сами заказы. Оплачено — сумма двух столбцов «оплачено клиентом». Остаток — столбец «остаток к оплате клиентом»."), filters, host);

  function paint() {
    const query = search.value.trim().toLowerCase();
    const mode = select.value;
    const list = payRows.filter((row) => {
      if (mode === "paid" && !(row.rem === 0 && row.paid > 0 && row.bucket !== "cancelled" && row.bucket !== "refund")) return false;
      if (mode === "part" && !(row.paid > 0 && row.rem > 0)) return false;
      if (mode === "none" && !(row.paid === 0 && row.sale > 0 && row.bucket !== "cancelled" && row.bucket !== "refund")) return false;
      if (mode === "cancel" && row.bucket !== "cancelled" && row.bucket !== "refund") return false;
      if (!query) return true;
      return (row.inv + " " + row.pn + " " + row.desc).toLowerCase().includes(query);
    });
    mountTable(host, COL_PAY, list);
  }
  search.addEventListener("input", paint);
  select.addEventListener("change", paint);
  paint();
  return card;
}

function renderActive(rows) {
  const card = section("active", "Актуальные заказы");
  card.append(el("p", "muted", "Любой статус, кроме 4 FINISHED, отмены и возврата. Внутри каждого статуса — сами позиции."));
  const active = rows.filter((row) => row.bucket === "active" && row.count_money);
  const statuses = [];
  active.forEach((row) => {
    if (!statuses.includes(row.status)) statuses.push(row.status);
  });
  statuses.sort((a, b) => a.localeCompare(b, "ru"));
  if (!statuses.length) card.append(el("p", "muted", "Актуальных заказов в этом периоде нет."));
  statuses.forEach((status) => {
    const list = active.filter((row) => row.status === status);
    const block = detailsBlock(status, metaMoney(list) + " · остаток " + money(sum(list, "rem")), false);
    mountTable(block.body, COL_ORDER, list, tintLate);
    card.append(block.node);
  });
  return card;
}

function renderCancel(rows) {
  const card = section("cancel", "Отменённые и возвраты");
  const cancelled = rows.filter((row) => row.bucket === "cancelled" && row.count_money);
  const refunds = rows.filter((row) => row.bucket === "refund" && row.count_money);
  const cancelBlock = detailsBlock("5 CANCELLED", metaMoney(cancelled.filter((row) => row.count_money)), true);
  mountTable(cancelBlock.body, COL_CANCEL, cancelled);
  const refundBlock = detailsBlock("7 REFUND", metaMoney(refunds.filter((row) => row.count_money)), true);
  mountTable(refundBlock.body, COL_CANCEL, refunds);
  card.append(
    el("p", "muted", "Отменённые попытки, у которых живая строка того же счёта уже несёт сумму, помечены в примечании и в итог не входят."),
    cancelBlock.node,
    refundBlock.node
  );
  return card;
}

function renderShadows(rows) {
  const list = rows.filter((row) => row.shadow);
  const block = detailsBlock("Повторы одного счёта, в суммы не входят", int(list.length) + " поз.", false);
  mountTable(block.body, COL_CANCEL, list);
  return block.node;
}

function renderAll(rows) {
  const card = section("all", "Все заказы периода");
  const filters = el("div", "filters");
  const search = el("input");
  search.placeholder = "Счёт, P/N, описание, поставщик";
  function selectOf(label, values) {
    const select = el("select");
    const first = el("option", null, label);
    first.value = "";
    select.append(first);
    values.forEach((value) => {
      const option = el("option", null, value);
      option.value = value;
      select.append(option);
    });
    return select;
  }
  const unique = (key) => [...new Set(rows.map((row) => row[key]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "ru"));
  const status = selectOf("Все статусы", unique("status"));
  const category = selectOf("Все категории", unique("cat"));
  const aircraft = selectOf("Все типы ВС", unique("ac"));
  const group = selectOf("Все группы", ["актуальные", "закрытые", "отменённые", "возвраты", "сильно просрочены"]);
  filters.append(search, status, category, aircraft, group);
  const host = el("div");
  card.append(el("p", "muted", "Полный список того, что попало в период. Заголовок столбца сортирует таблицу."), filters, host);
  function paint() {
    const query = search.value.trim().toLowerCase();
    const list = rows.filter((row) => {
      if (status.value && row.status !== status.value) return false;
      if (category.value && row.cat !== category.value) return false;
      if (aircraft.value && row.ac !== aircraft.value) return false;
      if (group.value === "актуальные" && row.bucket !== "active") return false;
      if (group.value === "закрытые" && row.bucket !== "finished") return false;
      if (group.value === "отменённые" && row.bucket !== "cancelled") return false;
      if (group.value === "возвраты" && row.bucket !== "refund") return false;
      if (group.value === "сильно просрочены" && row.overdue !== "strong") return false;
      if (!query) return true;
      return (row.inv + " " + row.pn + " " + row.desc + " " + row.supplier).toLowerCase().includes(query);
    });
    mountTable(host, COL_ORDER, list, tintLate);
  }
  [search, status, category, aircraft, group].forEach((node) => {
    node.addEventListener("input", paint);
    node.addEventListener("change", paint);
  });
  paint();
  return card;
}

function renderMonths(months) {
  const block = detailsBlock("По месяцам взятия в работу", months.length + " мес.", false);
  const columns = [
    { label: "Месяц", value: (r) => r.month, text: (r) => r.label },
    { label: "Позиций", value: (r) => r.n, num: true, text: (r) => int(r.n) },
    { label: "Сумма", value: (r) => r.sale, num: true, text: (r) => money(r.sale) },
    { label: "Оплачено", value: (r) => r.paid, num: true, text: (r) => money(r.paid) },
    { label: "Остаток", value: (r) => r.rem, num: true, text: (r) => money(r.rem) },
    { label: "С фактом", value: (r) => r.lead_n, num: true, text: (r) => int(r.lead_n) },
    { label: "Средний срок", value: (r) => r.lead_avg, num: true, text: (r) => num(r.lead_avg, 1) }
  ];
  mountTable(block.body, columns, months);
  block.body.append(el("p", "muted", "Месяц — это дата взятия заказа в работу. Средний срок считается только по позициям этого месяца, у которых уже есть фактическая дата."));
  return block.node;
}

function renderMethod() {
  const block = detailsBlock("Как посчитано", "правила выборки", false);
  DATA.method.forEach((paragraph) => block.body.append(el("p", "method", paragraph)));
  return block.node;
}

function crossCheck(rows, kpis) {
  const book = bookRows(rows);
  const sale = Math.round(sum(book, "sale") * 100) / 100;
  const paid = Math.round(sum(book, "paid") * 100) / 100;
  const rem = Math.round(sum(book, "rem") * 100) / 100;
  const lead = rows.filter((row) => row.in_lead);
  const problems = [];
  if (Math.abs(sale - kpis.sale) > 0.05) problems.push("сумма");
  if (Math.abs(paid - kpis.paid) > 0.05) problems.push("оплата");
  if (Math.abs(rem - kpis.rem) > 0.05) problems.push("остаток");
  if (lead.length !== kpis.lead_n) problems.push("срок");
  check.classList.toggle("show", problems.length > 0);
  check.textContent = problems.length ? "Сверка цифр и списка заказов не сошлась: " + problems.join(", ") : "";
}

function render() {
  const spec = DATA.periods[periodKey];
  const rows = rowsOf(periodKey);
  document.getElementById("sub").textContent = spec.subtitle;
  document.querySelectorAll("#switch button").forEach((button) => {
    button.classList.toggle("on", button.dataset.period === periodKey);
  });
  crossCheck(rows, spec.kpis);
  app.replaceChildren();
  renderKpis(spec.kpis).forEach((node) => app.append(node));
  app.append(renderLead(rows, spec.kpis));
  app.append(renderOverdue(rows));
  app.append(renderPay(rows, spec.kpis));
  app.append(renderActive(rows));
  app.append(renderCancel(rows));
  app.append(renderShadows(rows));
  app.append(renderAll(rows));
  app.append(renderMonths(spec.kpis.months.filter((item) => periodKey === "year" || item.month >= 9)));
  app.append(renderMethod());
}

function boot() {
  const switcher = document.getElementById("switch");
  DATA.period_order.forEach((key) => {
    const button = el("button", key === periodKey ? "on" : "", DATA.periods[key].button);
    button.type = "button";
    button.dataset.period = key;
    button.addEventListener("click", () => {
      periodKey = key;
      threshold = 14;
      history.replaceState(null, "", key === "autumn" ? "#autumn" : "#year");
      render();
    });
    switcher.append(button);
  });
  const jump = document.getElementById("jump");
  [["lead", "Сроки"], ["late", "Просрочка"], ["pay", "Оплаты"], ["active", "Актуальные"], ["cancel", "Отменённые"], ["all", "Все заказы"]].forEach(([id, label]) => {
    const button = el("button", null, label);
    button.type = "button";
    button.addEventListener("click", () => {
      const target = document.getElementById(id);
      if (!target) return;
      const bar = document.querySelector(".topbar").offsetHeight;
      const top = target.getBoundingClientRect().top + window.scrollY - bar - 10;
      window.scrollTo({ top, behavior: "smooth" });
    });
    jump.append(button);
  });
  render();
}
boot();
</script>
</body>
</html>
"""


def build_method(meta, shadow_n):
    return [
        "В сводку входят строки клиента Utair (в файле также написание UTair), у которых дата взятия в работу попадает в 2026 год. "
        f"Строки других лет ({meta['skipped_other_year']}) и строки без этой даты ({meta['skipped_no_start']}) не учитываются. "
        "Осень и декабрь — те же правила, но дата взятия в работу с 1 сентября по 31 декабря 2026.",
        "Фактический срок = фактическая дата поставки минус дата взятия в работу. Обещанный срок = крайняя дата поставки минус дата взятия в работу. "
        "Отклонение = фактическая дата минус крайняя. В средний срок входят позиции с обеими датами и сроком от нуля дней, кроме отменённых и возвратов. "
        "Сюда попадают и 4 FINISHED, и отгруженные (в том числе 3 SHIPPED, гарантия и прочие статусы), если фактическая дата заполнена. "
        "Не входят продажи со склада: в столбце «Тип поставки» стоит «Продажа со склада», в том числе «Продажа со склада СИРИУС». "
        "Не входят позиции, у которых в столбце Lead time цифра больше 5 (7, 10, 14, 30 и формулировки вроде «10 days» или «7-12 дней»). "
        "STK и цифра 5 или меньше в среднем сроке остаются. Отменённые и возвраты в средний срок не входят.",
        f"Актуальный заказ — любой статус, кроме 4 FINISHED, 5 CANCELLED и 7 REFUND. Сильно просрочен на срезе {AS_OF.strftime('%d.%m.%Y')}: "
        f"актуальный, без фактической даты, и крайняя дата была {STRONG_DAYS} дней назад или раньше. Порог в карточке можно переключить на 7, 30 или 60 дней. "
        "Позиции 3 SHIPPED без фактической даты в средний срок не попадают и, если план уже прошёл, стоят в просрочке.",
        "Сумма заказа — столбец «Продажная, итого». Оплачено клиентом — «Оплачено клиентом» первой группы плюс завершающий платёж. "
        "Остаток — столбец «Остаток к оплате клиентом». По закрытым и актуальным позициям оплачено плюс остаток равно сумме заказа. "
        "Отменённые и возвраты показаны отдельно: у отменённых остаток в файле обычно пустой, поэтому в таблице оплат он не подменяется продажной суммой.",
        f"Повторы, которые не вошли в суммы: {shadow_n}. Это вторая строка того же счёта и P/N — отменённая попытка при живой строке, "
        "перезаказ без факта при уже поставленной строке, либо открытый дубль с пометкой cancelled. Сами строки лежат в списке «Повторы одного счёта». "
        "Две поставленные позиции одного счёта с разными серийными номерами считаются обе.",
        "Источник — выгрузка ut.xlsx. Деньги в USD.",
    ]


def main():
    source = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_XLSX
    rows, meta = load_rows(source)
    mark_shadows(rows)
    tie_rounding(rows)
    mark_flags(rows)
    year_rows, year_kpis = period_payload(rows, lambda row: True)
    autumn_rows, autumn_kpis = period_payload(rows, lambda row: row["month"] >= 9)
    if len(year_rows) != len(rows) or len(autumn_rows) > len(rows):
        raise SystemExit("period split failed")

    public_rows = []
    for row in rows:
        public = dict(row)
        public.pop("unit", None)
        public.pop("comment", None)
        public_rows.append(public)

    payload = {
        "as_of": AS_OF.isoformat(),
        "period_order": ["year", "autumn"],
        "periods": {
            "year": {
                "button": "Весь 2026",
                "subtitle": "Заказы, взятые в работу с 1 января по 31 декабря 2026. Срез просрочки — 8 декабря 2026.",
                "kpis": year_kpis,
            },
            "autumn": {
                "button": "Осень и декабрь 2026",
                "subtitle": "Заказы, взятые в работу с 1 сентября по 31 декабря 2026. Срез просрочки — 8 декабря 2026.",
                "kpis": autumn_kpis,
            },
        },
        "rows": public_rows,
        "method": build_method(meta, year_kpis["shadow_n"]),
    }
    data = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    data = data.replace("<", "\\u003c").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    html = HTML.replace("/*__DATA__*/", data)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(html, encoding="utf-8")

    def brief(title, kpis):
        print(title)
        print(
            f"  book {kpis['book_n']} inv {kpis['invoices']} sale {kpis['sale']:.2f} "
            f"paid {kpis['paid']:.2f} rem {kpis['rem']:.2f}"
        )
        print(
            f"  lead n {kpis['lead_n']} avg {kpis['lead_avg']} med {kpis['lead_med']} "
            f"plan {kpis['plan_avg']} slip {kpis['slip_avg']} ontime {kpis['ontime_pct']}%"
        )
        print(
            f"  rot {kpis['rotable']} exp {kpis['expendable']} stk {kpis['stk_avg']} n {kpis['stk_n']} "
            f"not_closed {kpis['open_ship_n']} avg {kpis['open_ship_avg']}"
        )
        print(
            f"  active {kpis['active_n']} ok {kpis['active_ok']} mild {kpis['mild_n']} "
            f"strong {kpis['strong_n']} sale {kpis['strong_sale']:.0f} rem {kpis['strong_rem']:.0f} "
            f"fact {kpis['active_fact']}"
        )
        print(
            f"  cancel {kpis['cancel_n']} {kpis['cancel_sale']:.0f} paid {kpis['cancel_paid']:.0f} "
            f"refund {kpis['refund_n']} {kpis['refund_sale']:.0f} shadow {kpis['shadow_n']}"
        )

    brief("YEAR", year_kpis)
    brief("AUTUMN", autumn_kpis)
    print("shadows:")
    for row in rows:
        if row["shadow"]:
            print(f"  {row['inv']} {row['status']} {row['pn']} sale {row['sale']} | {row['note']}")
    print("wrote", OUT, "bytes", OUT.stat().st_size)


if __name__ == "__main__":
    main()
