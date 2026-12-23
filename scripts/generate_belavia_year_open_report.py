#!/usr/bin/env python3
"""FASTAIR — клиентская сводка: итоги года + открытые вопросы (дебиторка / в работе).

Клиенты: Белавиа (по умолчанию) и UTG (`--client utg`).
Источник: ТАЗ (лист ORDERS). Только для этого клиентского отчёта:
  · Итоги года — только по дате взятия в работу Q (текущий YTD и прошлый полный год);
  · срок оплаты — среднее (дата оплаты клиентом − W), только ≥ 0;
  · срок поставки STK — среднее W−Q, без lead-time заказов;
  · Ожидаем оплату: есть W, остаток к оплате клиентом > 0;
  · Заказы в работе: нет W.
Дополнительно пишет текстовую сводку и Word (2025 | 2026 на одной странице).
Еженедельные category-отчёты не меняем.
"""

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

import pandas as pd

from generate_completed_orders_report import (
    CAT_EXPENDABLE,
    CAT_ROTABLE,
    as_money,
    fmt_days,
    fmt_int,
    fmt_money,
    html_escape,
    infer_taz_end,
    load_taz,
    parse_date,
    parse_numeric,
    prepare,
)

CLIENT_RE = r"БЕЛАВИА|BELAVIA"
CLIENT_TITLE = "Белавиа"
CLIENT_SCOPE = ""
# UTG в ТАЗ: заказчик «UTG» и «Компонентс (UTG)». «Utair» — отдельное имя, сюда не входит.
UTG_RE = r"UTG"
COL_BAL = "Остаток к оплате клиентом, USD"
COL_PAY_TYPE = "Тип оплаты"
COL_PAY_FINAL = "Дата оплаты Клиентом\n\nЗавершающий платеж"
MONTHS_RU = {
    1: "янв",
    2: "фев",
    3: "мар",
    4: "апр",
    5: "май",
    6: "июн",
    7: "июл",
    8: "авг",
    9: "сен",
    10: "окт",
    11: "ноя",
    12: "дек",
}
MONTHS_FULL = {
    1: "Январь",
    2: "Февраль",
    3: "Март",
    4: "Апрель",
    5: "Май",
    6: "Июнь",
    7: "Июль",
    8: "Август",
    9: "Сентябрь",
    10: "Октябрь",
    11: "Ноябрь",
    12: "Декабрь",
}
# Позиции, которые сознательно не показываем в «в работе».
OPEN_EXCLUDE_DESC = (
    "FAN-FADEC COOLING",
    "MACHINE ASSY - AIR CYCLE",
)


def excluded_status(s: str) -> bool:
    return any(tok in s for tok in ("CANCEL", "REFUND", "SCRAP", "LOST"))


def open_excluded_row(row) -> bool:
    desc = str(row.get("_desc") or "").strip().upper()
    return any(tok in desc for tok in OPEN_EXCLUDE_DESC)


def margin_of(df: pd.DataFrame) -> float:
    return float((df["_sale"] - df["_buy"] - df["_fee"]).sum())


def in_range(d, start: date, end: date) -> bool:
    return isinstance(d, date) and start <= d <= end


def sales_mask(df: pd.DataFrame, start: date, end: date) -> pd.Series:
    """Продажи YTD: дата взятия в работу Q в периоде."""
    return df["_q"].map(lambda d: in_range(d, start, end)) & ~df["_excluded"]


def stk_lead_days(df: pd.DataFrame) -> pd.Series:
    """Средний срок W−Q только STK, без битых Q."""
    if df.empty:
        return pd.Series(dtype=float)
    q_ok = df["_q"].map(lambda d: d is not None and getattr(d, "year", 0) >= 2020)
    mask = (
        df["_stk"].fillna(False)
        & df["_q"].notna()
        & q_ok
        & df["_w"].notna()
        & df["_days"].notna()
        & (df["_days"] >= 0)
        & (df["_days"] <= 3650)
        & df["_bucket"].isin({CAT_ROTABLE, CAT_EXPENDABLE})
    )
    return df.loc[mask, "_days"].astype(float)


def pay_lag_days(df: pd.DataFrame) -> pd.Series:
    """Срок оплаты: дата оплаты клиентом (завершающий платёж) − W, только ≥ 0."""
    if df.empty or "_pay_final" not in df.columns:
        return pd.Series(dtype=float)
    rows = []
    for w, p in zip(df["_w"], df["_pay_final"]):
        if isinstance(w, date) and isinstance(p, date):
            delta = (p - w).days
            if delta >= 0:
                rows.append(float(delta))
    return pd.Series(rows, dtype=float)


def kpi_block(df: pd.DataFrame) -> dict:
    lead_days = stk_lead_days(df)
    pay_days = pay_lag_days(df)
    rev = float(df["_sale"].sum())
    mar = margin_of(df)
    return {
        "orders": int(df["_invoice"].nunique()),
        "lines": int(len(df)),
        "revenue": rev,
        "margin": mar,
        "margin_pct": (100.0 * mar / rev) if rev > 0 else None,
        "lead_avg": float(lead_days.mean()) if len(lead_days) else None,
        "lead_n": int(len(lead_days)),
        "pay_avg": float(pay_days.mean()) if len(pay_days) else None,
        "pay_n": int(len(pay_days)),
    }


def filter_client(df: pd.DataFrame, client_re: str = CLIENT_RE) -> pd.DataFrame:
    out = df[df["_client"].str.upper().str.contains(client_re, regex=True)].copy()
    out["_bal"] = (
        out[COL_BAL].map(parse_numeric) if COL_BAL in out.columns else 0.0
    )
    out["_paytype"] = (
        out[COL_PAY_TYPE].fillna("").astype(str).str.strip()
        if COL_PAY_TYPE in out.columns
        else ""
    )
    out["_pay_final"] = (
        out[COL_PAY_FINAL].map(parse_date) if COL_PAY_FINAL in out.columns else None
    )
    return out


def order_key(invoice: str) -> str:
    # primary invoice before newline / slash variants
    text = str(invoice or "").replace("\n", " / ").strip()
    return text or "—"


def money_usd(v: float) -> str:
    return f"${fmt_money(v)}"


def render_kpi_cards(k: dict) -> str:
    mp = f"{k['margin_pct']:.1f}%" if k["margin_pct"] is not None else "—"
    lead = (
        f"{fmt_days(k['lead_avg'])} дн."
        if k["lead_avg"] is not None
        else "—"
    )
    pay = (
        f"{fmt_days(k['pay_avg'])} дн."
        if k.get("pay_avg") is not None
        else "—"
    )
    return f"""
<div class="kpi-grid">
  <div class="kpi"><div class="kpi-l">Заказы</div><div class="kpi-v">{fmt_int(k['orders'])}</div></div>
  <div class="kpi"><div class="kpi-l">Выручка</div><div class="kpi-v">{money_usd(k['revenue'])}</div></div>
  <div class="kpi"><div class="kpi-l">Маржа</div><div class="kpi-v">{money_usd(k['margin'])}<span class="kpi-s">{mp}</span></div></div>
  <div class="kpi"><div class="kpi-l">Срок поставки</div><div class="kpi-v">{lead}</div></div>
  <div class="kpi"><div class="kpi-l">Срок оплаты</div><div class="kpi-v">{pay}</div></div>
</div>"""


def render_month_table(ytd: pd.DataFrame, year: int, date_col: str) -> str:
    rows = []
    dated = [d for d in ytd[date_col] if isinstance(d, date)]
    max_m = max((d.month for d in dated), default=0)
    for m in range(1, 13):
        part = ytd[ytd[date_col].map(lambda d: getattr(d, "month", None) == m)]
        if part.empty and m > max_m:
            continue
        k = kpi_block(part) if not part.empty else {
            "orders": 0, "lines": 0, "revenue": 0.0, "margin": 0.0, "margin_pct": None,
            "lead_avg": None, "lead_n": 0, "pay_avg": None, "pay_n": 0,
        }
        mp = f"{k['margin_pct']:.1f}%" if k["margin_pct"] is not None else "—"
        rows.append(
            "<tr>"
            f"<td>{MONTHS_FULL[m]}</td>"
            f"<td class='num'>{fmt_int(k['orders'])}</td>"
            f"<td class='num'>{money_usd(k['revenue'])}</td>"
            f"<td class='num'>{money_usd(k['margin'])}</td>"
            f"<td class='num'>{mp}</td>"
            "</tr>"
        )
    body = "\n".join(rows) if rows else "<tr><td colspan='5'>Нет данных</td></tr>"
    axis = (
        "по дате взятия в работу"
        if date_col == "_q"
        else "по дате отгрузки"
    )
    return f"""
<table class="data">
  <thead><tr>
    <th>Месяц {year} ({axis})</th><th class="num">Заказы</th>
    <th class="num">Выручка, $</th><th class="num">Маржа, $</th><th class="num">%</th>
  </tr></thead>
  <tbody>{body}</tbody>
</table>"""


def render_bucket_split(ytd: pd.DataFrame) -> str:
    parts = []
    for key, title in ((CAT_ROTABLE, "ROTABLE (+GSE/KIT)"), (CAT_EXPENDABLE, "EXPENDABLE (+consumable)")):
        part = ytd[ytd["_bucket"] == key]
        k = kpi_block(part) if not part.empty else {
            "orders": 0, "lines": 0, "revenue": 0.0, "margin": 0.0,
            "margin_pct": None, "lead_avg": None, "lead_n": 0,
            "pay_avg": None, "pay_n": 0,
        }
        mp = f"{k['margin_pct']:.1f}%" if k["margin_pct"] is not None else "—"
        parts.append(
            f"""<div class="split-card">
  <div class="split-t">{html_escape(title)}</div>
  <div class="split-m">{fmt_int(k['orders'])} зак.</div>
  <div class="split-v">{money_usd(k['revenue'])}</div>
  <div class="split-s">маржа {money_usd(k['margin'])} · {mp}</div>
</div>"""
        )
    other = ytd[~ytd["_bucket"].isin([CAT_ROTABLE, CAT_EXPENDABLE])]
    if not other.empty:
        k = kpi_block(other)
        mp = f"{k['margin_pct']:.1f}%" if k["margin_pct"] is not None else "—"
        parts.append(
            f"""<div class="split-card">
  <div class="split-t">Прочее</div>
  <div class="split-m">{fmt_int(k['orders'])} зак.</div>
  <div class="split-v">{money_usd(k['revenue'])}</div>
  <div class="split-s">маржа {money_usd(k['margin'])} · {mp}</div>
</div>"""
        )
    return '<div class="split-grid">' + "".join(parts) + "</div>"


def render_debtor(df: pd.DataFrame, as_of: date) -> str:
    ex = df["_status"].map(excluded_status)
    mask = df["_w"].notna() & ~ex & (df["_bal"] > 0.5)
    d = df[mask].copy()
    if d.empty:
        return "<p class='empty'>Заказов с ожиданием оплаты нет</p>"
    total_bal = float(d["_bal"].sum())
    d["_since_ship"] = d["_w"].map(
        lambda w: (as_of - w).days if isinstance(w, date) else None
    )
    d = d.sort_values(["_bal", "_w"], ascending=[False, True])
    rows = []
    for _, r in d.iterrows():
        w = r["_w"].isoformat() if isinstance(r["_w"], date) else "—"
        since = f"{int(r['_since_ship'])} дн." if r["_since_ship"] is not None else "—"
        pay = html_escape(r["_paytype"]) if r["_paytype"] else "—"
        rows.append(
            "<tr>"
            f"<td class='mono'>{html_escape(order_key(r['_invoice']))}</td>"
            f"<td class='mono'>{html_escape(str(r['_pn'] or '—'))}</td>"
            f"<td>{html_escape(str(r['_desc'] or '')[:60])}</td>"
            f"<td>{w}</td>"
            f"<td>{since}</td>"
            f"<td class='num warn'>{money_usd(float(r['_bal']))}</td>"
            f"<td class='num'>{money_usd(float(r['_sale']))}</td>"
            f"<td>{pay}</td>"
            "</tr>"
        )
    return f"""
<div class="alert">
  <div><strong>{fmt_int(int(d['_invoice'].nunique()))}</strong> заказов ·
       остаток <strong class="warn">{money_usd(total_bal)}</strong></div>
</div>
<table class="data compact">
  <thead><tr>
    <th>Счёт</th><th>P/N</th><th>Описание</th><th>Дата отгрузки</th>
    <th>Срок с даты отгрузки</th>
    <th class="num">Остаток</th><th class="num">Сумма</th><th>Тип оплаты</th>
  </tr></thead>
  <tbody>{''.join(rows)}</tbody>
</table>"""


def render_open(df: pd.DataFrame, as_of: date) -> str:
    ex = df["_status"].map(excluded_status)
    mask = df["_w"].isna() & ~ex
    o = df[mask].copy()
    o = o[~o.apply(open_excluded_row, axis=1)]
    # Только ROTABLE / EXPENDABLE в этом разделе.
    o = o[o["_bucket"].isin([CAT_ROTABLE, CAT_EXPENDABLE])].copy()
    if o.empty:
        return "<p class='empty'>Открытых заказов в работе нет</p>"
    o["_age"] = o["_q"].map(
        lambda q: (as_of - q).days if isinstance(q, date) else None
    )
    total_sale = float(o["_sale"].sum())

    blocks = []
    for key, title in (
        (CAT_ROTABLE, "ROTABLE (+GSE/KIT)"),
        (CAT_EXPENDABLE, "EXPENDABLE (+consumable)"),
    ):
        part = o[o["_bucket"] == key].sort_values(
            by=["_q", "_sale"], ascending=[True, False], na_position="last"
        )
        if part.empty:
            continue
        rows = []
        for _, r in part.iterrows():
            q = r["_q"].isoformat() if isinstance(r["_q"], date) else "—"
            age = f"{int(r['_age'])} дн." if r["_age"] is not None else "—"
            rows.append(
                "<tr>"
                f"<td class='mono'>{html_escape(order_key(r['_invoice']))}</td>"
                f"<td class='mono'>{html_escape(str(r['_pn'] or '—'))}</td>"
                f"<td>{html_escape(str(r['_desc'] or '')[:60])}</td>"
                f"<td>{q}</td>"
                f"<td>{age}</td>"
                f"<td class='num'>{money_usd(float(r['_sale']))}</td>"
                "</tr>"
            )
        blocks.append(
            f"""
<details class="block" open>
  <summary>
    <span class="block-t">{html_escape(title)}</span>
    <span class="block-m">{fmt_int(int(part['_invoice'].nunique()))} зак. ·
      {money_usd(float(part['_sale'].sum()))}</span>
  </summary>
  <table class="data compact">
    <thead><tr>
      <th>Счёт</th><th>P/N</th><th>Описание</th>
      <th>Дата взятия в работу</th><th>Срок в работе</th><th class="num">Сумма</th>
    </tr></thead>
    <tbody>{''.join(rows)}</tbody>
  </table>
</details>"""
        )
    return f"""
<div class="alert soft">
  <div><strong>{fmt_int(int(o['_invoice'].nunique()))}</strong> заказов ·
       сумма <strong>{money_usd(total_sale)}</strong></div>
</div>
{''.join(blocks)}"""


def render_ytd_body(ytd: pd.DataFrame, year: int, date_col: str) -> str:
    k = kpi_block(ytd)
    return f"""
      {render_kpi_cards(k)}
      {render_bucket_split(ytd)}
      <h3>По месяцам</h3>
      {render_month_table(ytd, year, date_col)}
"""


def render_ytd_section(
    *,
    num: int,
    title: str,
    meta: str,
    ytd: pd.DataFrame,
    year: int,
    date_col: str,
    opened: bool = True,
) -> str:
    open_attr = " open" if opened else ""
    return f"""
  <details class="section"{open_attr}>
    <summary class="section-h">
      <span class="section-t">{num}. {html_escape(title)}</span>
      <span class="section-m">{html_escape(meta)}</span>
    </summary>
    <div class="section-b">
      {render_ytd_body(ytd, year, date_col)}
    </div>
  </details>"""


def render_html(
    b: pd.DataFrame,
    as_of: date,
    source_name: str,
    client_title: str = CLIENT_TITLE,
    scope_note: str = CLIENT_SCOPE,
) -> str:
    year = as_of.year
    start = date(year, 1, 1)
    sales = b[sales_mask(b, start, as_of)].copy()
    k_sales = kpi_block(sales)

    prior_year = year - 1
    prior_start = date(prior_year, 1, 1)
    prior_end = date(prior_year, 12, 31)
    prior_sales = b[sales_mask(b, prior_start, prior_end)].copy()
    k_prior = kpi_block(prior_sales)

    logo_svg = """<svg class="brand-logo" role="img" aria-label="FastAir" xmlns="http://www.w3.org/2000/svg" width="150" height="23" viewBox="0 0 150 23" fill="none"> <path d="M134.16 22.6273V0H138.738V4.51685L143.241 0H149.999V4.51685H138.738V22.6273H134.16Z" fill="white"></path> <path d="M124.688 22.7342L124.688 9.15609L129.204 4.52539L129.204 22.7342H124.688Z" fill="white"></path> <path d="M129.203 4.58389L129.203 0L124.619 -2.00368e-07L124.619 1.32861L124.619 4.58389L129.203 4.58389Z" fill="#FE621D"></path> <path d="M49.4531 13.7454V5.81537L55.1628 0H72.1235V4.53724H53.9904V13.6184L58.5097 9.07448L66.6878 9.07448L72.1235 13.7454V16.8117L66.3177 22.6704L49.4531 22.6704V18.1332L67.5863 18.1332V13.5959L54.7927 13.5959L49.4531 13.7454Z" fill="white"></path> <path d="M0 22.6674L7.01839e-06 5.89362L5.78838 0H22.5652V4.51618H4.51619V13.5328L9.03438 9.03236H16.4395V13.5328H4.51619L4.51618 22.6674H0Z" fill="white"></path> <path d="M83.6417 4.51618H74.6094V0H83.6417V4.51618L88.1422 4.17781e-06L97.1745 0V4.51618H88.1422V22.6592H83.6417V4.51618Z" fill="white"></path> <path d="M111.006 22.6273H104.007L98.2188 16.7337L98.2188 5.89362L104.007 0H120.004L115.426 4.52546H120.004V22.6273H115.426V18.1545L111.006 22.6273ZM102.797 14.7743V18.1545H115.426V14.7743V7.89737V4.52546H102.797V7.89737V14.7743Z" fill="white"></path> <path d="M36.7206 22.6273H29.722L23.9336 16.7337L23.9336 5.89362L29.722 0H35.7208L41.1409 4.52546H45.7189V22.6273H41.1409V18.1545L36.7206 22.6273ZM28.5117 14.7743V18.1545H41.1409V14.7743V7.89737V4.52546H28.5117V7.89737V14.7743Z" fill="white"></path> </svg>"""

    return f"""<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>FastAir — {html_escape(client_title)} · год и открытые вопросы</title>
<style>
@font-face {{
  font-family:'Steppe';
  src:url('https://static.tildacdn.com/tild6439-3762-4236-b234-356238663331/AnyConvcom__Steppe-R.woff') format('woff');
  font-weight:400; font-style:normal;
}}
@font-face {{
  font-family:'Steppe';
  src:url('https://static.tildacdn.com/tild6439-3762-4236-b234-356238663331/AnyConvcom__Steppe-R.woff') format('woff');
  font-weight:500 800; font-style:normal;
}}
:root {{
  --brand:#022f40; --brand-deep:#011f2b; --accent:#fe621d;
  --ink:#202020; --muted:#4c4c4c; --line:#c4c4c4;
  --soft:#e7ecef; --soft-2:#f4f6f7; --warn:#b42318;
}}
* {{ box-sizing:border-box; }}
body {{
  margin:0; font-family:'Steppe', Arial, Helvetica, sans-serif; font-weight:500; font-size:15px;
  background:linear-gradient(180deg, var(--soft) 0%, #f7f9fa 40%, #fff 100%); color:var(--ink);
  -webkit-font-smoothing:antialiased;
}}
.wrap {{ max-width:1120px; margin:0 auto; padding:28px 20px 72px; }}
.hero {{
  background:linear-gradient(135deg, var(--brand-deep) 0%, var(--brand) 55%, #03485c 100%);
  padding:26px 26px 22px; margin-bottom:18px; position:relative; overflow:hidden;
}}
.hero::after {{
  content:""; position:absolute; right:-40px; top:-40px; width:220px; height:220px;
  background:radial-gradient(circle, rgba(254,98,29,.35) 0%, transparent 70%); pointer-events:none;
}}
.brand-row {{ display:flex; justify-content:space-between; align-items:center; gap:16px; margin-bottom:18px; position:relative; z-index:1; }}
.brand-logo {{ height:22px; width:auto; display:block; }}
.eyebrow {{
  display:inline-block; border:1px solid rgba(255,255,255,.35); color:#d5fbff;
  padding:6px 10px; font-weight:700; letter-spacing:.12em; text-transform:uppercase; font-size:11px;
  position:relative; z-index:1;
}}
h1 {{ color:#fff; font-size:28px; margin:0 0 8px; font-weight:700; position:relative; z-index:1; }}
.sub {{ color:#d5fbff; margin:0; font-size:14px; position:relative; z-index:1; }}
.accent-bar {{ height:3px; width:72px; background:var(--accent); margin:14px 0 0; position:relative; z-index:1; }}
.rules {{
  background:#fff; border:1px solid var(--line); border-left:3px solid var(--accent);
  padding:14px 16px; margin-bottom:18px; font-size:13px; color:var(--brand); line-height:1.5;
}}
details.section {{ background:#fff; border:1px solid var(--line); margin:0 0 16px; }}
details.section > summary.section-h {{
  padding:14px 16px; background:var(--soft-2); border-bottom:1px solid transparent;
  display:flex; flex-wrap:wrap; gap:8px 16px; align-items:baseline; cursor:pointer; list-style:none;
}}
details.section[open] > summary.section-h {{ border-bottom-color:var(--line); }}
details.section > summary.section-h::-webkit-details-marker {{ display:none; }}
.section-t {{ font-size:17px; font-weight:700; color:var(--brand); }}
.section-m {{ font-size:13px; color:var(--muted); }}
.section-b {{ padding:16px; }}
.kpi-grid {{
  display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:10px; margin-bottom:16px;
}}
@media (max-width:900px) {{
  .kpi-grid {{ grid-template-columns:repeat(2,minmax(0,1fr)); }}
}}
.kpi {{ background:var(--soft-2); border:1px solid var(--line); padding:12px 14px; }}
.kpi-l {{ font-size:11px; text-transform:uppercase; letter-spacing:.08em; color:var(--muted); font-weight:700; }}
.kpi-v {{ font-size:20px; font-weight:700; color:var(--brand); margin-top:6px; }}
.kpi-s {{ font-size:13px; color:var(--muted); margin-left:8px; font-weight:600; }}
.split-grid {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:10px; margin-bottom:16px; }}
@media (max-width:700px) {{ .split-grid {{ grid-template-columns:1fr; }} }}
.split-card {{ border:1px solid var(--line); padding:14px 16px; background:#fff; }}
.split-t {{ font-weight:700; color:var(--brand); }}
.split-m {{ color:var(--muted); font-size:13px; margin:4px 0 8px; }}
.split-v {{ font-size:22px; font-weight:700; color:var(--brand); }}
.split-s {{ color:var(--muted); font-size:13px; margin-top:4px; }}
h3 {{ margin:18px 0 10px; font-size:15px; color:var(--brand); font-weight:700; }}
table.data {{ width:100%; border-collapse:collapse; font-size:13px; }}
table.data th, table.data td {{ border-bottom:1px solid var(--line); padding:8px 8px; text-align:left; vertical-align:top; }}
table.data th {{ color:var(--muted); font-size:11px; text-transform:uppercase; letter-spacing:.06em; font-weight:700; }}
table.data .num {{ text-align:right; font-variant-numeric:tabular-nums; white-space:nowrap; }}
table.compact td {{ font-size:12.5px; }}
.mono {{ font-family:ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size:12px; }}
.warn {{ color:var(--warn); font-weight:700; }}
.alert {{
  background:#fff4f2; border:1px solid #f0c2b8; padding:12px 14px; margin-bottom:12px; line-height:1.45;
}}
.alert.soft {{ background:var(--soft-2); border-color:var(--line); }}
.chips {{ display:flex; flex-wrap:wrap; gap:6px; margin-top:8px; }}
.chip {{
  display:inline-block; background:#fff; border:1px solid var(--line);
  padding:4px 8px; font-size:12px; font-weight:600; color:var(--brand);
}}
details.block {{ border:1px solid var(--line); margin:0 0 10px; }}
details.block > summary {{
  cursor:pointer; list-style:none; padding:10px 12px; background:#f8f1e8;
  display:flex; flex-wrap:wrap; gap:8px 14px; align-items:baseline;
}}
details.block > summary::-webkit-details-marker {{ display:none; }}
.block-t {{ font-weight:700; color:#5a3a18; }}
.block-m {{ color:var(--muted); font-size:13px; }}
details.block .data {{ margin:0; }}
details.block .data th, details.block .data td {{ padding-left:12px; padding-right:12px; }}
.empty {{ color:var(--muted); }}
.foot {{ margin-top:18px; font-size:12px; color:var(--muted); }}
</style>
</head>
<body>
<div class="wrap">
  <header class="hero">
    <div class="brand-row">{logo_svg}<span class="eyebrow">Client report</span></div>
    <h1>{html_escape(client_title)}</h1>
    <p class="sub">Итоги {year} / {prior_year} по дате взятия в работу · открытые вопросы · срез {html_escape(source_name)} · на {as_of.strftime('%d.%m.%Y')}</p>
    <div class="accent-bar"></div>
  </header>

  <div class="rules">
    <strong>Итоги года:</strong> только по дате взятия в работу.
    Без статусов CANCEL / REFUND / SCRAP / LOST и без типа поставки «Гарантийная поставка».<br/>
    <strong>Срок поставки:</strong> среднее число дней от взятия в работу до отгрузки, только складские заказы (STK, без lead time).
    <strong>Срок оплаты:</strong> среднее число дней от отгрузки до оплаты клиентом; только уже оплаченные после отгрузки (≥&nbsp;0 дн.).<br/>
    <strong>Итоги {prior_year}:</strong> полный календарный год (01.01–31.12), по дате взятия в работу.<br/>
    <strong>Ожидаем оплату:</strong> есть дата отгрузки и остаток к оплате клиентом &gt; 0.
    <strong>Заказы в работе:</strong> нет даты отгрузки; блоки ROTABLE / EXPENDABLE.
    {("<br/>" + html_escape(scope_note)) if scope_note else ""}
  </div>

  <details class="section" open>
    <summary class="section-h">
      <span class="section-t">1. Продажи с начала {year}</span>
      <span class="section-m">по дате взятия в работу · 01.01 → {as_of.strftime('%d.%m.%Y')} · {fmt_int(k_sales['orders'])} зак. / {money_usd(k_sales['revenue'])}</span>
    </summary>
    <div class="section-b">
      {render_ytd_body(sales, year, "_q")}
      <h3>Ожидаем оплату</h3>
      {render_debtor(b, as_of)}
      <h3>Заказы в работе</h3>
      {render_open(b, as_of)}
    </div>
  </details>

  {render_ytd_section(
      num=2,
      title=f"Итоги {prior_year}",
      meta=f"по дате взятия в работу · 01.01–31.12.{prior_year} · {fmt_int(k_prior['orders'])} зак. / {money_usd(k_prior['revenue'])}",
      ytd=prior_sales,
      year=prior_year,
      date_col="_q",
      opened=False,
  )}

  <p class="foot">Источник: {html_escape(source_name)}. Итоги в этом отчёте — по дате взятия в работу.</p>
</div>
</body>
</html>
"""


def _year_block_text(title: str, period: str, df: pd.DataFrame, k: dict) -> str:
    rot = df[df["_bucket"] == CAT_ROTABLE]
    exp = df[df["_bucket"] == CAT_EXPENDABLE]
    kr, ke = kpi_block(rot), kpi_block(exp)
    mp = f"{k['margin_pct']:.1f}%" if k["margin_pct"] is not None else "—"
    lead = f"{fmt_days(k['lead_avg'])} дн." if k["lead_avg"] is not None else "—"
    pay = f"{fmt_days(k['pay_avg'])} дн." if k["pay_avg"] is not None else "—"
    lines = [
        title,
        f"Период: {period}",
        f"Заказы: {fmt_int(k['orders'])}",
        f"Выручка: {money_usd(k['revenue'])}",
        f"Маржа: {money_usd(k['margin'])} ({mp})",
        f"Срок поставки (STK): {lead}",
        f"Срок оплаты: {pay}",
        (
            f"ROTABLE: {fmt_int(kr['orders'])} зак. · {money_usd(kr['revenue'])} · "
            f"маржа {money_usd(kr['margin'])}"
        ),
        (
            f"EXPENDABLE: {fmt_int(ke['orders'])} зак. · {money_usd(ke['revenue'])} · "
            f"маржа {money_usd(ke['margin'])}"
        ),
    ]
    return "\n".join(lines)


def render_text_summary(
    b: pd.DataFrame,
    as_of: date,
    source_name: str,
    client_title: str = CLIENT_TITLE,
) -> str:
    year = as_of.year
    prior = year - 1
    cur = b[sales_mask(b, date(year, 1, 1), as_of)].copy()
    prev = b[sales_mask(b, date(prior, 1, 1), date(prior, 12, 31))].copy()
    kc, kp = kpi_block(cur), kpi_block(prev)

    ex = b["_status"].map(excluded_status)
    debtor = b[b["_w"].notna() & ~ex & (b["_bal"] > 0.5)]
    open_df = b[b["_w"].isna() & ~ex].copy()
    open_df = open_df[~open_df.apply(open_excluded_row, axis=1)]
    open_df = open_df[open_df["_bucket"].isin([CAT_ROTABLE, CAT_EXPENDABLE])]

    parts = [
        f"FASTAIR — {client_title} · текстовая сводка",
        f"Срез: {source_name}",
        f"На дату: {as_of.strftime('%d.%m.%Y')}",
        "Ось итогов: дата взятия в работу",
        "",
        _year_block_text(
            f"=== {year} (с начала года) ===",
            f"01.01.{year} → {as_of.strftime('%d.%m.%Y')}",
            cur,
            kc,
        ),
        "",
        _year_block_text(
            f"=== {prior} (полный год) ===",
            f"01.01.{prior} → 31.12.{prior}",
            prev,
            kp,
        ),
        "",
        f"=== В конце {year} ===",
        (
            f"Ожидаем оплату: {fmt_int(int(debtor['_invoice'].nunique()))} зак. · "
            f"остаток {money_usd(float(debtor['_bal'].sum()))}"
        ),
        (
            f"Заказы в работе: {fmt_int(int(open_df['_invoice'].nunique()))} зак. · "
            f"сумма {money_usd(float(open_df['_sale'].sum()))}"
        ),
        "",
    ]
    return "\n".join(parts)


def _kpi_lines(df: pd.DataFrame) -> list[str]:
    k = kpi_block(df) if not df.empty else {
        "orders": 0, "revenue": 0.0, "margin": 0.0, "margin_pct": None,
        "lead_avg": None, "pay_avg": None,
    }
    mp = f"{k['margin_pct']:.1f}%" if k["margin_pct"] is not None else "—"
    lead = f"{fmt_days(k['lead_avg'])} дн." if k["lead_avg"] is not None else "—"
    pay = f"{fmt_days(k['pay_avg'])} дн." if k["pay_avg"] is not None else "—"
    return [
        f"Заказы: {fmt_int(k['orders'])}",
        f"Выручка: {money_usd(k['revenue'])}",
        f"Маржа: {money_usd(k['margin'])} ({mp})",
        f"Срок поставки (STK): {lead}",
        f"Срок оплаты: {pay}",
    ]


def _total_lines(df: pd.DataFrame) -> list[str]:
    k = kpi_block(df)
    mp = f"{k['margin_pct']:.1f}%" if k["margin_pct"] is not None else "—"
    return [
        f"Итого заказы: {fmt_int(k['orders'])}",
        f"Итого выручка: {money_usd(k['revenue'])}",
        f"Итого маржа: {money_usd(k['margin'])} ({mp})",
    ]


def _laminate_note(df: pd.DataFrame) -> str | None:
    """Примечание как в ручной правке: крупный decorative laminate."""
    if "QTY IN PO" not in df.columns:
        return None
    lam = df[
        df["_pn"].astype(str).str.contains("401U3500-54299", na=False)
        | df["_desc"].astype(str).str.upper().str.contains("DECORATIVE LAMINATE", na=False)
    ]
    if lam.empty:
        return None
    sale = float(lam["_sale"].sum())
    qty = parse_numeric(lam.iloc[0]["QTY IN PO"])
    qty_s = f"{int(qty)}ea" if qty is not None else "—"
    return f"Из них\t{money_usd(sale)} – заказ decorative laminate, {qty_s}"


def _open_item_lines(b: pd.DataFrame, as_of: date) -> list[tuple[str, bool]]:
    """Строки для конца блока 2026: (text, is_heading)."""
    ex = b["_status"].map(excluded_status)
    debtor = b[b["_w"].notna() & ~ex & (b["_bal"] > 0.5)]
    open_df = b[b["_w"].isna() & ~ex].copy()
    open_df = open_df[~open_df.apply(open_excluded_row, axis=1)]
    open_df = open_df[open_df["_bucket"].isin([CAT_ROTABLE, CAT_EXPENDABLE])]
    lines: list[tuple[str, bool]] = [
        ("Ожидаем оплату", True),
        (
            f"{fmt_int(int(debtor['_invoice'].nunique()) if not debtor.empty else 0)} зак. · "
            f"остаток {money_usd(float(debtor['_bal'].sum()) if not debtor.empty else 0.0)}",
            False,
        ),
        ("Заказы в работе", True),
        (
            f"{fmt_int(int(open_df['_invoice'].nunique()) if not open_df.empty else 0)} зак. · "
            f"сумма {money_usd(float(open_df['_sale'].sum()) if not open_df.empty else 0.0)}",
            False,
        ),
    ]
    if not open_df.empty:
        for key, title in ((CAT_ROTABLE, "ROTABLE"), (CAT_EXPENDABLE, "EXPENDABLE")):
            part = open_df[open_df["_bucket"] == key]
            if part.empty:
                continue
            lines.append(
                (
                    f"{title}: {fmt_int(int(part['_invoice'].nunique()))} зак. · "
                    f"{money_usd(float(part['_sale'].sum()))}",
                    False,
                )
            )
    return lines


def _fill_year_cell(
    cell,
    *,
    title: str,
    df: pd.DataFrame,
    open_lines: list[tuple[str, bool]] | None = None,
    footer_note: str | None = None,
) -> None:
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn

    cell.text = ""
    # title
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.space_before = Pt(0)
    run = p.add_run(title)
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(0x02, 0x2F, 0x40)
    run.font.name = "Calibri"

    def add_line(text: str, *, heading: bool = False, size: float = 9) -> None:
        para = cell.add_paragraph()
        para.paragraph_format.space_after = Pt(1)
        para.paragraph_format.space_before = Pt(1 if heading else 0)
        r = para.add_run(text)
        r.bold = heading
        r.font.size = Pt(size)
        r.font.name = "Calibri"
        if heading:
            r.font.color.rgb = RGBColor(0x02, 0x2F, 0x40)

    for line in _total_lines(df):
        add_line(line, size=9.5)
    add_line("")
    add_line("ROTABLE (+GSE/KIT)", heading=True, size=10)
    for line in _kpi_lines(df[df["_bucket"] == CAT_ROTABLE]):
        add_line(line)
    add_line("")
    add_line("EXPENDABLE (+consumable)", heading=True, size=10)
    for line in _kpi_lines(df[df["_bucket"] == CAT_EXPENDABLE]):
        add_line(line)
    if footer_note:
        add_line(footer_note, size=8.5)
    if open_lines:
        add_line("")
        for text, is_h in open_lines:
            add_line(text, heading=is_h, size=10 if is_h else 9)

    # cell vertical top
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    v_align = tc_pr.find(qn("w:vAlign"))
    if v_align is None:
        from docx.oxml import OxmlElement

        v_align = OxmlElement("w:vAlign")
        tc_pr.append(v_align)
    v_align.set(qn("w:val"), "top")


def render_docx_summary(
    b: pd.DataFrame,
    as_of: date,
    source_name: str,
    path: Path,
    client_title: str = CLIENT_TITLE,
) -> None:
    """Одна страница: 2025 | 2026 столбцами (контент как в ручной правке)."""
    from docx import Document
    from docx.shared import Pt, RGBColor, Cm
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    year = as_of.year
    prior = year - 1
    cur = b[sales_mask(b, date(year, 1, 1), as_of)].copy()
    prev = b[sales_mask(b, date(prior, 1, 1), date(prior, 12, 31))].copy()

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(1.2)
    section.right_margin = Cm(1.2)
    section.top_margin = Cm(1.0)
    section.bottom_margin = Cm(1.0)

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(9)

    title = doc.add_paragraph()
    title.paragraph_format.space_after = Pt(6)
    run = title.add_run(f"FASTAIR — {client_title} · сводка")
    run.bold = True
    run.font.size = Pt(16)
    run.font.color.rgb = RGBColor(0x02, 0x2F, 0x40)
    run.font.name = "Calibri"

    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    # full width, no grid borders
    tbl = table._tbl
    tbl_pr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    width = OxmlElement("w:tblW")
    width.set(qn("w:w"), "5000")
    width.set(qn("w:type"), "pct")
    tbl_pr.append(width)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        bdr = OxmlElement(f"w:{edge}")
        bdr.set(qn("w:val"), "nil")
        bdr.set(qn("w:sz"), "0")
        bdr.set(qn("w:space"), "0")
        bdr.set(qn("w:color"), "auto")
        borders.append(bdr)
    tbl_pr.append(borders)

    left, right = table.rows[0].cells
    # chronological: 2025 left, 2026 right
    note = _laminate_note(prev)
    _fill_year_cell(
        left,
        title=f"{prior} · полный год",
        df=prev,
        open_lines=None,
        footer_note=note,
    )
    _fill_year_cell(
        right,
        title=f"{year} · с начала года",
        df=cur,
        open_lines=_open_item_lines(b, as_of),
        footer_note=None,
    )

    # thin vertical gap via cell margins
    for cell in (left, right):
        tc_pr = cell._tc.get_or_add_tcPr()
        mar = OxmlElement("w:tcMar")
        for edge, val in (("left", "80"), ("right", "80"), ("top", "40"), ("bottom", "40")):
            node = OxmlElement(f"w:{edge}")
            node.set(qn("w:w"), val)
            node.set(qn("w:type"), "dxa")
            mar.append(node)
        tc_pr.append(mar)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)


def generate(
    taz: Path,
    out: Path,
    text_out: Path | None = None,
    docx_out: Path | None = None,
    *,
    client_re: str = CLIENT_RE,
    client_title: str = CLIENT_TITLE,
    scope_note: str = CLIENT_SCOPE,
    open_exclude: tuple[str, ...] | None = None,
) -> dict:
    global OPEN_EXCLUDE_DESC
    if open_exclude is not None:
        OPEN_EXCLUDE_DESC = open_exclude
    as_of = infer_taz_end(taz)
    raw = load_taz(taz)
    b = filter_client(prepare(raw), client_re)
    html = render_html(b, as_of, taz.name, client_title, scope_note)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html, encoding="utf-8")

    if text_out is None:
        text_out = out.with_name(out.stem + "_summary.txt")
    text = render_text_summary(b, as_of, taz.name, client_title)
    text_out.write_text(text, encoding="utf-8")

    if docx_out is None:
        docx_out = out.with_name("belavia_summary_2025_2026_2112.docx")
    render_docx_summary(b, as_of, taz.name, docx_out, client_title)

    year = as_of.year
    start = date(year, 1, 1)
    sales = b[sales_mask(b, start, as_of)]
    ks = kpi_block(sales)
    prior = year - 1
    ps = kpi_block(b[sales_mask(b, date(prior, 1, 1), date(prior, 12, 31))])
    ex = b["_status"].map(excluded_status)
    debtor_n = int((b["_w"].notna() & ~ex & (b["_bal"] > 0.5)).sum())
    open_n = int((b["_w"].isna() & ~ex).sum())
    print(
        f"as_of={as_of} client={client_title} rows={len(b)} "
        f"sales_q={ks['orders']}/{as_money(ks['revenue'])} "
        f"{prior}_sales={ps['orders']}/{as_money(ps['revenue'])} "
        f"pay_avg={ks['pay_avg']} n={ks['pay_n']} "
        f"debtor_lines={debtor_n} open_lines={open_n}"
    )
    print(f"wrote {out}")
    print(f"wrote {text_out}")
    print(f"wrote {docx_out}")
    return {"sales": ks, "prior": ps}


CLIENTS = {
    "belavia": {
        "re": CLIENT_RE,
        "title": "Белавиа",
        "scope": "",
        "open_exclude": OPEN_EXCLUDE_DESC,
        "out": Path("output/belavia_year_open_2112.html"),
        "text": Path("output/belavia_summary_2025_2026_2112.txt"),
        "docx": Path("output/belavia_summary_2025_2026_2112.docx"),
    },
    "utg": {
        "re": UTG_RE,
        "title": "UTG",
        "scope": "В сводку входят заказчики ТАЗ «UTG» и «Компонентс (UTG)».",
        "open_exclude": (),
        "out": Path("output/utg_year_open_2112.html"),
        "text": Path("output/utg_summary_2025_2026_2112.txt"),
        "docx": Path("output/utg_summary_2025_2026_2112.docx"),
    },
}


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--client", choices=sorted(CLIENTS), default="belavia")
    parser.add_argument(
        "--taz",
        type=Path,
        default=Path("/tmp/taz_history/ТАЗ 21.12.2026.xlsx"),
    )
    parser.add_argument("--out", type=Path, default=None)
    parser.add_argument("--text-out", type=Path, default=None)
    parser.add_argument("--docx-out", type=Path, default=None)
    args = parser.parse_args()
    spec = CLIENTS[args.client]
    generate(
        args.taz,
        args.out or spec["out"],
        args.text_out or spec["text"],
        args.docx_out or spec["docx"],
        client_re=spec["re"],
        client_title=spec["title"],
        scope_note=spec["scope"],
        open_exclude=spec["open_exclude"],
    )


if __name__ == "__main__":
    main()
