# -*- coding: utf-8 -*-
"""Обработка запросов, расчёт показателей отчёта и формирование xlsx.

Расчёт полностью повторяет формулы шаблона
«111TEST_Шаблон для выгрузки.xlsx» (лист general_report, строки 1003–1017):

  Таблица 1 — «Оценка качества оказания услуг. Расчет процента Запросов,
  решенных в нормативное время решения»:
      Qi закр.норм = COUNTIFS(priority=P; H<>""; J="да")
      Qi закр.     = COUNTIFS(priority=P; H<>"")
      Процент      = IFERROR(Qi закр.норм / Qi закр.; 1)
      Достижение   = IF(Процент >= Цель; "да"; "нет")

  Таблица 2 — «Оценка качества оказания услуг. Расчет числа «штрафных» Запросов»:
      Qi поступило   = COUNTIF(priority=P)
      Qi незакр.норм = Qi поступило − Qi закр.
      Qi закр.норм   = Qi закр.норм (из таблицы 1)
      Ni штраф       = IF(Достижение="да"; 0; ROUNDUP((Qi закр. × Pi′) − Qi закр.норм; 0))
"""
from __future__ import annotations

import io
import math
import json
import os
import re
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_CEILING, ROUND_FLOOR

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ------------------------------------------------------------------ Константы
ORG_KEY = "Калининградская область"
ORG_NAME = "Калининградская область"
PROJECT_KEY = "GSS"
CONTRACT = "ЗАПОЛНИТЬ"
JIRA_BASE_URL = "https://medsd.bars.group"

PRIORITIES = ["Неотложный", "Высокий", "Средний", "Обычный"]
TARGETS = {"Неотложный": 0.95, "Высокий": 0.90, "Средний": 0.90, "Обычный": 0.90}

MONTHS_GENITIVE = [
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "template.xlsx")
REPORT_SUFFIX = " отчет по этапу.xlsx"

# Выгрузка «MEDDEV»: номер сделки зависит от выбранного при авторизации региона.
DEAL_BY_REGION = {"Калининградская область": "73-26", "Чеченская республика": "204-26"}
DEFAULT_DEAL = "73-26"
# Статусы MEDDEV, которые НЕ выгружаются в xlsx (решена / закрыта / отменена / ожидание патча и т.п.).
DONE_STATUSES = ("решен", "закрыт", "отмен", "ожидание патча")
DEFAULT_DEAL = "73-26"
FIO_ADDED = "Галкина Е.Б"
MEDDEV_EXPORT_HEADERS = [
    "Регион", "Номер сделки", "ФИО (кто добавил)", "Номер тикета GSS", "Номер задачи",
    "Тема задачи", "Команда ART", "Статус MEDDEV", "Обоснование запроса для включения в спринт",
]

RAW_CREATED_FMT = "%Y-%m-%dT%H:%M:%S.%f%z"
DISPLAY_FMT = "%d.%m.%Y %H:%M"


# ------------------------------------------------------------------ Утилиты
def excel_roundup(value: float, digits: int = 0) -> int:
    """Аналог Excel ROUNDUP(x; 0): округление от нуля."""
    dec = Decimal(str(value))
    quant = Decimal(1).scaleb(-digits)
    if dec >= 0:
        return int(dec.quantize(quant, rounding=ROUND_CEILING))
    return int(dec.quantize(quant, rounding=ROUND_FLOOR))


def sanitize_filename(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", name).strip()


def parse_display_datetime(value: str | None) -> str | None:
    """ISO-строка Jira → «ДД.ММ.ГГГГ ЧЧ:ММ» (как в оригинальном exe)."""
    if not value:
        return None
    try:
        return datetime.strptime(value, RAW_CREATED_FMT).strftime(DISPLAY_FMT)
    except ValueError:
        try:
            return datetime.fromisoformat(value.replace("Z", "+00:00")).strftime(DISPLAY_FMT)
        except ValueError:
            return value


def parse_date_param(value: str) -> date:
    """Дата из формы: ДД.ММ.ГГГГ (как в exe) или ГГГГ-ММ-ДД (input type=date)."""
    value = (value or "").strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Неверный формат даты: «{value}». Ожидается ДД.ММ.ГГГГ")


# ------------------------------------------------------------------ Преобразование
def issue_to_row(issue: dict) -> dict:
    """Запись запроса Jira → строка отчёта (колонки A–J листа general_report)."""
    from jira_client import extract_service_name  # локальный импорт, чтобы модуль был автономным

    fields = issue.get("fields") or {}
    rendered = issue.get("renderedFields") or {}
    priority = fields.get("priority") or {}
    status = fields.get("status") or {}
    issuetype = fields.get("issuetype") or {}

    created_iso = fields.get("created")
    resolved_iso = fields.get("resolutiondate")
    created_dt = None
    if created_iso:
        try:
            created_dt = datetime.strptime(created_iso, RAW_CREATED_FMT)
        except ValueError:
            created_dt = None

    # В оригинале: SLABreached = "Нет", если поле customfield_11538 заполнено, иначе "Да".
    sla = "Нет" if fields.get("customfield_11538") else "Да"

    # «Задача производства»: значение из customfield_10406-val (ключ/URL + статус при наличии).
    prod_raw = fields.get("customfield_10406") or rendered.get("customfield_10406") or ""
    prod_key, prod_status = "", ""
    if isinstance(prod_raw, str) and prod_raw.strip():
        text = prod_raw.strip()
        m = re.search(r"(?:MEDDEV|SW|GSS|jira-medmis)[\w.\-]*-\d+", text, re.I) or re.search(r"[\w.\-]+-\d+", text)
        if m:
            prod_key = m.group(0).upper()
        for sep in ("|", ";", ","):
            if sep in text:
                parts = [p.strip() for p in text.split(sep) if p.strip()]
                if len(parts) > 1:
                    prod_status = parts[1]
                    break
    elif isinstance(prod_raw, dict):
        prod_key = prod_raw.get("key") or prod_raw.get("value") or prod_raw.get("name") or ""
        prod_status = prod_raw.get("status") or prod_raw.get("statusName") or ""

    row = {
        "service": extract_service_name(fields, rendered),
        "key": issue.get("key") or "",
        "summary": fields.get("summary") or "",
        "issuetype": issuetype.get("name") or "",
        "priority": priority.get("name") or "",
        "status": status.get("name") or "",
        "created": parse_display_datetime(created_iso) or "",
        "resolved": parse_display_datetime(resolved_iso) or "",
        "resolution": "Готово" if fields.get("resolution") else "Решается в соответствии с регламентом",
        "sla": sla,
        "created_date": created_dt.strftime("%Y-%m-%d") if created_dt else "",
        "prod_key": prod_key,
        "prod_status": prod_status,
        "region": issue.get("_region") or "",
    }
    return row


def build_rows(issues: list[dict]) -> list[dict]:
    rows = [issue_to_row(i) for i in issues]
    rows.sort(key=lambda r: (r["created_date"], r["key"]), reverse=True)
    return rows


# ------------------------------------------------------------------ Показатели
def _sla_yes(value: str | None) -> bool:
    # Excel-функция COUNTIFS сравнивает без учёта регистра, «да» == «Да».
    return (value or "").strip().lower() == "да"


def calculate_metrics(rows: list[dict]) -> dict:
    """Расчёт таблиц 1 и 2 отчёта (формулы листа general_report)."""
    table1 = []
    table2 = []
    for priority in PRIORITIES:
        target = TARGETS[priority]
        subset = [r for r in rows if (r.get("priority") or "") == priority]
        incoming = len(subset)
        closed_rows = [r for r in subset if r.get("resolved")]
        closed = len(closed_rows)
        closed_on_time = sum(1 for r in closed_rows if _sla_yes(r.get("sla")))

        # D=IFERROR(B/C,1): при отсутствии закрытых запросов показатель = 100 %
        pct = (closed_on_time / closed) if closed else 1.0
        achieved = pct >= target

        table1.append({
            "priority": priority,
            "closed_on_time": closed_on_time,
            "closed": closed,
            "pct": pct,
            "pct_display": round(pct * 100, 1),
            "target": target,
            "target_display": round(target * 100, 0),
            "achieved": "да" if achieved else "нет",
        })

        not_closed = incoming - closed
        if achieved:
            penalty = 0
        else:
            # ROUNDUP(((B-C)*E)-D; 0) = ROUNDUP(closed*target - closed_on_time; 0)
            raw = Decimal(closed) * Decimal(str(target)) - Decimal(closed_on_time)
            penalty = excel_roundup(raw, 0) if raw > 0 else 0

        table2.append({
            "priority": priority,
            "incoming": incoming,
            "not_closed_norm": not_closed,
            "closed_norm": closed_on_time,
            "target": target,
            "target_display": round(target * 100, 0),
            "penalty": penalty,
        })

    totals = {
        "incoming": sum(t["incoming"] for t in table2),
        "not_closed_norm": sum(t["not_closed_norm"] for t in table2),
        "closed_norm": sum(t["closed_norm"] for t in table2),
        "penalty": sum(t["penalty"] for t in table2),
    }

    total = len(rows)
    closed_total = sum(1 for r in rows if r.get("resolved"))
    ontime_total = sum(1 for r in rows if r.get("resolved") and _sla_yes(r.get("sla")))
    breached_total = sum(1 for r in rows if not _sla_yes(r.get("sla")))
    kpi = {
        "total": total,
        "closed": closed_total,
        "open": total - closed_total,
        "on_time": ontime_total,
        "on_time_pct": round((ontime_total / closed_total * 100) if closed_total else 100.0, 1),
        "penalty": totals["penalty"],
        "sla_breaches": breached_total,
        "other_priority": total - totals["incoming"],
    }
    return {"table1": table1, "table2": table2, "totals": totals, "kpi": kpi}


def build_charts(rows: list[dict], metrics: dict, start_date: date | None = None,
                 end_date: date | None = None) -> dict:
    """Компактные данные для графиков дашборда."""
    # 1. SLA по приоритетам (из таблицы 1)
    by_priority = [{
        "priority": t["priority"],
        "closed": t["closed"],
        "closed_on_time": t["closed_on_time"],
        "pct": round(t["pct"] * 100, 1),
        "target": t["target_display"],
        "achieved": t["achieved"],
    } for t in metrics["table1"]]

    # 2. Статусы
    from collections import Counter
    status_counter = Counter(r.get("status") or "—" for r in rows)
    by_status = [{"name": k, "count": v} for k, v in status_counter.most_common()]

    # 3. Поступление по дням (или по месяцам, если период длинный)
    days = {}
    if start_date and end_date and (end_date - start_date).days <= 180:
        cur = start_date
        while cur <= end_date:
            days[cur.strftime("%Y-%m-%d")] = 0
            cur += timedelta(days=1)
        for r in rows:
            d = r.get("created_date") or ""
            if d in days:
                days[d] += 1
        timeline = [{"label": d, "count": days[d]} for d in sorted(days)]
        timeline_kind = "day"
    else:
        months = {}
        for r in rows:
            d = r.get("created_date") or ""
            if len(d) >= 7:
                months[d[:7]] = months.get(d[:7], 0) + 1
        timeline = [{"label": m, "count": months[m]} for m in sorted(months)]
        timeline_kind = "month"

    # 4. Топ функций/сервисов
    service_counter = Counter(r.get("service") or "не указано" for r in rows)
    by_service = [{"name": k, "count": v} for k, v in service_counter.most_common(8)]

    # 5. Типы запросов
    type_counter = Counter(r.get("issuetype") or "—" for r in rows)
    by_type = [{"name": k, "count": v} for k, v in type_counter.most_common()]

    return {
        "by_priority": by_priority,
        "by_status": by_status,
        "timeline": timeline,
        "timeline_kind": timeline_kind,
        "by_service": by_service,
        "by_type": by_type,
    }


# ------------------------------------------------------------------ Экспорт xlsx
def period_text(start: date, end: date) -> str:
    """«Период формирования Отчета — с «1» октября по «18» декабря 2026 г.»"""
    if start.year == end.year:
        return (f"Период формирования Отчета — с «{start.day}» {MONTHS_GENITIVE[start.month - 1]} "
                f"по «{end.day}» {MONTHS_GENITIVE[end.month - 1]} {end.year} г.")
    return (f"Период формирования Отчета — с «{start.day}» {MONTHS_GENITIVE[start.month - 1]} {start.year} г. "
            f"по «{end.day}» {MONTHS_GENITIVE[end.month - 1]} {end.year} г.")


def export_filename(org_name: str = ORG_NAME) -> str:
    return f"{sanitize_filename(org_name)}{REPORT_SUFFIX}"


def build_report_xlsx(rows: list[dict], period_start: date, period_end: date,
                      contract_start: date, org_name: str = ORG_NAME,
                      contract: str = CONTRACT, template_path: str = TEMPLATE_PATH) -> bytes:
    """Заполняет шаблон отчёта и возвращает xlsx в виде байтов.

    Повторяет save_to_pattern_xlsm из оригинального exe:
      * A2 — «Государственный контракт <contract> от <дата>»;
      * A3 — наименование организации;
      * данные с 7-й строки, колонки A–J;
      * колонка B — гиперссылка на запрос в Jira;
      * строки после последней заполненной (до 999) скрываются.
    Дополнительно корректно заполняется A4 — период формирования отчёта
    (в оригинальном exe там оставалась строка-заглушка из шаблона).
    """
    book = load_workbook(template_path)
    sheet = book.worksheets[0]
    max_col = 10
    font_header = Font(name="Times New Roman", bold=True)
    center = Alignment(horizontal="center")

    sheet.cell(row=2, column=1, value=f"Государственный контракт {contract} от {contract_start.strftime('%d.%m.%Y')}")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    sheet.cell(row=3, column=1, value=org_name)
    sheet.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_col)
    for col in range(1, max_col + 1):
        sheet.cell(row=2, column=col).font = font_header
        sheet.cell(row=2, column=col).alignment = center
        sheet.cell(row=3, column=col).font = font_header
        sheet.cell(row=3, column=col).alignment = center

    # Период формирования отчёта
    sheet.cell(row=4, column=1, value=period_text(period_start, period_end))
    sheet.cell(row=4, column=1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    start_row = 7
    wrap_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    link_font = Font(color="0000FF", underline="single")

    for idx, row in enumerate(rows):
        r = start_row + idx
        values = [
            row.get("service") or "",
            row.get("key") or "",
            row.get("summary") or "",
            row.get("issuetype") or "",
            row.get("priority") or "",
            row.get("status") or "",
            row.get("created") or "",
            row.get("resolved") or "",
            row.get("resolution") or "",
            row.get("sla") or "",
        ]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row=r, column=col, value=str(value) if value is not None else "")
            cell.alignment = wrap_left
        key = (row.get("key") or "").strip()
        if key:
            key_cell = sheet.cell(row=r, column=2)
            key_cell.value = key
            key_cell.hyperlink = f"{JIRA_BASE_URL.rstrip('/')}/browse/{key}"
            key_cell.font = link_font
        sheet.row_dimensions[r].height = None

    last_data_row = start_row + len(rows) - 1 if rows else 5
    for row_num in range(last_data_row + 1, 1000):
        sheet.row_dimensions[row_num].hidden = True

    # Excel пересчитает формулы таблиц 1–2 при открытии файла.
    try:
        book.calculation.fullCalcOnLoad = True
    except Exception:  # noqa: BLE001
        pass

    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def _meddev_status_kind(status: str) -> str:
    """new | ok | wait — для цвета ячейки статуса MEDDEV (и пилюли, и xlsx)."""
    low = (status or "").lower()
    if "нов" in low:
        return "new"
    if any(k in low for k in ("решен", "закрыт", "выполнен", "готово", "ожидание патча")):
        return "ok"
    return "wait"


def _meddev_justification(row: dict) -> str:
    """Только блок эскалации (без преамбулы «Включить в ближайший спринт…» и без «Ожидаемый результат…»)."""
    summary = (row.get("summary") or "").strip()
    service = (row.get("service") or "").strip()
    low = f"{summary} {service}".lower()

    patient_kw = ("пациент", "запис", "регистратур", "приём", "прием", "расписани", "талон", "поликлиник")
    biz_kw = ("отчёт", "отчет", "выгруз", "интеграц", "обмен", "мис", "1с", "счёт", "счет", "оплат", "договор", "этап", "штраф", "sla", "норматив", "квитанци")
    if any(k in low for k in patient_kw):
        imp = "Задача напрямую влияет на пациентов медицинской организации — запись и приём"
        if "запис" in low or "регистратур" in low:
            imp += " (электронная регистратура: обращения пациентов не проходят или запись идёт с задержками)"
        elif "расписани" in low or "талон" in low:
            imp += " (расписание и талоны: пациенты не могут попасть на приём)"
        else:
            imp += " (обращения пациентов и приём в медицинской организации)"
        imp += " — риск для потока пациентов и сроков оказания услуг"
        return imp + "."
    if any(k in low for k in biz_kw):
        imp = "Задача влияет на бизнес-процессы медицинской организации"
        if "выгруз" in low or "отчёт" in low or "отчет" in low:
            imp += " (формирование и передача отчётности и выгрузок по этапу)"
        elif "интеграц" in low or "обмен" in low or "мис" in low:
            imp += " (обмен данными между системами МИС/1С — задерживает сквозные процессы)"
        elif "штраф" in low or "sla" in low:
            imp += " (риск нарушения SLA и штрафных санкций по этапу)"
        else:
            imp += " (обработка обращений и внутренние процессы медицинской организации)"
        imp += " — риск задержек в оказании услуг и работе подразделений"
        return imp + "."
    svc = f" по сервису «{service}»" if service else ""
    return (f"Задача влияет на обработку обращений пациентов и бизнес-процессы "
            f"медицинской организации{svc} — риск задержек в оказании услуг и работе подразделений, "
            f"требуется выполнение в ближайшем спринте.")


def build_meddev_xlsx(rows: list[dict], region: str | None = None, org_name: str | None = None) -> bytes:
    """Выгрузка только строк с непустой «Задачей производства» (MEDDEV).

    Колонки: Регион | Номер сделки | ФИО (кто добавил) | Номер тикета GSS | Номер задачи |
    Тема задачи | Команда ART | Статус MEDDEV | Обоснование запроса для включения в спринт.
    Номер сделки: Калининградская область → 73-26, Чеченская республика → 204-26 (из выбранного при авторизации региона).
    """
    org = org_name or region or ORG_NAME
    deal = DEAL_BY_REGION.get(org, DEFAULT_DEAL)
    fio = FIO_ADDED
    header_fill = PatternFill("solid", fgColor="1F2937")
    new_fill = PatternFill("solid", fgColor="FECACA")
    new_font = Font(color="B91C1C", bold=True)
    ok_fill = PatternFill("solid", fgColor="D1FAE5")
    wait_fill = PatternFill("solid", fgColor="FEF3C7")
    thin = PatternFill("solid", fgColor="E5E7EB")

    wb = Workbook()
    ws = wb.active
    ws.title = "MEDDEV"
    ws.append(MEDDEV_EXPORT_HEADERS[:9])
    header_row = ws[1]
    for cell in header_row:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    widths = [22, 14, 18, 18, 20, 56, 26, 16, 18, 80]
    for i, w in enumerate(widths, start=1):
        col_letter = (chr(64 + i) if i <= 26 else "AA")
        if i <= ws.max_column:
            ws.column_dimensions[col_letter].width = w
        else:
            break

    for r in rows or []:
        prod_key = (r.get("prod_key") or r.get("prod") or "").strip()
        if not prod_key:
            continue
        prod_status = (r.get("prod_status") or r.get("prod_state") or "").strip()
        if any(k in prod_status.lower() for k in DONE_STATUSES):
            continue  # решена / закрыта / отменена — не выгружаем
        summary = (r.get("summary") or "").strip()
        key = (r.get("key") or "").strip()
        prod_art = (r.get("prod_art") or "").strip()
        row_region = r.get("region") or region or ORG_NAME
        row_deal = DEAL_BY_REGION.get(row_region, DEFAULT_DEAL)
        justification = _meddev_justification({
            "summary": summary,
            "key": key,
            "prod_key": prod_key,
            "prod_status": prod_status,
            "prod_art": prod_art,
            "service": r.get("service") or "",
        })
        row_values = [row_region, row_deal, fio, key, prod_key, summary, prod_art, prod_status, justification]
        ws.append(row_values)
        kind = _meddev_status_kind(prod_status)
        status_cell = ws.cell(row=ws.max_row, column=8)
        if kind == "new":
            status_cell.fill = new_fill
            status_cell.font = new_font
        elif kind == "ok":
            status_cell.fill = ok_fill
        else:
            status_cell.fill = wait_fill
        ws.cell(row=ws.max_row, column=6).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=ws.max_row, column=9).alignment = Alignment(wrap_text=True, vertical="top")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{ws.cell(row=1, column=9).coordinate}"
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def build_payload(rows: list[dict], period_start: date, period_end: date,
                  contract_start: date, jql: str = "", user: str = "",
                  org_name: str | None = None) -> dict:
    """Полный ответ API для дашборда."""
    org = org_name or ORG_NAME
    metrics = calculate_metrics(rows)
    charts = build_charts(rows, metrics, period_start, period_end)
    return {
        "meta": {
            "org": org,
            "project": PROJECT_KEY,
            "contract": CONTRACT,
            "contract_start": contract_start.strftime("%d.%m.%Y"),
            "period_start": period_start.strftime("%d.%m.%Y"),
            "period_end": period_end.strftime("%d.%m.%Y"),
            "period_label": period_text(period_start, period_end),
            "jql": jql,
            "user": user,
            "generated_at": datetime.now().strftime("%d.%m.%Y %H:%M:%S"),
            "filename": export_filename(org_name=org),
        },
        "kpi": metrics["kpi"],
        "table1": metrics["table1"],
        "table2": metrics["table2"],
        "totals": metrics["totals"],
        "charts": charts,
        "rows": rows,
    }
