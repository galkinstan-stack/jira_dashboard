# -*- coding: utf-8 -*-
"""Тесты дашборда «Оценка качества оказания услуг» (Калининградская область / GSS).

Запуск:  python -m unittest discover -s tests -v

Живые тесты Jira запускаются, только если заданы переменные окружения
JIRA_LOGIN и JIRA_PASSWORD (логин/пароль в файлы не записываются).
"""
from __future__ import annotations

import io
import json
import os
import socket
import subprocess
import sys
import time
import unittest
import urllib.error
import urllib.request
from datetime import date, datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import report as rpt  # noqa: E402
from jira_client import JiraClient, extract_service_name  # noqa: E402

from openpyxl import load_workbook  # noqa: E402

SNAPSHOT_REPORT = r"C:\Users\user\Desktop\OpenCode\PC\Выгрузки\Готовые выгрузки\САМГМУ_СОКОД\ФГБОУ ВО СамГМУ Минздрава России отчет по этапу.xlsx"
JIRA_URL = "https://medsd.bars.group"
JIRA_LOGIN = os.environ.get("JIRA_LOGIN", "").strip()
JIRA_PASSWORD = os.environ.get("JIRA_PASSWORD", "")


# ------------------------------------------------------------------ helpers
def make_row(priority="Средний", resolved="", sla="Да", **kw):
    row = {
        "service": "Врач стационара",
        "key": "GSS-1",
        "summary": "Тестовый запрос",
        "issuetype": "Запрос на обслуживание",
        "priority": priority,
        "status": "Закрыт" if resolved else "В работе",
        "created": "01.11.2026 10:00",
        "resolved": resolved,
        "resolution": "Готово" if resolved else "Решается в соответствии с регламентом",
        "sla": sla,
        "created_date": "2026-11-01",
    }
    row.update(kw)
    return row


def rows_from_workbook(path):
    """Строки отчёта (A–J, начиная с 7-й) → список словарей дашборда."""
    wb = load_workbook(path, data_only=False)
    ws = wb.worksheets[0]
    out = []
    for r in range(7, 1000):
        key = ws.cell(r, 2).value
        if not key:
            break
        out.append({
            "service": ws.cell(r, 1).value or "",
            "key": key,
            "summary": ws.cell(r, 3).value or "",
            "issuetype": ws.cell(r, 4).value or "",
            "priority": ws.cell(r, 5).value or "",
            "status": ws.cell(r, 6).value or "",
            "created": ws.cell(r, 7).value or "",
            "resolved": ws.cell(r, 8).value or "",
            "resolution": ws.cell(r, 9).value or "",
            "sla": ws.cell(r, 10).value or "",
        })
    return out


def excel_formula_oracle(ws, rows):
    """Независимый расчёт итоговых таблиц прямо по формулам листа (строки 1003–1017).

    Повторяет ровно то, что записано в ячейках шаблона:
      B1005 = COUNTIFS(E; P; H; <>""; J; "да"), C1005 = COUNTIFS(E; P; H; <>""),
      D = IFERROR(B/C;1), F = IF(D>=E;"да";"нет"),
      B1013 = COUNTIF(E; P), C1013 = B1013-C1005, D1013 = B1005,
      F1013 = IF(F1005="да";0;ROUNDUP((B1013-C1013)*E1013-D1013;0)).
    """
    import math
    prios = [ws.cell(r, 1).value for r in range(1005, 1009)]
    table1 = []
    for i, p in enumerate(prios):
        target = ws.cell(1005 + i, 5).value
        closed_ontime = sum(1 for r in rows if r["priority"] == p and r["resolved"] and str(r["sla"]).lower() == "да")
        closed = sum(1 for r in rows if r["priority"] == p and r["resolved"])
        pct = closed_ontime / closed if closed else 1
        table1.append({"closed_on_time": closed_ontime, "closed": closed, "pct": pct, "target": target,
                       "achieved": "да" if pct >= target else "нет"})
    table2 = []
    for i, p in enumerate(prios):
        t1 = table1[i]
        incoming = sum(1 for r in rows if r["priority"] == p)
        not_closed = incoming - t1["closed"]
        target = ws.cell(1013 + i, 5).value
        if t1["achieved"] == "да":
            penalty = 0
        else:
            raw = (incoming - not_closed) * target - t1["closed_on_time"]
            penalty = int(math.ceil(raw)) if raw >= 0 else -int(math.ceil(-raw))
        table2.append({"priority": p, "incoming": incoming, "not_closed_norm": not_closed,
                       "closed_norm": t1["closed_on_time"], "target": target, "penalty": penalty})
    return table1, table2


def free_port():
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    port = s.getsockname()[1]
    s.close()
    return port


def http_json(url, payload=None, method=None, timeout=90):
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    req = urllib.request.Request(url, data=data, method=method or ("POST" if data is not None else "GET"),
                                 headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, resp.headers, resp.read()
    except urllib.error.HTTPError as exc:
        return exc.code, exc.headers, exc.read()


# ================================================================== tests
class TestMetrics(unittest.TestCase):
    def test_roundup_matches_excel(self):
        self.assertEqual(rpt.excel_roundup(0.2), 1)
        self.assertEqual(rpt.excel_roundup(0.0), 0)
        self.assertEqual(rpt.excel_roundup(3.0), 3)
        self.assertEqual(rpt.excel_roundup(3.0000001), 4)
        self.assertEqual(rpt.excel_roundup(-1.5), -2)
        self.assertEqual(rpt.excel_roundup(63.9 - 60), 4)

    def test_sla_target_breach_produces_penalty(self):
        rows = []
        # Средний: 10 поступило, 8 закрыто, 7 в срок → 87.5 % < 90 % → штраф ROUNDUP(8*0.9-7)=1
        for i in range(7):
            rows.append(make_row(resolved="02.11.2026 10:00", sla="Да"))
        rows.append(make_row(resolved="02.11.2026 10:00", sla="Нет"))
        for i in range(2):
            rows.append(make_row(resolved="", sla="Да"))
        m = rpt.calculate_metrics(rows)
        t1 = {t["priority"]: t for t in m["table1"]}
        t2 = {t["priority"]: t for t in m["table2"]}
        self.assertEqual(t1["Средний"]["closed"], 8)
        self.assertEqual(t1["Средний"]["closed_on_time"], 7)
        self.assertAlmostEqual(t1["Средний"]["pct"], 0.875)
        self.assertEqual(t1["Средний"]["achieved"], "нет")
        self.assertEqual(t2["Средний"]["incoming"], 10)
        self.assertEqual(t2["Средний"]["not_closed_norm"], 2)
        self.assertEqual(t2["Средний"]["closed_norm"], 7)
        self.assertEqual(t2["Средний"]["penalty"], 1)
        self.assertEqual(m["totals"]["penalty"], 1)
        self.assertEqual(m["kpi"]["total"], 10)
        self.assertEqual(m["kpi"]["closed"], 8)
        self.assertEqual(m["kpi"]["sla_breaches"], 1)

    def test_achieved_gives_zero_penalty(self):
        rows = [make_row(resolved="02.11.2026 10:00", sla="Да") for _ in range(9)]
        rows.append(make_row(resolved="02.11.2026 10:00", sla="Нет"))
        m = rpt.calculate_metrics(rows)
        t1 = {t["priority"]: t for t in m["table1"]}
        t2 = {t["priority"]: t for t in m["table2"]}
        self.assertAlmostEqual(t1["Средний"]["pct"], 0.9)
        self.assertEqual(t1["Средний"]["achieved"], "да")   # 90 % >= 90 %
        self.assertEqual(t2["Средний"]["penalty"], 0)

    def test_no_closed_requests_is_100_percent(self):
        rows = [make_row(resolved="", sla="Да") for _ in range(3)]
        m = rpt.calculate_metrics(rows)
        t1 = {t["priority"]: t for t in m["table1"]}
        t2 = {t["priority"]: t for t in m["table2"]}
        self.assertEqual(t1["Средний"]["closed"], 0)
        self.assertEqual(t1["Средний"]["pct"], 1.0)          # IFERROR(B/C;1)
        self.assertEqual(t1["Средний"]["achieved"], "да")
        self.assertEqual(t2["Средний"]["not_closed_norm"], 3)
        self.assertEqual(t2["Средний"]["penalty"], 0)

    def test_sla_yes_case_insensitive(self):
        rows = [make_row(resolved="02.11.2026 10:00", sla="да"), make_row(resolved="02.11.2026 10:00", sla="ДА")]
        m = rpt.calculate_metrics(rows)
        self.assertEqual(m["table1"][2]["closed_on_time"], 2)

    def test_priorities_are_separate_and_totals_sum(self):
        rows = [make_row("Высокий", resolved="02.11.2026 10:00", sla="Да"),
                make_row("Высокий", resolved="02.11.2026 10:00", sla="Нет"),
                make_row("Средний", resolved="02.11.2026 10:00", sla="Нет"),
                make_row("Средний", resolved="02.11.2026 10:00", sla="Нет"),
                make_row("Обычный", resolved="", sla="Да")]
        m = rpt.calculate_metrics(rows)
        t2 = {t["priority"]: t for t in m["table2"]}
        self.assertEqual(t2["Неотложный"]["incoming"], 0)
        self.assertEqual(t2["Высокий"]["incoming"], 2)
        self.assertEqual(t2["Средний"]["incoming"], 2)
        self.assertEqual(t2["Обычный"]["incoming"], 1)
        self.assertEqual(m["totals"]["incoming"], 5)
        self.assertEqual(m["totals"]["penalty"], sum(t["penalty"] for t in m["table2"]))
        self.assertEqual(m["kpi"]["total"], 5)

    def test_unknown_priority_is_reported_separately(self):
        rows = [make_row("Низкий", resolved="02.11.2026 10:00", sla="Да"),
                make_row("Средний", resolved="02.11.2026 10:00", sla="Да")]
        m = rpt.calculate_metrics(rows)
        self.assertEqual(m["kpi"]["total"], 2)
        self.assertEqual(m["totals"]["incoming"], 1)
        self.assertEqual(m["kpi"]["other_priority"], 1)


class TestRowNormalization(unittest.TestCase):
    def test_issue_to_row_mirrors_exe(self):
        issue = {
            "key": "GSS-524797",
            "fields": {
                "summary": "Тема запроса",
                "issuetype": {"name": "Запрос на обслуживание"},
                "priority": {"name": "Средний"},
                "status": {"name": "Закрыт"},
                "created": "2026-12-12T17:01:18.000+0300",
                "resolutiondate": "2026-12-14T07:25:46.000+0300",
                "resolution": {"name": "Готово"},
                "customfield_10804": ["10707"],
                "customfield_11538": None,
            },
            "renderedFields": {"customfield_10804": "<p>Врач стационара</p>"},
        }
        row = rpt.issue_to_row(issue)
        self.assertEqual(row["service"], "Врач стационара")
        self.assertEqual(row["key"], "GSS-524797")
        self.assertEqual(row["created"], "12.12.2026 17:01")
        self.assertEqual(row["resolved"], "14.12.2026 07:25")
        self.assertEqual(row["resolution"], "Готово")
        self.assertEqual(row["sla"], "Да")
        self.assertEqual(row["created_date"], "2026-12-12")

    def test_breached_sla_and_open_issue(self):
        issue = {
            "key": "GSS-1",
            "fields": {
                "summary": "Открытый",
                "issuetype": {"name": "Инцидент"},
                "priority": {"name": "Высокий"},
                "status": {"name": "В работе"},
                "created": "2026-11-18T08:42:00.000+0300",
                "resolutiondate": None,
                "resolution": None,
                "customfield_10804": ["10855"],
                "customfield_11538": "2026-11-18T10:45:00.000+0300",
            },
            "renderedFields": {"customfield_10804": "Реестры счетов (Поликлиника)"},
        }
        row = rpt.issue_to_row(issue)
        self.assertEqual(row["resolved"], "")
        self.assertEqual(row["resolution"], "Решается в соответствии с регламентом")
        self.assertEqual(row["sla"], "Нет")
        self.assertEqual(row["service"], "Реестры счетов (Поликлиника)")

    def test_service_fallbacks(self):
        self.assertEqual(extract_service_name({}, {}), "не указано")
        self.assertEqual(extract_service_name({"customfield_10804": "10707"}, {"customfield_10804": "Врач стационара"}), "Врач стационара")
        self.assertEqual(extract_service_name({"customfield_10804": [{"value": "ЛИС"}]}, {}), "ЛИС")

    def test_date_parsing(self):
        self.assertEqual(rpt.parse_date_param("30.09.2026"), date(2026, 9, 30))
        self.assertEqual(rpt.parse_date_param("2026-09-30"), date(2026, 9, 30))
        with self.assertRaises(ValueError):
            rpt.parse_date_param("30/09/2026")

    def test_period_text(self):
        self.assertEqual(rpt.period_text(date(2026, 10, 1), date(2026, 12, 18)),
                         "Период формирования Отчета — с «1» октября по «18» декабря 2026 г.")
        self.assertEqual(rpt.period_text(date(2025, 12, 28), date(2026, 1, 18)),
                         "Период формирования Отчета — с «28» декабря 2025 г. по «18» января 2026 г.")


class TestExport(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not (JIRA_LOGIN and JIRA_PASSWORD):
            raise unittest.SkipTest("нет JIRA_LOGIN/JIRA_PASSWORD — экспорт проверяется в live-тестах")
        client = JiraClient(JIRA_URL, JIRA_LOGIN, JIRA_PASSWORD)
        from jira_client import fetch_issues
        issues, _ = fetch_issues(client, rpt.ORG_KEY, rpt.PROJECT_KEY, "2026-10-01", "2026-12-15")
        cls.rows = rpt.build_rows(issues)

    def test_export_matches_template_and_metrics(self):
        rows = self.rows
        xlsx = rpt.build_report_xlsx(rows, date(2026, 10, 1), date(2026, 12, 15), date(2026, 9, 30))
        self.assertTrue(xlsx[:2] == b"PK")
        wb = load_workbook(io.BytesIO(xlsx))
        ws = wb.worksheets[0]
        self.assertEqual(ws.title, "general_report")
        self.assertEqual(ws["A2"].value, "Государственный контракт ЗАПОЛНИТЬ от 30.09.2026")
        self.assertEqual(ws["A3"].value, "Калининградская область")
        self.assertEqual(ws["A4"].value, "Период формирования Отчета — с «1» октября по «15» декабря 2026 г.")
        # шапка таблицы не тронута
        self.assertEqual(ws["A6"].value, "Функция, Сервис")
        self.assertEqual(ws["J6"].value.strip(), "Соблюдение нормативного времени решения (да/нет)")
        # данные
        first = rows[0]
        self.assertEqual(ws["A7"].value, first["service"])
        self.assertEqual(ws["B7"].value, first["key"])
        self.assertEqual(ws["B7"].hyperlink.target, "https://medsd.bars.group/browse/" + first["key"])
        self.assertEqual(ws["J7"].value, first["sla"])
        last_row = 6 + len(rows)
        self.assertTrue(ws.cell(last_row, 2).value)
        self.assertIsNone(ws.cell(last_row + 1, 2).value)
        # скрытие пустых строк
        self.assertFalse(ws.row_dimensions[last_row].hidden)
        self.assertTrue(ws.row_dimensions[last_row + 1].hidden)
        self.assertTrue(ws.row_dimensions[999].hidden)
        # формулы итогов сохранились
        self.assertTrue(str(ws["B1005"].value).startswith("=COUNTIFS"))
        self.assertTrue(str(ws["F1017"].value).startswith("=SUM"))
        self.assertFalse(ws.row_dimensions[1003].hidden)
        # независимый пересчёт по формулам листа = показатели дашборда
        metrics = rpt.calculate_metrics(rows)
        t1, t2 = excel_formula_oracle(ws, rows)
        for got, exp in zip(metrics["table1"], t1):
            self.assertEqual(got["closed_on_time"], exp["closed_on_time"])
            self.assertEqual(got["closed"], exp["closed"])
            self.assertAlmostEqual(got["pct"], exp["pct"])
            self.assertEqual(got["achieved"], exp["achieved"])
        for got, exp in zip(metrics["table2"], t2):
            for key in ("incoming", "not_closed_norm", "closed_norm", "penalty"):
                self.assertEqual(got[key], exp[key], f"{got['priority']} {key}")
        self.assertEqual(metrics["totals"]["penalty"], sum(x["penalty"] for x in t2))

    def test_export_empty_rows_does_not_crash(self):
        xlsx = rpt.build_report_xlsx([], date(2026, 10, 1), date(2026, 10, 31), date(2026, 9, 30))
        wb = load_workbook(io.BytesIO(xlsx))
        ws = wb.worksheets[0]
        self.assertTrue(ws.row_dimensions[6].hidden)
        self.assertTrue(ws.row_dimensions[999].hidden)
        self.assertFalse(ws.row_dimensions[1003].hidden)


class TestSnapshotReport(unittest.TestCase):
    """Сверка показателей дашборда с уже сформированным отчётом на 15.12.2026 (99 запросов)."""

    @classmethod
    def setUpClass(cls):
        if not os.path.exists(SNAPSHOT_REPORT):
            raise unittest.SkipTest("нет файла отчёта-эталона")
        cls.rows = rows_from_workbook(SNAPSHOT_REPORT)

    def test_snapshot_has_99_rows(self):
        self.assertEqual(len(self.rows), 99)
        self.assertEqual(self.rows[0]["key"], "GSS-524797")
        self.assertEqual(self.rows[-1]["priority"], "Средний")

    def test_snapshot_metrics_equal_formulas_of_existing_report(self):
        wb = load_workbook(SNAPSHOT_REPORT)
        ws = wb.worksheets[0]
        metrics = rpt.calculate_metrics(self.rows)
        t1, t2 = excel_formula_oracle(ws, self.rows)
        for got, exp in zip(metrics["table1"], t1):
            self.assertEqual(got["closed_on_time"], exp["closed_on_time"])
            self.assertEqual(got["closed"], exp["closed"])
            self.assertEqual(got["achieved"], exp["achieved"])
        for got, exp in zip(metrics["table2"], t2):
            for key in ("incoming", "not_closed_norm", "closed_norm", "penalty"):
                self.assertEqual(got[key], exp[key])
        # в отчёте на 15.12.2026 все SLA соблюдены → штрафов нет (как в логе выгрузки)
        self.assertEqual(metrics["totals"]["penalty"], 0)

    def test_snapshot_roundtrip_through_export(self):
        xlsx = rpt.build_report_xlsx(self.rows, date(2026, 10, 1), date(2026, 12, 15), date(2026, 9, 30))
        back = rows_from_workbook(io.BytesIO(xlsx))
        self.assertEqual(len(back), len(self.rows))
        for a, b in zip(self.rows, back):
            for k in ("service", "key", "summary", "issuetype", "priority", "status", "created", "resolved", "resolution", "sla"):
                self.assertEqual(str(a[k] or ""), str(b[k] or ""), f"{a['key']} {k}")


@unittest.skipUnless(JIRA_LOGIN and JIRA_PASSWORD, "нет JIRA_LOGIN/JIRA_PASSWORD")
class TestLiveJira(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.client = JiraClient(JIRA_URL, JIRA_LOGIN, JIRA_PASSWORD)

    def test_auth_ok(self):
        me = self.client.check_connection()
        self.assertTrue(me["name"])

    def test_bad_password_rejected(self):
        from jira_client import JiraError
        with self.assertRaises(JiraError) as ctx:
            JiraClient(JIRA_URL, JIRA_LOGIN, "definitely-wrong-password").check_connection()
        self.assertEqual(ctx.exception.status, 401)

    def test_period_15_12_2026_returns_99_issues(self):
        from jira_client import fetch_issues
        issues, jql = fetch_issues(self.client, rpt.ORG_KEY, rpt.PROJECT_KEY, "2026-10-01", "2026-12-15")
        self.assertEqual(len(issues), 99)
        self.assertIn("Организации in", jql)
        keys = {i["key"] for i in issues}
        self.assertIn("GSS-524797", keys)
        rows = rpt.build_rows(issues)
        m = rpt.calculate_metrics(rows)
        self.assertEqual(m["totals"]["incoming"], 99)
        self.assertEqual(m["kpi"]["total"], 99)

    def test_live_rows_match_snapshot_fields(self):
        """Сверка выборки «сейчас» с отчётом на 15.12.2026: расхождения — только изменившиеся статусы."""
        from jira_client import fetch_issues
        issues, _ = fetch_issues(self.client, rpt.ORG_KEY, rpt.PROJECT_KEY, "2026-10-01", "2026-12-15")
        live = {r["key"]: r for r in rpt.build_rows(issues)}
        snap = {r["key"]: r for r in rows_from_workbook(SNAPSHOT_REPORT)}
        self.assertEqual(set(live.keys()), set(snap.keys()))
        same_created = sum(1 for k in snap if snap[k]["created"] == live[k]["created"])
        self.assertEqual(same_created, len(snap))
        same_summary = sum(1 for k in snap if snap[k]["summary"] == live[k]["summary"])
        self.assertEqual(same_summary, len(snap))
        # поля, которые в Jira не меняются задним числом
        for k in snap:
            self.assertEqual(snap[k]["priority"], live[k]["priority"], k)
            self.assertEqual(snap[k]["issuetype"], live[k]["issuetype"], k)
            self.assertEqual(snap[k]["created"], live[k]["created"], k)


class TestAPI(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.port = free_port()
        cls.proc = subprocess.Popen(
            [sys.executable, os.path.join(ROOT, "app.py"), "--port", str(cls.port), "--no-browser"],
            cwd=ROOT, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        cls.base = f"http://127.0.0.1:{cls.port}"
        for _ in range(50):
            try:
                with urllib.request.urlopen(cls.base + "/api/health", timeout=1) as r:
                    if r.status == 200:
                        break
            except Exception:  # noqa: BLE001
                time.sleep(0.15)
        else:
            raise RuntimeError("сервер не поднялся")

    @classmethod
    def tearDownClass(cls):
        cls.proc.terminate()
        try:
            cls.proc.wait(timeout=5)
        except Exception:  # noqa: BLE001
            cls.proc.kill()

    def test_health(self):
        status, _h, body = http_json(self.base + "/api/health")
        self.assertEqual(status, 200)
        self.assertTrue(json.loads(body)["ok"])

    def test_index_served(self):
        with urllib.request.urlopen(self.base + "/", timeout=10) as r:
            html = r.read().decode("utf-8")
        self.assertEqual(r.status, 200)
        self.assertIn("Оценка качества оказания услуг", html)
        self.assertIn("/api/report", html)
        self.assertIn("/api/export", html)

    def test_validation_errors(self):
        status, _h, body = http_json(self.base + "/api/report", {"login": "", "password": "", "start": "2026-09-30", "end": "2026-12-18"})
        self.assertEqual(status, 400)
        self.assertIn("логин", json.loads(body)["error"].lower())
        status, _h, body = http_json(self.base + "/api/report", {"login": "x", "password": "y", "start": "30/09/2026", "end": "2026-12-18"})
        self.assertEqual(status, 400)
        status, _h, body = http_json(self.base + "/api/report", {"login": "x", "password": "y", "start": "2026-12-18", "end": "2026-09-30"})
        self.assertEqual(status, 400)
        self.assertIn("окончания", json.loads(body)["error"].lower())
        status, _h, body = http_json(self.base + "/api/export", {"rows": "oops", "start": "2026-09-30", "end": "2026-12-18"})
        self.assertEqual(status, 400)

    def test_wrong_credentials(self):
        status, _h, body = http_json(self.base + "/api/report", {"login": "nobody", "password": "wrong", "start": "2026-09-30", "end": "2026-12-18"})
        self.assertEqual(status, 401)
        self.assertIn("парол", json.loads(body)["error"].lower())

    @unittest.skipUnless(JIRA_LOGIN and JIRA_PASSWORD, "нет JIRA_LOGIN/JIRA_PASSWORD")
    def test_report_and_export_roundtrip(self):
        payload = {"login": JIRA_LOGIN, "password": JIRA_PASSWORD, "start": "30.09.2026", "end": "15.12.2026"}
        status, _h, body = http_json(self.base + "/api/report", payload)
        self.assertEqual(status, 200, body[:300])
        data = json.loads(body)
        self.assertEqual(len(data["rows"]), 99)
        self.assertEqual(data["totals"]["incoming"], 99)
        self.assertEqual(data["meta"]["filename"], "Калининградская область отчет по этапу.xlsx")
        self.assertEqual(data["meta"]["jql_from"], "01.10.2026")
        self.assertEqual(len(data["table1"]), 4)
        self.assertEqual(len(data["table2"]), 4)
        self.assertEqual(data["charts"]["by_status"][0]["name"], "Закрыт")

        status, headers, xlsx = http_json(self.base + "/api/export", {"rows": data["rows"], "start": "30.09.2026", "end": "15.12.2026"})
        self.assertEqual(status, 200)
        self.assertIn("spreadsheetml", headers.get("Content-Type", ""))
        self.assertIn("attachment", headers.get("Content-Disposition", ""))
        self.assertTrue(xlsx[:2] == b"PK")
        wb = load_workbook(io.BytesIO(xlsx))
        ws = wb.worksheets[0]
        self.assertEqual(ws["A3"].value, "Калининградская область")
        self.assertEqual(ws.cell(7, 2).value, data["rows"][0]["key"])
        self.assertEqual(ws.cell(6 + len(data["rows"]), 2).value, data["rows"][-1]["key"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
