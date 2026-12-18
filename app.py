# -*- coding: utf-8 -*-
"""Локальный веб-сервер дашборда «Оценка качества оказания услуг» (Калининградская область / GSS).

Запуск:  python app.py [--port 8787] [--no-browser]

API:
  POST /api/report  {login, password, start, end}   → JSON с таблицами, KPI и графиками
  POST /api/export  {rows, start, end}              → xlsx «Калининградская область ... отчет по этапу.xlsx»
  GET  /api/health
"""
from __future__ import annotations

import argparse
import json
import mimetypes
import os
import sys
import threading
import time
import traceback
import webbrowser
from datetime import timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import report as rpt  # noqa: E402
from jira_client import DEFAULT_JIRA_URL, MEDMIS_BASE_URL, JiraClient, JiraError, fetch_issues, fetch_meddev_statuses  # noqa: E402

STATIC_DIR = os.path.join(BASE_DIR, "static")
DEFAULT_PORT = int(os.environ.get("SAMGMU_PORT", "8787"))
MAX_BODY = 20 * 1024 * 1024  # 20 МБ: реестр запросов в JSON

# Регионы: заголовок/имя организации + значение поля «Ссылка на эпик» для JQL.
REGIONS = {
    "Калининградская область": {"org": "Калининградская область", "epic": "STP-15169"},
    "Чеченская республика": {"org": "Чеченская республика", "epic": "STP-15135"},
}
DEFAULT_REGION = "Калининградская область"


def region_config(region: str | None) -> dict:
    return REGIONS.get(region or "", REGIONS.get(DEFAULT_REGION, {"org": DEFAULT_REGION, "epic": "STP-15169"}))


def _json_bytes(obj) -> bytes:
    return json.dumps(obj, ensure_ascii=False).encode("utf-8")


class DashboardHandler(BaseHTTPRequestHandler):
    server_version = "SamgmuDashboard/1.0"

    # ---------------------------------------------------------------- helpers
    def _send(self, status: int, body: bytes, content_type: str, extra_headers: dict | None = None):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        for k, v in (extra_headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def _send_json(self, status: int, obj):
        self._send(status, _json_bytes(obj), "application/json; charset=utf-8")

    def _error(self, status: int, message: str):
        self._send_json(status, {"error": message})

    def _read_json(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0:
            raise ValueError("Пустой запрос")
        if length > MAX_BODY:
            raise ValueError("Слишком большой объём данных")
        raw = self.rfile.read(length)
        try:
            return json.loads(raw.decode("utf-8"))
        except Exception as exc:  # noqa: BLE001
            raise ValueError("Некорректный JSON в запросе") from exc

    def log_message(self, fmt, *args):  # тише в консоли: только метод/путь/код
        sys.stdout.write("  %s %s\n" % (self.command, self.path.split("?")[0]))
        sys.stdout.flush()

    # ---------------------------------------------------------------- routes
    def do_GET(self):
        path = self.path.split("?")[0]
        if path in ("/", "/index.html"):
            self._serve_static("index.html")
        elif path.startswith("/static/"):
            self._serve_static(path[len("/static/"):])
        elif path == "/api/health":
            self._send_json(200, {"ok": True, "app": "samgmu-dashboard", "jira": DEFAULT_JIRA_URL})
        else:
            self._error(404, "Не найдено")

    def do_HEAD(self):
        self.do_GET()

    def do_POST(self):
        path = self.path.split("?")[0]
        try:
            if path == "/api/report":
                self._handle_report()
            elif path == "/api/export":
                self._handle_export()
            elif path == "/api/export-meddev":
                self._handle_export_meddev()
            else:
                self._error(404, "Не найдено")
        except BrokenPipeError:
            pass
        except Exception as exc:  # noqa: BLE001
            traceback.print_exc()
            try:
                self._error(500, f"Внутренняя ошибка сервера: {exc}")
            except Exception:  # noqa: BLE001
                pass

    # ---------------------------------------------------------------- static
    def _serve_static(self, rel_path: str):
        rel_path = rel_path.replace("\\", "/").lstrip("/")
        if ".." in rel_path or rel_path.startswith("/"):
            self._error(400, "Некорректный путь")
            return
        full = os.path.abspath(os.path.join(STATIC_DIR, rel_path))
        if not full.startswith(os.path.abspath(STATIC_DIR) + os.sep) or not os.path.isfile(full):
            self._error(404, "Файл не найден")
            return
        ctype = mimetypes.guess_type(full)[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript", "application/json"):
            ctype += "; charset=utf-8"
        with open(full, "rb") as fh:
            data = fh.read()
        self._send(200, data, ctype)

    # ---------------------------------------------------------------- API
    def _handle_report(self):
        try:
            payload = self._read_json()
        except ValueError as exc:
            self._error(400, str(exc))
            return

        login = (payload.get("login") or "").strip()
        password = payload.get("password") or ""
        if not login or not password:
            self._error(400, "Введите логин и пароль Jira — без них запрос к Jira невозможен.")
            return

        try:
            start = rpt.parse_date_param(payload.get("start"))
            end = rpt.parse_date_param(payload.get("end"))
        except ValueError as exc:
            self._error(400, str(exc))
            return
        if end < start:
            self._error(400, "Дата окончания не может быть раньше даты начала.")
            return

        # Как в оригинальном exe: запросы включаются со следующего дня после даты начала.
        jql_start = start + timedelta(days=1)
        jql_end = end
        regions = payload.get("regions")
        if isinstance(regions, str):
            regions = [regions]
        if not isinstance(regions, list) or not regions:
            regions = [DEFAULT_REGION]

        client = JiraClient(DEFAULT_JIRA_URL, login, password)
        try:
            me = client.check_connection()
        except JiraError as exc:
            self._error(exc.status or 502, exc.message)
            return

        all_issues = []
        jql_used_parts = []
        seen_keys = set()
        for region in regions:
            cfg = region_config(region)
            org = cfg["org"]
            project = rpt.PROJECT_KEY
            epic_value = cfg["epic"]
            issues, jql_used, field_names = fetch_issues(
                client, org, project, jql_start.strftime("%Y-%m-%d"), jql_end.strftime("%Y-%m-%d"),
                epic_value=epic_value
            )
            for issue in issues:
                key = (issue.get("key") or "").upper()
                if key and key not in seen_keys:
                    seen_keys.add(key)
                    issue["_region"] = region
                    all_issues.append(issue)
            jql_used_parts.append(jql_used)

        issues = all_issues
        jql_used = " | ".join(jql_used_parts)
        org_label = " / ".join(region_config(r)["org"] for r in regions) if len(regions) > 1 else region_config(regions[0])["org"]

        id_to_name = {v: k.lower() for k, v in (field_names or {}).items()}
        rows = rpt.build_rows(issues)

        # Статусы задач meddev (MEDDEV-* / SW-* / GSS-*) — живьём из jira-medmis.bars.group.
        # Если medmis недоступен или креды не подходят — остаётся статус, разобранный из значения поля.
        try:
            prod_statuses = fetch_meddev_statuses(MEDMIS_BASE_URL, login, password,
                                                 [r.get("prod_key") or "" for r in rows],
                                                 log=lambda msg: print("[meddev-status]", msg, flush=True))
        except Exception:  # noqa: BLE001 — ни в коем случае не ломаем отчёт
            prod_statuses = {}
        if prod_statuses:
            for row in rows:
                key = (row.get("prod_key") or "").strip().upper()
                info = prod_statuses.get(key)
                if info:
                    if info.get("status"):
                        row["prod_status"] = info["status"]
                    if info.get("art"):
                        row["prod_art"] = info["art"]

        data = rpt.build_payload(rows, start, end, start, jql_used, user=me.get("displayName") or login,
                                 org_name=org_label)
        data["meta"]["jql_from"] = jql_start.strftime("%d.%m.%Y")
        data["meta"]["jql_to"] = jql_end.strftime("%d.%m.%Y")
        data["meta"]["issues_found"] = len(issues)
        self._send_json(200, data)

    def _handle_export(self):
        try:
            payload = self._read_json()
        except ValueError as exc:
            self._error(400, str(exc))
            return
        rows = payload.get("rows")
        if not isinstance(rows, list):
            self._error(400, "Не передан реестр запросов для выгрузки.")
            return
        try:
            start = rpt.parse_date_param(payload.get("start"))
            end = rpt.parse_date_param(payload.get("end"))
        except ValueError as exc:
            self._error(400, str(exc))
            return
        if end < start:
            self._error(400, "Дата окончания не может быть раньше даты начала.")
            return
        region = payload.get("region") or DEFAULT_REGION
        regions = payload.get("regions")
        if isinstance(regions, str):
            regions = [regions]
        if not isinstance(regions, list) or not regions:
            regions = [region]
        org_name = " / ".join(region_config(r)["org"] for r in regions) if len(regions) > 1 else region_config(regions[0])["org"]
        clean_rows = []
        for row in rows:
            if not isinstance(row, dict):
                continue
            clean_rows.append({
                "service": str(row.get("service") or ""),
                "key": str(row.get("key") or ""),
                "summary": str(row.get("summary") or ""),
                "issuetype": str(row.get("issuetype") or ""),
                "priority": str(row.get("priority") or ""),
                "status": str(row.get("status") or ""),
                "created": str(row.get("created") or ""),
                "resolved": str(row.get("resolved") or ""),
                "resolution": str(row.get("resolution") or ""),
                "sla": str(row.get("sla") or ""),
            })
        try:
            xlsx = rpt.build_report_xlsx(clean_rows, start, end, start, org_name=org_name)
        except Exception as exc:  # noqa: BLE001
            traceback.print_exc()
            self._error(500, f"Не удалось сформировать xlsx: {exc}")
            return
        filename = rpt.export_filename(org_name=org_name)
        from urllib.parse import quote
        disposition = f"attachment; filename=\"report.xlsx\"; filename*=UTF-8''{quote(filename)}"
        self._send(200, xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                   {"Content-Disposition": disposition})

    def _handle_export_meddev(self):
        """Выгрузка «MEDDEV»: только строки с непустой Задачей производства.

        POST /api/export-meddev {rows: [...], region: "..."} — регион берётся из выбранного при авторизации
        (влияет на «Номер сделки»: Калининградская область → 73-26, Чеченская республика → 204-26).
        """
        try:
            payload = self._read_json()
        except ValueError as exc:
            self._error(400, str(exc))
            return
        rows = payload.get("rows")
        if not isinstance(rows, list):
            self._error(400, "Не передан реестр запросов для выгрузки MEDDEV.")
            return
        region = payload.get("region") or DEFAULT_REGION
        regions = payload.get("regions")
        if isinstance(regions, str):
            regions = [regions]
        if not isinstance(regions, list) or not regions:
            regions = [region]
        org_name = " / ".join(region_config(r)["org"] for r in regions) if len(regions) > 1 else region_config(regions[0])["org"]
        clean_rows = []
        for row in rows:
            if not isinstance(row, dict):
                continue
            prod_key = str(row.get("prod_key") or row.get("prod") or "").strip()
            if not prod_key:
                continue  # только MEDDEV-задачи
            clean_rows.append({
                "key": str(row.get("key") or ""),
                "summary": str(row.get("summary") or ""),
                "prod_key": prod_key,
                "prod_status": str(row.get("prod_status") or row.get("prod_state") or ""),
                "prod_art": str(row.get("prod_art") or row.get("art") or ""),
            })
        if not clean_rows:
            self._error(400, "Нет задач с непустой Задачей производства (MEDDEV) — выгружать нечего.")
            return
        try:
            xlsx = rpt.build_meddev_xlsx(clean_rows, region, org_name=org_name)
        except Exception as exc:  # noqa: BLE001
            traceback.print_exc()
            self._error(500, f"Не удалось сформировать MEDDEV xlsx: {exc}")
            return
        fname = f"Выгрузка MEDDEV {org_name}.xlsx"
        from urllib.parse import quote
        disposition = f'attachment; filename="meddev.xlsx"; filename*=UTF-8\'\'{quote(fname)}'
        self._send(200, xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                   {"Content-Disposition": disposition})


def main():
    parser = argparse.ArgumentParser(description="Дашборд «Оценка качества оказания услуг» (Калининградская область / GSS)")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT)
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--host", default="127.0.0.1")
    args = parser.parse_args()

    httpd = ThreadingHTTPServer((args.host, args.port), DashboardHandler)
    url = f"http://{args.host}:{args.port}/"
    print("=" * 64)
    print("  Дашборд «Оценка качества оказания услуг» · Калининградская область / GSS")
    print(f"  Откройте в браузере: {url}")
    print("  Остановка: Ctrl+C")
    print("=" * 64)
    if not args.no_browser:
        threading.Thread(target=lambda: (time.sleep(0.7), webbrowser.open(url)), daemon=True).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nОстановлено.")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
