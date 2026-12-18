# -*- coding: utf-8 -*-
"""Минимальный REST-клиент Jira Server (medsd.bars.group) без внешних зависимостей.

Повторяет логику исходной выгрузки «Выгрузка_САМГМУ.exe»:
  * Basic-авторизация (логин + пароль вводятся вручную в дашборде);
  * поиск запросов через /rest/api/2/search с постраничной загрузкой;
  * expand=renderedFields для получения читаемых значений справочных полей;
  * JQL с несколькими запасными вариантами и общим запросом + фильтр по организации.
"""
from __future__ import annotations

import base64
import json
import re
import socket
import urllib.error
import urllib.parse
import urllib.request
from html import unescape

DEFAULT_JIRA_URL = "https://medsd.bars.group"
MEDMIS_BASE_URL = "https://jira-medmis.bars.group"  # задачи MEDDEV-*/SW-* живут здесь (ссылки «Связь с meddev»)

# Поля, которые запрашивает оригинальная выгрузка (см. FIELDS_TO_FETCH_GSS в app.pyc).
FIELDS_TO_FETCH = [
    "key",
    "summary",
    "issuetype",
    "priority",
    "created",
    "status",
    "resolutiondate",
    "customfield_10120",
    "assignee",
    "customfield_10707",
    "labels",
    "customfield_10601",
    "resolution",
    "customfield_10804",
    "customfield_11538",
    "customfield_10406",  # «Задача производства» (id поля: customfield_10406-val), значение + статус
    "issuelinks",
]

ISSUETYPE_EXCLUDE = 'issuetype not in ("Запрос на изменение", "Запрос на доработку")'

# Поле «Ссылка на эпик» и значение из требования пользователя:
#   "Ссылка на эпик" = STP-15169 AND created >= "2026-10-01" AND created <= "2026-12-18" AND project = "GSS"
EPIC_FIELD_NAME = "Ссылка на эпик"
EPIC_FIELD_VALUE = "STP-15169"


class JiraError(Exception):
    """Ошибка обращения к Jira с человекочитаемым текстом для интерфейса."""

    def __init__(self, message: str, status: int | None = None):
        super().__init__(message)
        self.message = message
        self.status = status


def _strip_html(value: str) -> str:
    if not value:
        return ""
    text = re.sub(r"(?i)<br\s*/?>", " ", value)
    text = re.sub(r"<[^>]+>", " ", text)
    text = unescape(text)
    return re.sub(r"\s+", " ", text).strip()


ART_FIELD_ID = "customfield_10202"  # «Команда ART» задачи meddev (в Jira: customfield_10202-val)


class JiraClient:
    def __init__(self, base_url: str, login: str, password: str, timeout: int = 60):
        self.base_url = (base_url or DEFAULT_JIRA_URL).rstrip("/")
        self.login = login
        self.password = password
        self.timeout = timeout

    # ------------------------------------------------------------------ HTTP
    def _auth_header(self) -> str:
        token = base64.b64encode(f"{self.login}:{self.password}".encode("utf-8")).decode("ascii")
        return "Basic " + token

    def _request(self, method: str, path: str, params: dict | None = None, body: dict | None = None):
        url = self.base_url + path
        if params:
            url += "?" + urllib.parse.urlencode(params)
        data = None
        headers = {
            "Authorization": self._auth_header(),
            "Accept": "application/json",
            "X-Atlassian-Token": "no-check",
        }
        if body is not None:
            data = json.dumps(body).encode("utf-8")
            headers["Content-Type"] = "application/json; charset=utf-8"
        req = urllib.request.Request(url, data=data, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                raw = resp.read()
                if not raw:
                    return {}
                return json.loads(raw.decode("utf-8", errors="replace"))
        except urllib.error.HTTPError as exc:
            detail = ""
            try:
                payload = json.loads(exc.read().decode("utf-8", errors="replace"))
                msgs = payload.get("errorMessages") or []
                if isinstance(payload.get("errors"), dict):
                    msgs = list(msgs) + list(payload["errors"].values())
                detail = "; ".join(str(m) for m in msgs if m)
            except Exception:  # noqa: BLE001 - тело ошибки не обязательно JSON
                detail = ""
            if exc.code == 401:
                raise JiraError("Неверный логин или пароль Jira (401).", 401) from exc
            if exc.code == 403:
                raise JiraError("Нет доступа к Jira (403): " + (detail or "проверьте права пользователя."), 403) from exc
            raise JiraError(f"Jira вернула ошибку {exc.code}: {detail or exc.reason}", exc.code) from exc
        except urllib.error.URLError as exc:
            reason = getattr(exc, "reason", exc)
            if isinstance(reason, socket.timeout) or "timed out" in str(reason).lower():
                raise JiraError("Превышено время ожидания ответа Jira — проверьте VPN/сеть.") from exc
            raise JiraError(f"Нет связи с Jira ({self.base_url}): {reason}. Проверьте VPN и доступ к серверу.") from exc
        except TimeoutError as exc:
            raise JiraError("Превышено время ожидания ответа Jira — проверьте VPN/сеть.") from exc

    # ------------------------------------------------------------------ API
    def myself(self) -> dict:
        return self._request("GET", "/rest/api/2/myself")

    def check_connection(self) -> dict:
        me = self.myself()
        return {"name": me.get("name"), "displayName": me.get("displayName")}

    def field_name_to_id(self) -> dict:
        """Карта «имя поля» → «customfield_XXXXX» из /rest/api/2/field (с кэшем на клиент)."""
        if not hasattr(self, "_field_name_map"):
            self._field_name_map = {}
            try:
                fields = self._request("GET", "/rest/api/2/field") or []
                for f in fields:
                    name = f.get("name") or ""
                    fid = f.get("id") or ""
                    if name and fid:
                        self._field_name_map.setdefault(name.strip(), fid)
            except Exception:
                self._field_name_map = {}
        return self._field_name_map

    def search_issues(self, jql: str, fields: list[str] | None = None, page_size: int = 100,
                      max_total: int = 5000) -> list[dict]:
        fields = fields or FIELDS_TO_FETCH
        issues: list[dict] = []
        start_at = 0
        total = None
        while True:
            payload = self._request(
                "POST",
                "/rest/api/2/search",
                body={
                    "jql": jql,
                    "startAt": start_at,
                    "maxResults": page_size,
                    "fields": fields,
                    "expand": ["renderedFields"],
                },
            )
            batch = payload.get("issues") or []
            total = payload.get("total", total or 0)
            issues.extend(batch)
            start_at += len(batch)
            if not batch or start_at >= int(total or 0) or start_at >= max_total:
                break
        return issues


# ---------------------------------------------------------------- нормализация
def extract_service_name(fields: dict, rendered_fields: dict) -> str:
    """Аналог extract_customfield_10804: справочник «Функция, Сервис»."""
    raw = fields.get("customfield_10804")
    result = None
    if isinstance(raw, list):
        names = []
        for item in raw:
            if isinstance(item, dict):
                names.append(str(item.get("value") or item.get("name") or item.get("displayName") or item))
            elif item is not None:
                names.append(str(item))
        result = ", ".join(names) if names else None
    elif isinstance(raw, dict):
        result = str(raw.get("value") or raw.get("name") or raw.get("displayName") or raw)
    elif raw is not None:
        result = str(raw)

    if result and result.isdigit():
        rendered = rendered_fields.get("customfield_10804") or ""
        text = _strip_html(rendered)
        if text and text != result:
            result = text
    elif not result:
        rendered = rendered_fields.get("customfield_10804") or ""
        text = _strip_html(rendered)
        if text:
            result = text

    return result or "не указано"


def _matches_org(issue: dict, organization_key: str) -> bool:
    """Аналог _matches_org: проверка принадлежности запроса организации."""
    key = organization_key.lower()
    rendered = (issue.get("renderedFields") or {}).get("customfield_10804") or ""
    if rendered and key in rendered.lower():
        return True
    fields = issue.get("fields") or {}
    raw = fields.get("customfield_10804")
    if raw:
        try:
            text = json.dumps(raw, ensure_ascii=False) if not isinstance(raw, str) else raw
        except Exception:  # noqa: BLE001
            text = str(raw)
        if key in text.lower():
            return True
    summary = fields.get("summary") or ""
    return bool(summary and key in summary.lower())


def fetch_issues(client: JiraClient, organization_key: str, project_key: str,
                 start_date_jql: str, end_date_jql: str, epic_value: str | None = None,
                 log=None) -> list[dict]:
    """Загрузка запросов по JQL с запасными вариантами (как в оригинальном exe).

    Основной запрос — фильтр по кастомному полю «Ссылка на эпик» (значение зависит от региона:
    STP-15169 — Калининградская область, STP-15135 — Чеченская республика);
    затем запасные варианты по организации/проекту (как в исходной выгрузке)."""
    log = log or (lambda *_a, **_k: None)
    epic = epic_value or EPIC_FIELD_VALUE
    base_tail = f'AND created >= "{start_date_jql}" AND created <= "{end_date_jql}" AND project = "{project_key}"'
    jql_variants = [
        f'"{EPIC_FIELD_NAME}" = {epic} {base_tail}',
        f'"{EPIC_FIELD_NAME}" = "{epic}" {base_tail}',
        f'"{EPIC_FIELD_NAME}" ~ "{epic}" {base_tail}',
        f'Организации in ("{organization_key}") {base_tail} AND {ISSUETYPE_EXCLUDE}',
        f'Организации in ({organization_key}) {base_tail} AND {ISSUETYPE_EXCLUDE}',
        f'Организации in ("{organization_key}") {base_tail}',
    ]
    issues: list[dict] = []
    jql_used = ""
    for jql_text in jql_variants:
        try:
            log("JQL: " + jql_text)
            issues = client.search_issues(jql_text)
            if issues:
                jql_used = jql_text
                break
        except JiraError as exc:
            log(f"JQL не прошёл ({exc.message}) — пробую следующий вариант")
    if not issues:
        broad_jql = f'project = "{project_key}" AND created >= "{start_date_jql}" AND created <= "{end_date_jql}" AND {ISSUETYPE_EXCLUDE}'
        log("Точный JQL не дал результата — общий запрос по проекту и фильтр по организации в Python")
        try:
            all_issues = client.search_issues(broad_jql)
            issues = [i for i in all_issues if _matches_org(i, organization_key)]
            jql_used = broad_jql
            log(f"Общий запрос вернул {len(all_issues)}, после фильтра по организации осталось {len(issues)}")
        except JiraError as exc:
            raise JiraError(f"Не удалось получить запросы из Jira: {exc.message}", exc.status) from exc
    return issues, jql_used, client.field_name_to_id()


def fetch_meddev_statuses(base_url: str, login: str, password: str, keys: list[str],
                          log=None) -> dict[str, dict]:
    """Статусы и «Команда ART» задач meddev (MEDDEV-* / SW-* / GSS-*) через REST API (jira-medmis.bars.group).

    Один поисковый запрос ``key in (...)`` вместо N запросов ``/rest/api/2/issue/<key>``:
    возвращает {KEY: {"status": status_name, "art": customfield_10202}}. Если доступа к medmis нет —
    возвращается {} и вызывающий код оставляет значения, разобранные из поля.
    """
    log = log or (lambda *_a, **_k: None)
    uniq = list(dict.fromkeys((k or "").strip().upper() for k in keys if isinstance(k, str) and (k or "").strip()))
    uniq = [k for k in uniq if re.match(r"^[A-Za-z][\w.\-]*-\d+$", k)]
    if not uniq:
        return {}
    client = JiraClient(base_url, login, password, timeout=25)
    jql = "key in (" + ", ".join(f'"{k}"' for k in uniq) + ")"
    fields_full = ["key", "status", "customfield_10202"]
    payload = None
    try:
        payload = client._request("POST", "/rest/api/2/search",
                                 body={"jql": jql, "startAt": 0, "maxResults": len(uniq),
                                       "fields": fields_full, "expand": []})
    except Exception as exc:  # noqa: BLE001 — нет поля/прав/сети: пробуем хотя бы статус без ART
        msg = getattr(exc, "message", str(exc))
        log(f"meddev-статусы c ART не прошли ({msg.strip()[:160]}) — пробую только статус")
        try:
            payload = client._request("POST", "/rest/api/2/search",
                                     body={"jql": jql, "startAt": 0, "maxResults": len(uniq),
                                           "fields": ["key", "status"], "expand": []})
        except Exception:
            payload = None
    if not payload:
        log("Статусы задач meddev не получены — оставляю значения из поля.")
        return {}
    out: dict[str, dict] = {}
    for issue in (payload.get("issues") or []):
        key = (issue.get("key") or "").strip().upper()
        fields = issue.get("fields") or {}
        status = fields.get("status") or {}
        name = (status.get("name") or "").strip()
        art_raw = fields.get(ART_FIELD_ID)
        art = ""
        if isinstance(art_raw, dict):
            art = str(art_raw.get("value") or art_raw.get("name") or art_raw.get("displayName") or "")
        elif isinstance(art_raw, str):
            art = art_raw.strip()
        elif art_raw is not None:
            art = str(art_raw).strip()
        if key:
            out[key] = {"status": name, "art": art}
    return out
