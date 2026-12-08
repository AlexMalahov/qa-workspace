# -*- coding: utf-8 -*-
"""RAZRABOTKA-6131 — запись тест-кейсов в Google Sheets через сервисный аккаунт.

Сеть — только здесь (urllib + OpenSSL), JWT подписывает make_jwt.ps1.

    python write_sheet.py --jwt .jwt --token-check
    python write_sheet.py --jwt .jwt --dry-run
    python write_sheet.py --jwt .jwt
"""
import argparse
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request

SPREADSHEET_ID = "1XONXX-iaCFxAHVNJ_OFTSvmy__uGSjYrnzj4OIWRWu8"
SHEET_GID = 455778862
TASK_LINK = "https://tracker.yandex.ru/RAZRABOTKA-6131"
TOKEN_URI = "https://oauth2.googleapis.com/token"
SHEETS = "https://sheets.googleapis.com/v4/spreadsheets"


def http(method, url, token=None, data=None, form=None, timeout=60):
    headers = {"Accept": "application/json"}
    if token:
        headers["Authorization"] = "Bearer " + token
    body = None
    if form is not None:
        body = urllib.parse.urlencode(form).encode()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
    elif data is not None:
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"
    req = urllib.request.Request(url, data=body, method=method, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            raw = r.read().decode("utf-8")
            return r.status, (json.loads(raw) if raw.strip() else {})
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", "replace")
        try:
            parsed = json.loads(raw)
        except Exception:
            parsed = {"raw": raw[:1500]}
        return e.code, parsed


def exchange_jwt(jwt):
    status, payload = http("POST", TOKEN_URI, form={
        "grant_type": "urn:ietf:params:oauth:grant-type:jwt-bearer",
        "assertion": jwt,
    })
    if status != 200 or "access_token" not in payload:
        raise RuntimeError(f"Google отказал в токене: HTTP {status}, {json.dumps(payload, ensure_ascii=False)[:600]}")
    return payload["access_token"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--jwt", default=os.path.join(os.path.dirname(os.path.abspath(__file__)), ".jwt"))
    ap.add_argument("--cases", default=os.path.join(os.path.dirname(os.path.abspath(__file__)), "cases.json"))
    ap.add_argument("--spreadsheet", default=SPREADSHEET_ID)
    ap.add_argument("--gid", type=int, default=SHEET_GID)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--token-check", action="store_true")
    args = ap.parse_args()

    if not os.path.exists(args.jwt):
        raise SystemExit(f"Нет файла с JWT: {args.jwt} (сначала запустите make_jwt.ps1)")
    jwt = open(args.jwt, encoding="utf-8").read().strip()

    token = exchange_jwt(jwt)
    print(f"Токен получен (длина {len(token)})")
    if args.token_check:
        print("Проверка авторизации пройдена: JWT принят Google.")
        return 0

    cases = json.load(open(args.cases, encoding="utf-8"))
    print(f"Кейсов к заливке: {len(cases)}")

    status, meta = http("GET", f"{SHEETS}/{args.spreadsheet}?fields=properties.title,sheets.properties(sheetId,title,index)", token)
    if status != 200:
        raise SystemExit(f"Не удалось прочитать таблицу: HTTP {status}, {json.dumps(meta, ensure_ascii=False)[:800]}")

    sheet = next((s for s in meta.get("sheets", []) if s["properties"]["sheetId"] == args.gid), None)
    if not sheet:
        available = "; ".join(f"{s['properties']['title']} (gid={s['properties']['sheetId']})" for s in meta.get("sheets", []))
        raise SystemExit(f"Лист с gid {args.gid} не найден. Доступные: {available}")

    title = sheet["properties"]["title"]
    quoted = "'" + title.replace("'", "''") + "'"
    print(f"Таблица: '{meta['properties']['title']}' | лист: '{title}' (gid={args.gid})")

    rng = urllib.parse.quote(f"{quoted}!A1:A400")
    status, values = http("GET", f"{SHEETS}/{args.spreadsheet}/values/{rng}", token)
    if status != 200:
        raise SystemExit(f"Не удалось прочитать столбец A: HTTP {status}, {json.dumps(values, ensure_ascii=False)[:600]}")

    # в столбце A шапка "ID" и далее числовые ID; берём только числовые строки
    rows, ids = [], []
    for i, v in enumerate(values.get("values", [])):
        if not v:
            continue
        val = str(v[0]).strip()
        if re.fullmatch(r"\d+", val):
            rows.append(i + 1)
            ids.append(val)
    if not rows:
        raise SystemExit("В столбце A не найдено ни одного числового ID")
    print(f"Строк с ID: {len(rows)}; первая строка {rows[0]} (ID {ids[0]}), "
          f"последняя {rows[-1]} (ID {ids[-1]})")
    if len(rows) < len(cases):
        print(f"ВНИМАНИЕ: ID меньше, чем кейсов — будет заполнено {len(rows)} из {len(cases)}")

    n = min(len(rows), len(cases))
    data = []
    for j in range(n):
        c, row = cases[j], rows[j]
        data.append({
            "range": f"{quoted}!C{row}:L{row}",
            "values": [[
                c.get("prereq", ""), c.get("steps", ""), c.get("exp", ""), c.get("fact", ""),
                c.get("status", ""), c.get("prio", ""), TASK_LINK, "", "", c.get("note", ""),
            ]],
        })

    if args.dry_run:
        print("\n(DryRun) строки: " + ", ".join(str(r) for r in rows[:n]))
        print(f"(DryRun) первая запись: {data[0]['range']}")
        print("(DryRun) запись не выполнялась")
        return 0

    status, res = http("POST", f"{SHEETS}/{args.spreadsheet}/values:batchUpdate", token,
                       data={"valueInputOption": "RAW", "data": data})
    if status != 200:
        raise SystemExit(f"Ошибка записи: HTTP {status}, {json.dumps(res, ensure_ascii=False)[:1000]}")

    print(f"\nЗаполнено строк: {res.get('totalUpdatedRows')}, ячеек: {res.get('totalUpdatedCells')}")
    print(f"Кейсов записано: {n}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except RuntimeError as e:
        print(f"ОШИБКА: {e}", file=sys.stderr)
        sys.exit(1)
