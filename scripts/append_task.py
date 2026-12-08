# -*- coding: utf-8 -*-
"""Добавляет блок «задача + проверки» в таблицу отчётности по тест-кейсам.

Таблица: https://docs.google.com/spreadsheets/d/1AHpc22vL0n6SfLt-1a8mfy6GOmy7zGPrT402a9GhBS8
Структура листа (11 столбцов):
    A ID (только у задачи) | B Наименование задачи | C Название проверки |
    D Предусловия | E Шаги | F Ожидаемый результат | G Фактический результат |
    H Статус проверки | I Приоритет | J Ссылка на задачу | K Доп инфо

Использование:
    python append_task.py --task RAZRABOTKA-6131 --title "[BE] Метод ..." --cases cases.json
    python append_task.py ... --dry-run    # показать план без записи
    python append_task.py --selftest       # проверка на временном листе
"""
import argparse
import json
import os
import sys
import time
import urllib.parse
from collections import Counter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import write_sheet as ws  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_SPREADSHEET = "1AHpc22vL0n6SfLt-1a8mfy6GOmy7zGPrT402a9GhBS8"
DEFAULT_GID = 0
HEADER = [
    "ID", "Наименование задачи", "Название проверки", "Предусловия",
    "Шаги Воспроизведения", "Ожидаемы результат", "Фактический результат",
    "Статус проверки", "Приоритет", "Ссылка на задачу", "Доп инфо",
]
COLS = len(HEADER)
COL_WIDTHS = [80, 260, 280, 200, 420, 260, 260, 130, 100, 240, 300]
MAX_ROW = 5000


def sheet_by_gid(token, sid, gid):
    st, meta = ws.http(
        "GET",
        f"{ws.SHEETS}/{sid}?fields=properties.title,sheets.properties(sheetId,title,gridProperties)",
        token)
    if st != 200:
        raise RuntimeError(f"Нет доступа к таблице: HTTP {st} {meta}")
    for s in meta["sheets"]:
        if s["properties"]["sheetId"] == gid:
            return meta["properties"]["title"], s["properties"]
    available = "; ".join(f"{s['properties']['title']} (gid={s['properties']['sheetId']})"
                          for s in meta["sheets"])
    raise RuntimeError(f"Лист gid={gid} не найден. Доступные: {available}")


def read_range(token, sid, title, rng):
    q = urllib.parse.quote("'" + title.replace("'", "''") + "'!" + rng)
    st, data = ws.http("GET", f"{ws.SHEETS}/{sid}/values/{q}?valueRenderOption=UNFORMATTED_VALUE", token)
    if st != 200:
        raise RuntimeError(f"Не удалось прочитать {rng}: HTTP {st} {data}")
    return data.get("values", [])


def build_rows(header_needed, task_id, task, cases):
    """Строки блока: шапка (если нужна), карточка задачи, проверки."""
    rows = []
    if header_needed:
        rows.append(list(HEADER))
    counts = Counter(c.get("status", "") for c in cases)
    non_pass = [f"{k}={v}" for k, v in counts.items() if k != "Пройдено"]
    summary = f"{len(cases)} проверок: {counts.get('Пройдено', 0)} пройдено"
    if non_pass:
        summary += ", " + ", ".join(non_pass)
    if task.get("note"):
        summary += ". " + task["note"]
    rows.append([
        task_id, task["title"], "", "", "", "", "",
        task.get("status", "Тестируется"), task.get("prio", "Критичный"),
        task["link"], summary,
    ])
    for c in cases:
        rows.append([
            "", "", c["title"], c["prereq"], c["steps"], c["exp"], c["fact"],
            c["status"], c["prio"], task["link"], c.get("note", ""),
        ])
    return rows, summary


def apply_format(token, sid, gid, header_rows, start, end):
    def rgb(r, g, b):
        return {"red": r, "green": g, "blue": b}

    reqs = []
    if header_rows:
        reqs.append({"repeatCell": {
            "range": {"sheetId": gid, "startRowIndex": 0, "endRowIndex": 1,
                      "startColumnIndex": 0, "endColumnIndex": COLS},
            "cell": {"userEnteredFormat": {
                "textFormat": {"bold": True}, "backgroundColor": rgb(0.94, 0.95, 0.97),
                "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP"}},
            "fields": "userEnteredFormat(textFormat,backgroundColor,verticalAlignment,wrapStrategy)"}})
        for i, px in enumerate(COL_WIDTHS):
            reqs.append({"updateDimensionProperties": {
                "range": {"sheetId": gid, "dimension": "COLUMNS",
                          "startIndex": i, "endIndex": i + 1},
                "properties": {"pixelSize": px}, "fields": "pixelSize"}})
        reqs.append({"updateSheetProperties": {
            "properties": {"sheetId": gid, "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount"}})

    task_row = start if not header_rows else start + 1
    reqs += [
        {"repeatCell": {
            "range": {"sheetId": gid, "startRowIndex": task_row, "endRowIndex": task_row + 1,
                      "startColumnIndex": 0, "endColumnIndex": COLS},
            "cell": {"userEnteredFormat": {
                "textFormat": {"bold": True}, "backgroundColor": rgb(0.93, 0.95, 0.99),
                "verticalAlignment": "MIDDLE"}},
            "fields": "userEnteredFormat(textFormat,backgroundColor,verticalAlignment)"}},
        {"repeatCell": {
            "range": {"sheetId": gid, "startRowIndex": task_row + 1, "endRowIndex": end,
                      "startColumnIndex": 0, "endColumnIndex": COLS},
            "cell": {"userEnteredFormat": {"wrapStrategy": "WRAP", "verticalAlignment": "TOP"}},
            "fields": "userEnteredFormat(wrapStrategy,verticalAlignment)"}},
        {"updateDimensionProperties": {
            "range": {"sheetId": gid, "dimension": "ROWS",
                      "startIndex": task_row, "endIndex": task_row + 1},
            "properties": {"pixelSize": 46}, "fields": "pixelSize"}},
        {"updateDimensionProperties": {
            "range": {"sheetId": gid, "dimension": "ROWS",
                      "startIndex": task_row + 1, "endIndex": end},
            "properties": {"pixelSize": 120}, "fields": "pixelSize"}},
    ]
    st, res = ws.http("POST", f"{ws.SHEETS}/{sid}:batchUpdate", token, data={"requests": reqs})
    return st, res


def run(token, sid, gid, task_id, task, cases, dry_run):
    book, props = sheet_by_gid(token, sid, gid)
    title = props["title"]
    print(f"Таблица: '{book}' | лист: '{title}' (gid={gid})")

    existing = read_range(token, sid, title, f"A1:K{MAX_ROW}")
    # шапка на месте?
    has_header = bool(existing) and str(existing[0][0]).strip().upper() == "ID"

    ids, task_keys, last_row = [], [], 0
    for i, r in enumerate(existing):
        cells = (r + [""] * COLS)[:COLS]
        if any(str(c).strip() for c in cells):
            last_row = i + 1
        a, b = str(cells[0]).strip(), str(cells[1]).strip()
        if a.isdigit():
            ids.append(int(a))
        if "RAZRABOTKA-" in b.upper():
            task_keys.append(b.split(":")[0].strip().upper())

    key = task["key"]
    duplicated = [k for k in task_keys if k.upper() == key.upper()]
    print(f"Заполнено строк: {last_row} | задач в листе: {len(set(task_keys))}")
    if duplicated:
        print(f"ВНИМАНИЕ: задача {key} уже присутствует в листе.")
        if not dry_run:
            raise RuntimeError(f"Задача {key} уже есть в таблице — дубликат не добавляю. "
                               "Удалите старый блок или используйте другой лист.")
        print("  (dry-run) блок не будет добавлен")

    if task_id is None:
        task_id = (max(ids) + 1) if ids else 1
    start_row = max(last_row + 2, 1) if last_row else 1
    rows, summary = build_rows(not has_header, task_id, task, cases)
    end_row = start_row + len(rows) - 1

    print(f"Задача: {key} — {task['title']}")
    print(f"Проверок: {len(cases)} | сводка: {summary}")
    print(f"ID задачи: {task_id} | строки для записи: {start_row}–{end_row}")
    if dry_run:
        print("\n(dry-run) первые строки:")
        for r in rows[:3]:
            print("  " + " | ".join(str(x)[:28] for x in r[:5]))
        print("(dry-run) запись не выполнялась")
        return 0

    st, res = ws.http("POST", f"{ws.SHEETS}/{sid}/values:batchUpdate", token,
                      data={"valueInputOption": "RAW",
                            "data": [{"range": f"'{title}'!A{start_row}:K{end_row}",
                                      "values": rows}]})
    if st != 200:
        raise RuntimeError(f"Ошибка записи: HTTP {st} {json.dumps(res, ensure_ascii=False)[:700]}")
    print(f"Записано строк: {res.get('totalUpdatedRows')}, ячеек: {res.get('totalUpdatedCells')}")

    st, res = apply_format(token, sid, gid, not has_header, start_row - 1, end_row - 1)
    print("Оформление применено" if st == 200 else f"Оформление не применилось: {st} {res}")

    got = read_range(token, sid, title, f"A{start_row}:K{end_row}")
    bad = 0
    for i in range(max(len(rows), len(got))):
        a = rows[i] if i < len(rows) else []
        b = got[i] if i < len(got) else []
        for j in range(COLS):
            if str(a[j] if j < len(a) else "") != str(b[j] if j < len(b) else ""):
                bad += 1
    print(f"Сверка: расхождений {bad} | результат: " + ("УСПЕШНО" if bad == 0 else "ПРОВЕРИТЬ"))
    return 0 if bad == 0 else 1


def selftest(token, sid, cases):
    """Пишет блок на временный лист и удаляет его — проверка всего пути записи."""
    name = f"selftest_{int(time.time())}"
    st, res = ws.http("POST", f"{ws.SHEETS}/{sid}:batchUpdate", token,
                      data={"requests": [{"addSheet": {"properties": {"title": name}}}]})
    if st != 200:
        raise RuntimeError(f"Не удалось создать тестовый лист: {st} {res}")
    gid = res["replies"][0]["addSheet"]["properties"]["sheetId"]
    print(f"Создан временный лист '{name}' (gid={gid})")
    try:
        task = {"key": "RAZRABOTKA-0000", "title": "SELFTEST: проверка записи",
                "status": "Тестируется", "prio": "Низкий",
                "link": "https://tracker.yandex.ru/RAZRABOTKA-0000"}
        rc = run(token, sid, gid, 1, task, cases[:3], dry_run=False)
        print("SELFTEST: " + ("ПРОЙДЕН" if rc == 0 else "НЕ ПРОЙДЕН"))
        return rc
    finally:
        ws.http("POST", f"{ws.SHEETS}/{sid}:batchUpdate", token,
                data={"requests": [{"deleteSheet": {"sheetId": gid}}]})
        print("Временный лист удалён")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--task", help="ключ задачи, например RAZRABOTKA-6131")
    ap.add_argument("--title", help="название задачи")
    ap.add_argument("--cases", default=os.path.join(HERE, "cases.json"))
    ap.add_argument("--spreadsheet", default=DEFAULT_SPREADSHEET)
    ap.add_argument("--gid", type=int, default=DEFAULT_GID)
    ap.add_argument("--status", default="Тестируется")
    ap.add_argument("--prio", default="Критичный")
    ap.add_argument("--link", default=None)
    ap.add_argument("--note", default="")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--jwt", default=os.path.join(HERE, ".jwt"),
                    help="путь к подписанному JWT (по умолчанию рядом со скриптом)")
    args = ap.parse_args()

    jwt_path = args.jwt if os.path.isabs(args.jwt) else os.path.abspath(args.jwt)
    if not os.path.exists(jwt_path):
        raise SystemExit(f"Нет файла с JWT: {jwt_path}. Сначала запустите make_jwt.ps1 "
                         "или используйте fill_task.ps1.")
    jwt = open(jwt_path, encoding="utf-8").read().strip()
    token = ws.exchange_jwt(jwt)

    if args.selftest:
        cases = json.load(open(args.cases, encoding="utf-8"))
        return selftest(token, args.spreadsheet, cases)

    if not args.task or not args.title:
        raise SystemExit("Нужны --task и --title (или --selftest)")
    cases = json.load(open(args.cases, encoding="utf-8"))
    task = {
        "key": args.task,
        "title": f"{args.task}: {args.title}" if not args.title.startswith(args.task) else args.title,
        "status": args.status,
        "prio": args.prio,
        "link": args.link or f"https://tracker.yandex.ru/{args.task}",
        "note": args.note,
    }
    return run(token, args.spreadsheet, args.gid, None, task, cases, args.dry_run)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except RuntimeError as e:
        print(f"ОШИБКА: {e}", file=sys.stderr)
        sys.exit(1)
