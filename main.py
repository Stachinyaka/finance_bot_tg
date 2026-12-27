import calendar
import io
import json
import os
import re
import sqlite3
import sys
import hmac
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

ADD, LIMIT, REPORT, EXCEL = "Внести затраты", "Лимит", "Затраты", "Excel"
CATEGORIES = ["Транспорт", "Медицина", "Продукты", "Кафе", "Жильё", "Одежда",
              "Связь", "Досуг", "Образование", "Другое"]
MENU = {"keyboard": [[{"text": a}, {"text": b}] for a, b in
                     [(ADD, LIMIT), (REPORT, EXCEL)]], "resize_keyboard": True}
PERIOD = ("Напишите период. Например, 10.10.2026 за день, 10.2026 за месяц "
          "или 01.10.2026–15.10.2026 за несколько дней.")


def day(s):
    d = datetime.strptime(s, "%d.%m.%Y").date()
    if d.year < 1900:
        raise ValueError
    return d.isoformat()


def period(s):
    if re.fullmatch(r"\d{1,2}\.\d{4}", s):
        first = date.fromisoformat(day("01." + s))
        return first.isoformat(), first.replace(day=calendar.monthrange(first.year, first.month)[1]).isoformat()
    parts = re.split(r"\s*[-–—]\s*", s)
    a, b = day(parts[0]), day(parts[-1])
    if len(parts) > 2 or b < a:
        raise ValueError
    return a, b


def amount(s):
    s = s.replace(",", ".")
    if not re.fullmatch(r"[0-9]{1,10}(\.[0-9]{1,2})?", s):
        raise ValueError
    rub, _, kop = s.partition(".")
    value = int(rub) * 100 + int(kop.ljust(2, "0"))
    if not value:
        raise ValueError
    return value


def money(n):
    r, k = divmod(int(n), 100)
    return f"{r:,}".replace(",", " ") + (f",{k:02}" if k else "") + " ₽"


def label(a, b=None):
    start = date.fromisoformat(a).strftime("%d.%m.%Y")
    return start + " – " + label(b) if b and a != b else start


def workbook(rows, totals, span):
    book = Workbook()
    summary = book.active
    summary.title = "Итоги"
    summary.append(["Период", label(*span)])
    summary.append(["Категория", "Сумма, ₽"])
    for category, n in totals.most_common():
        summary.append([category, n / 100])
    summary.append(["Всего", sum(totals.values()) / 100])
    detail = book.create_sheet("Расходы")
    detail.append(["Дата", "Категория", "Сумма, ₽"])
    for d, category, n in rows:
        detail.append([date.fromisoformat(d), category, n / 100])
    detail.auto_filter.ref = detail.dimensions
    for sheet, header in [(summary, 2), (detail, 1)]:
        sheet.freeze_panes = f"A{header+1}"
        for col in "ABC":
            sheet.column_dimensions[col].width = 28
        for cell in sheet[header]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="145969")
        for row in sheet.iter_rows(min_row=header+1):
            row[-1].number_format = '#,##0.00'
            if sheet is detail:
                row[0].number_format = "dd.mm.yyyy"
    output = io.BytesIO()
    book.save(output)
    return output.getvalue()


class Bot:
    def __init__(self, db, api):
        self.api = api
        self.db = db
        self.sessions = {}

    def handle(self, update):
        cb = update.get("callback_query", {})
        msg = cb.get("message") or update.get("message", {})
        if msg.get("chat", {}).get("type") != "private":
            return
        uid = msg["chat"]["id"]
        state = self.sessions.setdefault(uid, {})
        value = msg.get("text", "").strip()
        action = None
        if cb:
            action = state.get("buttons", {}).get(cb.get("data"))
            self.api("answerCallbackQuery", callback_query_id=cb["id"],
                     text="" if action else "Эта кнопка устарела")
            if not action:
                return
            state.pop("buttons")
        elif value in (ADD, LIMIT, REPORT, EXCEL, "/start", "/cancel"):
            state.clear()
            action = value

        def send(text, buttons=(), menu=False):
            args = dict(chat_id=uid, text=text, parse_mode="HTML")
            if buttons:
                keys = {}
                lines = []
                for row in buttons:
                    line = []
                    for title, command in row:
                        key = uuid4().hex
                        keys[key] = command
                        line.append(dict(text=title, callback_data=key))
                    lines.append(line)
                state["buttons"] = keys
                args["reply_markup"] = {"inline_keyboard": lines}
            elif menu:
                args["reply_markup"] = MENU
            self.api("sendMessage", **args)

        def ask(step, prompt):
            state["step"] = step
            send(prompt)

        def finish(text):
            state.clear()
            send(text, menu=True)

        def report(span, export=False):
            state.clear()
            state["span"] = span
            rows = self.db.execute(
                "SELECT d,category,cents FROM expenses WHERE uid=? AND d BETWEEN ? AND ? ORDER BY d,draft",
                (uid, *span)).fetchall()
            totals = Counter()
            for _, category, n in rows:
                totals[category] += n
            if export:
                self.api("sendDocument", chat_id=uid, document=workbook(rows, totals, span),
                         caption="Расходы за " + label(*span))
            lines = [f"<b>Затраты за {label(*span)}</b>"]
            lines += [f"{c} — {money(n)}" for c, n in totals.most_common()]
            lines.append(f"<b>Всего — {money(sum(totals.values()))}</b>")
            send("\n".join(lines), [[("Выбрать период", "choose"), ("Excel", "download")]])

        if action in (REPORT, EXCEL):
            today = datetime.now(timezone(timedelta(hours=3)))
            return report(period(today.strftime("%m.%Y")), action == EXCEL)
        if action == "download":
            return report(state["span"], True)
        if action == "choose":
            return ask("report", PERIOD)
        if action == LIMIT:
            return send("Что сделать с лимитами?", [[("Посмотреть лимиты", "list")],
                                                    [("Изменить лимиты", "budget")]])
        if action == "list":
            lines = []
            for a, b, cap in self.db.execute("SELECT a,b,cents FROM limits WHERE uid=? ORDER BY a DESC", (uid,)):
                spent = self.db.execute("SELECT coalesce(sum(cents),0) FROM expenses WHERE uid=? AND d BETWEEN ? AND ?",
                                        (uid, a, b)).fetchone()[0]
                status = "Осталось" if spent <= cap else "Превышение"
                lines.append(f"<b>{label(a,b)}</b>\nЛимит {money(cap)}, потрачено {money(spent)}\n{status} {money(abs(cap-spent))}")
            while len(lines) > 20:
                send("\n\n".join(lines[:20]))
                lines = lines[20:]
            return send("\n\n".join(lines) or "Лимитов пока нет.", [[("Изменить лимиты", "budget")]])
        if action in (ADD, "budget", "edit"):
            budget = action == "budget" or state.get("budget", False)
            state.clear()
            state.update(budget=budget, draft=uuid4().hex)
            if budget:
                return ask("period", "Выберите период для лимита. " + PERIOD)
            return ask("date", "Напишите дату расхода, например 10.10.2026.")
        if action in ("/cancel", "delete"):
            return finish("Черновик удалён. Сохранённые данные не изменились.")
        if action == "save":
            if state["budget"]:
                self.db.execute("INSERT INTO limits VALUES(?,?,?,?) ON CONFLICT(uid,a,b) DO UPDATE SET cents=excluded.cents",
                                (uid, *state["span"], state["amount"]))
            else:
                self.db.execute("INSERT INTO expenses VALUES(?,?,?,?,?) ON CONFLICT(draft) DO NOTHING",
                                (uid, state["date"], state["category"], state["amount"], state["draft"]))
            return finish("Лимит сохранён." if state["budget"] else "Расход сохранён.")
        if action in CATEGORIES:
            state["category"] = action
            return ask("amount", "Напишите сумму затрат в рублях.")
        step = state.get("step")
        if step == "date":
            try:
                state["date"] = day(value)
            except ValueError:
                return send("Проверьте дату. Пример — 10.10.2026.")
            state["step"] = "category"
            return send("Выберите категорию", [[(c, c) for c in CATEGORIES[i:i+2]]
                                               for i in range(0, len(CATEGORIES), 2)])
        if step in ("period", "report"):
            try:
                span = period(value)
            except ValueError:
                return send("Проверьте даты и их порядок. " + PERIOD)
            if step == "report":
                return report(span)
            state["span"] = span
            return ask("amount", "Напишите сумму лимита в рублях.")
        if step == "amount":
            try:
                state["amount"] = amount(value)
            except ValueError:
                return send("Введите положительную сумму, например 100 или 125,50.")
            n = money(state["amount"])
            if state["budget"]:
                prompt = f"Установить лимит <b>{n}</b> на <b>{label(*state['span'])}</b>?"
                prompt += "\nСтарый лимит за этот же период будет заменён."
            else:
                prompt = (f"Добавить <b>{n}</b> в категорию <b>{state['category']}</b> "
                          f"за <b>{label(state['date'])}</b>?")
            state["step"] = "confirm"
            return send(prompt, [[("Сохранить", "save"), ("Удалить", "delete"), ("Изменить", "edit")]])
        if state.get("buttons"):
            return send("Выберите кнопку под предыдущим сообщением или отправьте /cancel.")
        finish("Выберите действие. Для отмены ввода отправьте /cancel.")


SCHEMA = [
    """CREATE TABLE IF NOT EXISTS expenses(
    uid BIGINT, d TEXT, category TEXT, cents BIGINT, draft TEXT PRIMARY KEY)""",
    "CREATE INDEX IF NOT EXISTS by_day ON expenses(uid,d)",
    """CREATE TABLE IF NOT EXISTS limits(
    uid BIGINT, a TEXT, b TEXT, cents BIGINT, PRIMARY KEY(uid,a,b))""",
    "CREATE TABLE IF NOT EXISTS dialogs(uid BIGINT PRIMARY KEY, payload TEXT)",
    "CREATE TABLE IF NOT EXISTS received(update_id BIGINT PRIMARY KEY)"
]


class Database:
    def __init__(self, conn):
        self.conn = conn

    def execute(self, query, values=()):
        return self.conn.execute(query.replace("?", "%s"), values)


def connect(url):
    import psycopg
    return psycopg.connect(url, connect_timeout=10, prepare_threshold=None)


def setup(db):
    for query in SCHEMA:
        db.execute(query)


def process(db, update, uid, api):
    # One transaction covers the update ID, the draft and the financial changes.
    if not db.execute("INSERT INTO received VALUES(?) ON CONFLICT DO NOTHING RETURNING update_id",
                      (update["update_id"],)).fetchone():
        return
    db.execute("INSERT INTO dialogs VALUES(?,?) ON CONFLICT DO NOTHING", (uid, "{}"))
    lock = "" if isinstance(db, sqlite3.Connection) else " FOR UPDATE"
    payload = db.execute("SELECT payload FROM dialogs WHERE uid=?" + lock, (uid,)).fetchone()[0]
    bot = Bot(db, api)
    bot.sessions[uid] = json.loads(payload)
    bot.handle(update)
    db.execute("UPDATE dialogs SET payload=? WHERE uid=?", (json.dumps(bot.sessions[uid]), uid))


def secret():
    return hmac.digest(os.environ["BOT_TOKEN"].strip().encode(), b"finance-webhook-v1", "sha256").hex()


def telegram(method, **params):
    import requests
    token = os.environ["BOT_TOKEN"].strip()
    doc = params.pop("document", None)
    if "reply_markup" in params:
        params["reply_markup"] = json.dumps(params["reply_markup"])
    files = {"document": ("expenses.xlsx", doc)} if doc else None
    r = requests.post(f"https://api.telegram.org/bot{token}/{method}",
                      data=params, files=files, timeout=(5, 20))
    if not r.ok or not r.json().get("ok"):
        if method == "answerCallbackQuery" and r.status_code == 400:
            return
        raise RuntimeError(f"Telegram {method} HTTP {r.status_code}")


def dispatch(update):
    cb = update.get("callback_query", {})
    msg = cb.get("message") or update.get("message", {})
    chat = msg.get("chat", {})
    uid = chat.get("id")
    if chat.get("type") != "private" or uid != (cb or msg).get("from", {}).get("id"):
        return
    outbox = []
    with connect(os.environ["DATABASE_URL"]) as conn:
        process(Database(conn), update, uid, lambda method, **kw: outbox.append((method, kw)))
    # Never repeat a financial write if delivery of a reply fails.
    for method, params in outbox:
        try:
            telegram(method, **params)
        except Exception as exc:
            print("Ошибка ответа Telegram", method, type(exc).__name__, flush=True)


def app(env, start_response):
    def reply(status):
        start_response(status, [("Content-Type", "text/plain")])
        return [b"OK" if status.startswith("200") else b"Error"]
    if env.get("PATH_INFO") == "/":
        return reply("200 OK")
    if env.get("PATH_INFO") != "/telegram" or env.get("REQUEST_METHOD") != "POST":
        return reply("404 Not Found")
    given = env.get("HTTP_X_TELEGRAM_BOT_API_SECRET_TOKEN", "")
    if not os.getenv("BOT_TOKEN") or not hmac.compare_digest(given.encode(), secret().encode()):
        return reply("403 Forbidden")
    try:
        size = int(env.get("CONTENT_LENGTH") or 0)
        if not 0 < size <= 1048576:
            return reply("400 Bad Request")
        dispatch(json.loads(env["wsgi.input"].read(size)))
        return reply("200 OK")
    except Exception as exc:
        print("Ошибка обработки", type(exc).__name__, flush=True)
        return reply("503 Service Unavailable")


def migrate(path, url, owner):
    with sqlite3.connect(Path(path).resolve().as_uri() + "?mode=ro", uri=True) as src, connect(url) as conn:
        db = Database(conn)
        setup(db)
        for table, columns, key in [
            ("expenses", "uid,d,category,cents,draft", "draft"),
            ("limits", "uid,a,b,cents", "uid,a,b")
        ]:
            count = 0
            for row in src.execute(f"SELECT {columns} FROM {table} WHERE uid=?", (owner,)):
                marks = ",".join("?" for _ in row)
                count += db.execute(f"INSERT INTO {table} VALUES({marks}) ON CONFLICT({key}) DO NOTHING", row).rowcount
            print(table, count)
    print("Перенос завершён. Существующие записи сохранены.")


def run():
    if sys.argv[1:] == ["migrate"]:
        from getpass import getpass
        migrate("finance.sqlite3", getpass("Строка подключения Neon (ввод скрыт) ").strip(),
                int(input("Ваш Telegram ID ")))
        return
    domain = os.getenv("RAILWAY_PUBLIC_DOMAIN", "").strip()
    if domain and os.getenv("BOT_TOKEN") and os.getenv("DATABASE_URL"):
        with connect(os.environ["DATABASE_URL"]) as conn:
            setup(Database(conn))
        telegram("setWebhook", url=f"https://{domain}/telegram", secret_token=secret(),
                 max_connections=1, allowed_updates=json.dumps(["message", "callback_query"]))
        print("Webhook подключён", flush=True)
    else:
        print("Ожидаю домен Railway, BOT_TOKEN и DATABASE_URL. После настройки перезапустите сервис.", flush=True)
    os.execl(sys.executable, sys.executable, "-m", "gunicorn", "--bind",
             "0.0.0.0:" + os.getenv("PORT", "8080"), "--timeout", "90", "main:app")


if __name__ == "__main__":
    try:
        run()
    except Exception as exc:
        raise SystemExit("Ошибка запуска или импорта — " + (str(exc) if type(exc) is RuntimeError else type(exc).__name__)) from None
