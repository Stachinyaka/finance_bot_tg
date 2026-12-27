import calendar
import io
import json
import os
import re
import sqlite3
import time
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
    r, k = divmod(n, 100)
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
    def __init__(self, path, api):
        self.api = api
        self.sessions = {}
        self.db = sqlite3.connect(path)
        self.db.executescript("""
        CREATE TABLE IF NOT EXISTS expenses(
            uid INTEGER, d TEXT, category TEXT, cents INTEGER, draft TEXT UNIQUE);
        CREATE INDEX IF NOT EXISTS by_day ON expenses(uid,d);
        CREATE TABLE IF NOT EXISTS limits(
            uid INTEGER, a TEXT, b TEXT, cents INTEGER, PRIMARY KEY(uid,a,b));
        """)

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
                "SELECT d,category,cents FROM expenses WHERE uid=? AND d BETWEEN ? AND ? ORDER BY d,rowid",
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
            with self.db:
                if state["budget"]:
                    self.db.execute("INSERT OR REPLACE INTO limits VALUES(?,?,?,?)",
                                    (uid, *state["span"], state["amount"]))
                else:
                    self.db.execute("INSERT OR IGNORE INTO expenses VALUES(?,?,?,?,?)",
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


def main():
    import requests
    token = os.getenv("BOT_TOKEN", "").strip()
    if not token:
        from getpass import getpass
        token = getpass("Вставьте токен от BotFather и нажмите Enter (ввод скрыт) ").strip()
    if not token:
        raise SystemExit("Токен не указан.")

    def api(method, **params):
        doc = params.pop("document", None)
        files = {"document": ("expenses.xlsx", doc)} if doc else None
        if "reply_markup" in params:
            params["reply_markup"] = json.dumps(params["reply_markup"])
        response = requests.post(f"https://api.telegram.org/bot{token}/{method}",
                                 data=params, files=files, timeout=(10, 50))
        response.raise_for_status()
        return response.json()["result"]

    db_dir = Path("/app/data") if Path("/app/data").is_dir() else Path(__file__).resolve().parent
    db_dir.mkdir(parents=True, exist_ok=True)

    bot = Bot(db_dir / "finance.sqlite3", api)
    offset = 0
    while True:
        try:
            updates = api("getUpdates", offset=offset, timeout=30,
                          allowed_updates=json.dumps(["message", "callback_query"]))
            for update in updates:
                offset = update["update_id"] + 1
                try:
                    bot.handle(update)
                except (requests.RequestException, sqlite3.Error) as err:
                    print("Ошибка обработки", type(err).__name__, flush=True)
        except requests.HTTPError as err:
            if err.response.status_code in (401, 404, 409):
                raise SystemExit("Проверьте токен, отключите webhook и другие запущенные копии бота.") from None
            time.sleep(5)
        except requests.RequestException:
            time.sleep(5)


if __name__ == "__main__":
    main()
