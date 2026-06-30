"""
VK Sender — safe local sender for selected VK recipients.

Examples:
    python send.py --dry-run
    python send.py --send
    python send.py

Required files:
    .env              VK_TOKEN=...
    recipients.xlsx   skip,region,name,user_id,vk_url
    message.txt       message template
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import openpyxl
import os
import platform
import random
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from string import Formatter

import requests
from dotenv import load_dotenv

if sys.platform == "win32":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")

HERE = Path(__file__).parent
load_dotenv(HERE / ".env")

VK_API = "https://api.vk.com/method/"
VERSION = "5.199"
TOKEN = os.getenv("VK_TOKEN", "")

MSG_FILE  = HERE / "message.txt"
RCPT_FILE = HERE / "recipients.xlsx"
LOG_FILE  = HERE / "send_log.csv"

FIELDS = ["skip", "region", "name", "user_id", "vk_url"]
LOG_FIELDS = [
    "timestamp",
    "user_id",
    "name",
    "region",
    "status",
    "error_code",
    "error",
    "random_id",
    "message_hash",
]

# Пустая колонка skip = отправить, любой символ = пропустить


class VkApiError(RuntimeError):
    def __init__(self, code: int | str, message: str):
        self.code = code
        self.message = message
        super().__init__(f"VK {code}: {message}")


def vk(method: str, **params) -> dict:
    if not TOKEN:
        raise RuntimeError("VK_TOKEN не задан. Создай файл .env с VK_TOKEN=...")
    params.update(access_token=TOKEN, v=VERSION)
    r = requests.post(VK_API + method, data=params, timeout=15)
    r.raise_for_status()
    data = r.json()
    if "error" in data:
        err = data["error"]
        raise VkApiError(err.get("error_code", "?"), err.get("error_msg", "unknown error"))
    return data["response"]


def explain_vk_error(exc: Exception) -> tuple[str, str]:
    if isinstance(exc, VkApiError):
        code = str(exc.code)
        hints = {
            "5": "неверный или просроченный токен",
            "6": "слишком много запросов в секунду",
            "7": "недостаточно прав токена",
            "15": "нет доступа",
            "100": "неверный параметр запроса",
            "901": "пользователь запретил сообщения",
            "902": "нельзя отправить сообщение этому пользователю",
            "914": "сообщение слишком длинное",
        }
        hint = hints.get(code)
        return code, f"{exc.message}" + (f" ({hint})" if hint else "")
    return "", str(exc)


def read_message() -> str:
    if not MSG_FILE.exists():
        MSG_FILE.write_text("Привет, {name}!\n\nВведи сообщение здесь.", encoding="utf-8")
    return MSG_FILE.read_text(encoding="utf-8").strip()


def open_editor(path: Path):
    if platform.system() == "Windows":
        subprocess.run(["notepad", str(path)], check=False)
    else:
        editor = os.environ.get("EDITOR", "nano")
        subprocess.run([editor, str(path)], check=False)


def read_recipients() -> list[dict]:
    if not RCPT_FILE.exists():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(FIELDS)
        wb.save(RCPT_FILE)
        return []
    wb = openpyxl.load_workbook(RCPT_FILE)
    ws = wb.active
    headers = [str(c.value or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1))]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        r = {headers[i]: str(v or "").strip() for i, v in enumerate(row) if i < len(headers)}
        if r.get("user_id"):
            rows.append(r)
    return rows


def save_recipients(recipients: list[dict]):
    if RCPT_FILE.exists():
        wb = openpyxl.load_workbook(RCPT_FILE)
        ws = wb.active
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.value = None
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(FIELDS)
        ws.column_dimensions['A'].width = 6
        ws.column_dimensions['B'].width = 35
        ws.column_dimensions['C'].width = 25
        ws.column_dimensions['D'].width = 14
        ws.column_dimensions['E'].width = 35
    for i, r in enumerate(recipients, start=2):
        for j, field in enumerate(FIELDS, start=1):
            ws.cell(row=i, column=j, value=r.get(field, ""))
    wb.save(RCPT_FILE)


def is_active(r: dict) -> bool:
    return r.get("skip", "").strip() == ""


def active_recipients() -> list[dict]:
    return [r for r in read_recipients() if is_active(r)]


def validate_recipients(rows: list[dict]) -> list[str]:
    problems: list[str] = []
    seen: set[str] = set()
    for i, r in enumerate(rows, 1):
        user_id = r.get("user_id", "")
        if not user_id.isdigit():
            problems.append(f"строка {i}: user_id должен содержать только цифры")
        if user_id in seen:
            problems.append(f"строка {i}: дубль user_id={user_id}")
        seen.add(user_id)
    return problems


def render_message(template: str, recipient: dict) -> str:
    data = {k: recipient.get(k, "") for k in FIELDS}
    return template.format_map(SafeDict(data))


class SafeDict(dict):
    def __missing__(self, key):
        return "{" + key + "}"


def template_fields(template: str) -> set[str]:
    fields = set()
    for _, field_name, _, _ in Formatter().parse(template):
        if field_name:
            fields.add(field_name.split(".", 1)[0].split("[", 1)[0])
    return fields


def message_hash(message: str) -> str:
    return hashlib.sha256(message.encode("utf-8")).hexdigest()[:16]


def read_success_log() -> set[tuple[str, str]]:
    if not LOG_FILE.exists():
        return set()
    with open(LOG_FILE, encoding="utf-8-sig") as f:
        rows = csv.DictReader(f)
        return {
            (r.get("user_id", ""), r.get("message_hash", ""))
            for r in rows
            if r.get("status") == "ok"
        }


def append_log(row: dict):
    exists = LOG_FILE.exists()
    with open(LOG_FILE, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=LOG_FIELDS)
        if not exists:
            w.writeheader()
        w.writerow({field: row.get(field, "") for field in LOG_FIELDS})


def show_message():
    print("\n── Сообщение ──────────────────────────")
    print(read_message())
    print("───────────────────────────────────────")


def edit_message():
    open_editor(MSG_FILE)
    print("Сообщение сохранено.")


def show_recipients():
    rcpt = read_recipients()
    active = sum(1 for r in rcpt if is_active(r))
    print(f"\n── Все получатели ({len(rcpt)}, активных: {active}) ──")
    for i, r in enumerate(rcpt, 1):
        mark = "✓" if is_active(r) else "✗"
        print(f"  {i:2}. [{mark}] {r['name']} — {r['region']} — id{r['user_id']}")
    print("───────────────────────────────────────")
    problems = validate_recipients(rcpt)
    if problems:
        print("\nПроблемы:")
        for p in problems:
            print(f"  ! {p}")


def add_recipient():
    print("\nДобавить получателя:")
    region = input("  Регион: ").strip()
    name = input("  Имя:    ").strip()
    user_id = input("  VK ID (только цифры): ").strip()
    if not user_id.isdigit():
        print("Неверный ID, отменено.")
        return
    vk_url = f"https://vk.com/id{user_id}"
    rcpt = read_recipients()
    if any(r["user_id"] == user_id for r in rcpt):
        print("Такой user_id уже есть, отменено.")
        return
    rcpt.append({"skip": "", "region": region, "name": name, "user_id": user_id, "vk_url": vk_url})
    save_recipients(rcpt)
    print(f"Добавлен: {name} ({vk_url})")


def toggle_recipient():
    rcpt = read_recipients()
    if not rcpt:
        print("Список пуст.")
        return
    show_recipients()
    try:
        n = int(input("Номер для переключения (0 — отмена): "))
    except ValueError:
        return
    if n == 0 or n > len(rcpt):
        return
    r = rcpt[n - 1]
    r["skip"] = "x" if is_active(r) else ""
    save_recipients(rcpt)
    status = "включён ✓" if is_active(r) else "выключен ✗"
    print(f"{r['name']} → {status}")


def preview(recipients: list[dict], template: str, limit: int = 5):
    print("\n── Предпросмотр ────────────────────────")
    print(f"Активных получателей: {len(recipients)}")
    fields = template_fields(template)
    if fields:
        print("Поля шаблона:", ", ".join(sorted(fields)))
    for r in recipients[:limit]:
        rendered = render_message(template, r)
        print(f"\n[{r['name']} — {r['region']} — id{r['user_id']}]")
        print(rendered)
    if len(recipients) > limit:
        print(f"\n...и ещё {len(recipients) - limit} получатель(ей)")
    print("───────────────────────────────────────")


def send_all(dry_run: bool = False, skip_sent: bool = True):
    recipients = active_recipients()
    if not recipients:
        print("Нет активных получателей.")
        return
    problems = validate_recipients(recipients)
    if problems:
        print("Сначала исправь список получателей:")
        for p in problems:
            print(f"  ! {p}")
        return

    template = read_message()
    if not template:
        print("Сообщение пустое.")
        return

    preview(recipients, template)
    if dry_run:
        print("\nDry-run: ничего не отправлено.")
        return

    confirm = input("\nОтправить? Напиши ДА: ").strip()
    if confirm != "ДА":
        print("Отменено.")
        return

    sent = read_success_log() if skip_sent else set()
    ok, fail, skipped = 0, 0, 0
    for r in recipients:
        message = render_message(template, r)
        h = message_hash(message)
        if skip_sent and (r["user_id"], h) in sent:
            print(f"↷ {r['name']} — {r['region']} ... уже отправляли")
            skipped += 1
            continue

        rid = random.randint(1, 2**31)
        print(f"→ {r['name']} — {r['region']} ...", end=" ", flush=True)
        try:
            vk("messages.send", user_id=r["user_id"], message=message, random_id=rid)
            print("✓")
            ok += 1
            append_log(log_row(r, "ok", "", "", rid, h))
        except Exception as e:
            code, msg = explain_vk_error(e)
            print(f"✗ {msg}")
            fail += 1
            append_log(log_row(r, "fail", code, msg, rid, h))
        time.sleep(0.45)

    print(f"\nГотово: {ok} отправлено, {fail} ошибок, {skipped} пропущено.")
    print(f"Лог: {LOG_FILE}")


def log_row(recipient: dict, status: str, error_code: str, error: str, random_id: int, h: str) -> dict:
    return {
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "user_id": recipient.get("user_id", ""),
        "name": recipient.get("name", ""),
        "region": recipient.get("region", ""),
        "status": status,
        "error_code": error_code,
        "error": error,
        "random_id": random_id,
        "message_hash": h,
    }


MENU = """
╔══════════════════════════════╗
║        VK Sender             ║
╠══════════════════════════════╣
║  1. Показать сообщение       ║
║  2. Редактировать сообщение  ║
║  3. Показать получателей     ║
║  4. Добавить получателя      ║
║  5. Вкл/выкл получателя      ║
║  6. Dry-run активным         ║
║  7. Отправить активным       ║
║  0. Выход                    ║
╚══════════════════════════════╝"""

ACTIONS = {
    "1": show_message,
    "2": edit_message,
    "3": show_recipients,
    "4": add_recipient,
    "5": toggle_recipient,
    "6": lambda: send_all(dry_run=True),
    "7": lambda: send_all(dry_run=False),
}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Safe VK sender")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="show rendered messages without sending")
    mode.add_argument("--send", action="store_true", help="send to active recipients after confirmation")
    parser.add_argument("--no-skip-sent", action="store_true", help="allow resending same text to same user")
    return parser.parse_args()


def require_token_if_sending(send: bool):
    if send and not TOKEN:
        print("Ошибка: VK_TOKEN не найден.")
        print("Создай файл .env рядом со скриптом:")
        print("  VK_TOKEN=vk1.a.xxx...")
        sys.exit(1)


def main():
    args = parse_args()
    if args.dry_run:
        send_all(dry_run=True, skip_sent=not args.no_skip_sent)
        return
    if args.send:
        require_token_if_sending(True)
        send_all(dry_run=False, skip_sent=not args.no_skip_sent)
        return

    require_token_if_sending(False)
    while True:
        print(MENU)
        choice = input("Выбор: ").strip()
        if choice == "0":
            break
        action = ACTIONS.get(choice)
        if action:
            if choice == "7":
                require_token_if_sending(True)
            action()
        else:
            print("Неверный выбор.")


if __name__ == "__main__":
    main()
