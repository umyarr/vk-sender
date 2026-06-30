"""
Собирает user_id администраторов из групп «Твой Ход» по регионам.
Результат сохраняет в admins.xlsx.

Запуск:
    python collect_admins.py

Токен читается из файла .env рядом со скриптом.
"""

import sys
import time
import os
import requests
import openpyxl
from pathlib import Path
from dotenv import load_dotenv

if sys.platform == "win32":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")

VK_API = "https://api.vk.com/method/"
VERSION = "5.199"

HERE = Path(__file__).parent
load_dotenv(HERE / ".env")
TOKEN = os.getenv("VK_TOKEN", "")


def vk(method: str, **params) -> dict:
    if not TOKEN:
        raise RuntimeError("VK_TOKEN не задан. Создай файл .env с VK_TOKEN=...")
    params.update(access_token=TOKEN, v=VERSION)
    r = requests.post(VK_API + method, data=params, timeout=10)
    r.raise_for_status()
    data = r.json()
    if "error" in data:
        raise RuntimeError(f"VK error {data['error']['error_code']}: {data['error']['error_msg']}")
    return data["response"]


def get_group_contacts(screen_name: str) -> list[dict]:
    """Возвращает контакты группы (публичный раздел — не требует прав админа)."""
    resp = vk(
        "groups.getById",
        group_id=screen_name,
        fields="contacts",
    )
    groups = resp.get("groups", resp) if isinstance(resp, dict) else resp
    if isinstance(groups, list) and groups:
        return groups[0].get("contacts", [])
    return []


def main():
    # --- читаем группы из xlsx ---
    wb_src = openpyxl.load_workbook(HERE / "groups_prepared.xlsx")
    ws_src = wb_src.active
    headers = [c.value for c in next(ws_src.iter_rows(max_row=1))]

    seen = set()
    groups = []
    for row in ws_src.iter_rows(min_row=2, values_only=True):
        r = dict(zip(headers, row))
        if r.get("error") or not r.get("screen_name"):
            continue
        if r["screen_name"] not in seen:
            seen.add(r["screen_name"])
            groups.append({
                "group_name": r.get("group_name", ""),
                "region": r.get("region", ""),
                "screen_name": r["screen_name"],
                "owner_id": r.get("owner_id", ""),
            })

    print(f"Групп найдено: {len(groups)}\n")

    # --- собираем администраторов ---
    results = []
    for g in groups:
        print(f"→ {g['region']} ({g['screen_name']}) ...", end=" ")
        try:
            contacts = get_group_contacts(g["screen_name"])
            for m in contacts:
                uid = m.get("user_id")
                if not uid:
                    continue
                results.append({
                    "region": g["region"],
                    "group": g["group_name"],
                    "screen_name": g["screen_name"],
                    "user_id": uid,
                    "desc": m.get("desc", ""),
                    "vk_url": f"https://vk.com/id{uid}",
                })
            print(f"✓ {len(contacts)} контакт(ов)")
        except Exception as e:
            print(f"! Ошибка: {e}")
            results.append({
                "region": g["region"],
                "group": g["group_name"],
                "screen_name": g["screen_name"],
                "user_id": "",
                "first_name": "",
                "last_name": "",
                "role": "ERROR",
                "vk_url": "",
            })
        time.sleep(0.35)  # лимит VK API: 3 запроса/сек

    # --- сохраняем результат ---
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Admins"
    headers = ["region", "group", "screen_name", "user_id", "desc", "vk_url"]
    ws_out.append(headers)
    for r in results:
        ws_out.append([r[h] for h in headers])

    out_path = HERE / "admins.xlsx"
    wb_out.save(out_path)
    print(f"\nГотово: {len(results)} записей → {out_path}")


if __name__ == "__main__":
    main()
