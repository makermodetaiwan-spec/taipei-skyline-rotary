#!/usr/bin/env python3
"""
從 台北天際扶輪社通訊錄.xlsx 讀取社員資料，更新 members.html 與 org.html。
照片規則：assets/images/<姓名>.jpg|jpeg|png 存在則用照片，否則用姓名字首當頭像。
社務欄為「社友」或空白者僅出現在 members.html；其餘（幹部職稱）同時出現在 org.html。
"""

from __future__ import annotations

import re
from pathlib import Path

import openpyxl

EXCEL_FILE = "本機資料(不上傳GitHub)/台北天際扶輪社通訊錄.xlsx"
IMAGE_DIR = Path("assets/images")
IMAGE_EXTS = ("jpg", "jpeg", "png")

def clean(val) -> str:
    return "" if val is None else str(val).strip()


def find_photo(name: str) -> str | None:
    for ext in IMAGE_EXTS:
        path = IMAGE_DIR / f"{name}.{ext}"
        if path.exists():
            return path.as_posix()
    return None


def read_members() -> list[dict]:
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb.active
    members = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if len(row) < 7 or not row[3]:  # 姓名為空則跳過
            continue
        seq, duty, nick, name, company, title, industry = row[:7]
        members.append({
            "seq": seq if isinstance(seq, (int, float)) else float("inf"),
            "duty": clean(duty),
            "nick": clean(nick),
            "name": clean(name),
            "company": clean(company),
            "title": clean(title),
            "industry": clean(industry),
        })
    members.sort(key=lambda m: m["seq"])
    return members


def role_badge(m: dict) -> str:
    duty = m["duty"]
    return duty if duty else "社友"


def avatar_html(m: dict) -> str:
    photo = find_photo(m["name"])
    if photo:
        return f'<img class="avatar-photo" src="{photo}" alt="{m["name"]}">'
    initial = m["name"][0] if m["name"] else "?"
    return f'<div class="avatar-initials">{initial}</div>'


def card_html(m: dict, card_class: str) -> str:
    return f'''    <div class="{card_class}">
      <div class="role-badge">{role_badge(m)}</div>
      <div class="person-row">
        {avatar_html(m)}
        <div>
          <div class="person-name">{m["name"]}</div>
          <div class="person-nick">{m["nick"]}</div>
        </div>
      </div>
      <div class="meta-row"><span class="meta-label">公司</span><span class="meta-val">{m["company"]}</span></div>
      <div class="meta-row"><span class="meta-label">職稱</span><span class="meta-val">{m["title"]}</span></div>
      <div class="meta-row"><span class="meta-label">職業類別</span><span class="meta-val">{m["industry"]}</span></div>
    </div>'''


def replace_block(html: str, start: str, end: str, content: str) -> str:
    pattern = re.compile(re.escape(start) + r".*?" + re.escape(end), re.DOTALL)
    return pattern.sub(f"{start}\n{content}\n{end}", html, count=1)


def update_file(filename: str, start: str, end: str, cards: list[str]) -> bool:
    path = Path(filename)
    html = path.read_text(encoding="utf-8")
    updated = replace_block(html, start, end, "\n\n".join(cards))
    if updated == html:
        return False
    path.write_text(updated, encoding="utf-8")
    return True


def main():
    members = read_members()
    print(f"讀取到 {len(members)} 位社員：")
    for m in members:
        print(f"  {m['name']} ({m['nick']}) — {role_badge(m)}")

    officers = [m for m in members if role_badge(m) != "社友"]

    member_cards = [card_html(m, "member-card") for m in members]
    org_cards = [card_html(m, "org-card") for m in officers]

    if update_file("members.html", "<!-- MEMBERS_START -->", "<!-- MEMBERS_END -->", member_cards):
        print("✓ members.html 已更新")
    else:
        print("  members.html 無變更")

    if update_file("org.html", "<!-- ORG_START -->", "<!-- ORG_END -->", org_cards):
        print("✓ org.html 已更新")
    else:
        print("  org.html 無變更")


if __name__ == "__main__":
    main()
