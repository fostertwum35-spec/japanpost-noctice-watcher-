"""日本郵便「海外に送る」ページの「重要なお知らせ」を監視し、変化があれば Teams に通知する。

- お知らせ一覧（リンクの文字と URL）の追加・削除を検知
- 各お知らせのリンク先ページ本文の変化も検知（タイトルが同じまま中身が更新されるケース対策）
- 前回の内容は state.json に保存（GitHub Actions がリポジトリにコミットして持ち越す）

環境変数:
  TEAMS_WEBHOOK_URL  Teams「ワークフロー」で発行した Webhook URL（未設定なら通知せず標準出力のみ）
  DRY_RUN=1          通知を送らず内容を表示するだけ
"""

from __future__ import annotations

import difflib
import hashlib
import json
import os
import re
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import urljoin, urldefrag

import requests
from bs4 import BeautifulSoup

PAGE_URL = "https://www.post.japanpost.jp/service/send/oversea/"
SECTION_HEADING = "重要なお知らせ"

# リンク先の本文まで監視しないお知らせ（リンク文字に含まれる語で判定）
DEEP_WATCH_EXCLUDE = ["一覧を見る", "国・地域別差出可否"]

STATE_FILE = Path(__file__).with_name("state.json")
JST = timezone(timedelta(hours=9))
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; notice-watcher/1.0)"}
TIMEOUT = 30
MAX_DIFF_LINES = 15


def fetch(url: str) -> requests.Response:
    r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
    r.raise_for_status()
    return r


def normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def find_notice_section(soup: BeautifulSoup):
    """「重要なお知らせ」の見出しを探し、リンクを含む一番近い囲み要素を返す。"""
    for node in soup.find_all(string=re.compile(SECTION_HEADING)):
        el = node.parent
        # 見出し自体がリンクの中にある場合（パンくず等）は除外
        if el.find_parent("a") is not None or el.name == "a":
            continue
        container = el
        for _ in range(6):
            if container.find_all("a", href=True):
                return container
            if container.parent is None:
                break
            container = container.parent
    return None


def extract_notices(html: bytes) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    section = find_notice_section(soup)
    if section is None:
        return []
    notices, seen = [], set()
    for a in section.find_all("a", href=True):
        title = normalize(a.get_text(" "))
        if not title:
            continue
        url = urldefrag(urljoin(PAGE_URL, a["href"]))[0]
        if url in seen:
            continue
        seen.add(url)
        notices.append({"title": title, "url": url})
    return notices


def page_body_text(resp: requests.Response) -> str:
    """リンク先ページの本文テキスト（ヘッダー・フッター・メニューは除く）。"""
    ctype = resp.headers.get("Content-Type", "")
    if "html" not in ctype:
        # PDF など: 中身のハッシュで比較
        return "[binary] sha256=" + hashlib.sha256(resp.content).hexdigest()
    soup = BeautifulSoup(resp.content, "html.parser")
    for tag in soup(["script", "style", "noscript", "header", "footer", "nav", "form"]):
        tag.decompose()
    main = (
        soup.find("main")
        or soup.find(id="contents")
        or soup.find(id="main")
        or soup.find("article")
        or soup.body
        or soup
    )
    lines = [normalize(t) for t in main.get_text("\n").splitlines()]
    return "\n".join(line for line in lines if line)


def deep_watched(notice: dict) -> bool:
    return not any(word in notice["title"] for word in DEEP_WATCH_EXCLUDE)


def diff_summary(old: str, new: str) -> list[str]:
    out = []
    for line in difflib.unified_diff(old.splitlines(), new.splitlines(), lineterm="", n=0):
        if line.startswith(("---", "+++", "@@")):
            continue
        if line.startswith("+"):
            out.append("＋ " + line[1:])
        elif line.startswith("-"):
            out.append("－ " + line[1:])
    if len(out) > MAX_DIFF_LINES:
        out = out[:MAX_DIFF_LINES] + [f"…ほか {len(out) - MAX_DIFF_LINES} 行"]
    return out


def load_state() -> dict:
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    return {}


def save_state(state: dict) -> None:
    STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def post_teams(title: str, blocks: list[dict]) -> None:
    body = [
        {"type": "TextBlock", "text": title, "weight": "Bolder", "size": "Medium", "wrap": True},
        *blocks,
        {
            "type": "TextBlock",
            "text": f"確認日時: {datetime.now(JST):%Y-%m-%d %H:%M} (JST)",
            "isSubtle": True,
            "size": "Small",
            "wrap": True,
        },
    ]
    card = {
        "type": "message",
        "attachments": [
            {
                "contentType": "application/vnd.microsoft.card.adaptive",
                "content": {
                    "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                    "type": "AdaptiveCard",
                    "version": "1.4",
                    "body": body,
                    "actions": [
                        {"type": "Action.OpenUrl", "title": "「海外に送る」ページを開く", "url": PAGE_URL}
                    ],
                },
            }
        ],
    }
    webhook = os.environ.get("TEAMS_WEBHOOK_URL", "").strip()
    if os.environ.get("DRY_RUN") == "1" or not webhook:
        print("---- Teams 通知（送信なし）----")
        print(json.dumps(card, ensure_ascii=False, indent=2))
        return
    r = requests.post(webhook, json=card, timeout=TIMEOUT)
    r.raise_for_status()
    print(f"Teams に通知しました (HTTP {r.status_code})")


def text_block(text: str, **kw) -> dict:
    return {"type": "TextBlock", "text": text, "wrap": True, **kw}


def main() -> int:
    state = load_state()
    first_run = not state

    notices = extract_notices(fetch(PAGE_URL).content)

    # 枠が見つからない＝ページの作りが変わった可能性。1回だけ警告する。
    if not notices:
        print("「重要なお知らせ」の枠が見つかりませんでした。")
        if not state.get("section_missing_alerted"):
            post_teams(
                "⚠ 日本郵便の「重要なお知らせ」を読み取れませんでした",
                [text_block("ページのデザインが変わった可能性があります。監視プログラムの修正が必要です。")],
            )
            state["section_missing_alerted"] = True
            save_state(state)
        return 0
    state.pop("section_missing_alerted", None)

    old_notices = {n["url"]: n for n in state.get("notices", [])}
    new_notices = {n["url"]: n for n in notices}
    old_pages: dict = state.get("pages", {})
    new_pages: dict = {}

    added = [n for u, n in new_notices.items() if u not in old_notices]
    removed = [n for u, n in old_notices.items() if u not in new_notices]
    renamed = [
        (old_notices[u], n)
        for u, n in new_notices.items()
        if u in old_notices and old_notices[u]["title"] != n["title"]
    ]
    page_changes = []
    errors = []

    for n in notices:
        if not deep_watched(n):
            continue
        try:
            text = page_body_text(fetch(n["url"]))
        except requests.RequestException as e:
            errors.append(f"{n['title']}: {e}")
            if n["url"] in old_pages:  # 取得失敗時は前回の内容を保持
                new_pages[n["url"]] = old_pages[n["url"]]
            continue
        new_pages[n["url"]] = text
        old_text = old_pages.get(n["url"])
        if old_text is not None and old_text != text:
            page_changes.append((n, diff_summary(old_text, text)))

    state["notices"] = notices
    state["pages"] = new_pages

    if first_run:
        post_teams(
            "日本郵便「重要なお知らせ」の監視を開始しました",
            [text_block("現在のお知らせ:")]
            + [text_block(f"・[{n['title']}]({n['url']})") for n in notices],
        )
        save_state(state)
        return 0

    blocks: list[dict] = []
    if added:
        blocks.append(text_block("🆕 新しいお知らせ", weight="Bolder"))
        blocks += [text_block(f"・[{n['title']}]({n['url']})") for n in added]
    if renamed:
        blocks.append(text_block("✏ タイトルが変わったお知らせ", weight="Bolder"))
        blocks += [text_block(f"・{o['title']}\n\n→ [{n['title']}]({n['url']})") for o, n in renamed]
    if page_changes:
        blocks.append(text_block("📄 内容が更新されたお知らせ", weight="Bolder"))
        for n, lines in page_changes:
            blocks.append(text_block(f"・[{n['title']}]({n['url']})"))
            if lines:
                blocks.append(text_block("\n\n".join(lines), size="Small"))
    if removed:
        blocks.append(text_block("🗑 掲載が終わったお知らせ", weight="Bolder"))
        blocks += [text_block(f"・{n['title']}") for n in removed]

    if blocks:
        post_teams("日本郵便「海外に送る」の重要なお知らせが更新されました", blocks)
    else:
        print("変更はありませんでした。")
    for e in errors:
        print("取得エラー:", e, file=sys.stderr)

    save_state(state)
    return 0


if __name__ == "__main__":
    sys.exit(main())
