"""
スケッター（sketter.jp）体験レポート収集スクリプト

サイト上の体験レポート（https://www.sketter.jp/reports/{id}）を全件収集し、
「どこの施設か」「誰が書いたか」を含む構造化データとして保存する。

処理の流れ:
  1. 一覧ページ（/reports?page=N）をたどってレポートIDを発見
     （--scan-range で ID 総当たりによる発見も可能）
  2. 各レポートページの生HTMLを data/raw_html/{id}.html に保存（再実行時はスキップ＝再開可能）
  3. HTMLをパースして data/reports.jsonl / data/reports.csv に出力

使い方:
  pip install -r requirements.txt
  python scrape_reports.py                        # 一覧ページから発見して全件収集
  python scrape_reports.py --scan-range 1 13500   # ID総当たりで発見（一覧が辿れない場合）
  python scrape_reports.py --limit 20             # 動作確認用に20件だけ
  python scrape_reports.py --engine playwright    # requestsがブロックされる場合はブラウザで取得
  python scrape_reports.py --parse-only           # 保存済みHTMLの再パースのみ（通信なし）

注意:
  - サーバー負荷をかけないよう既定で1リクエスト約2秒の間隔を空ける
  - robots.txt を確認し、禁止されているパスは収集しない
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import time
import urllib.robotparser
from dataclasses import dataclass, asdict, field
from pathlib import Path

import requests
from bs4 import BeautifulSoup

BASE = "https://www.sketter.jp"
DATA_DIR = Path(__file__).parent / "data"
RAW_DIR = DATA_DIR / "raw_html"
JSONL_PATH = DATA_DIR / "reports.jsonl"
CSV_PATH = DATA_DIR / "reports.csv"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "ja,en-US;q=0.7,en;q=0.3",
}

CSV_COLUMNS = [
    "report_id", "url", "title", "author", "author_url",
    "facility", "facility_url", "event_title", "event_url",
    "posted_date", "body", "image_count",
]


@dataclass
class Report:
    report_id: int
    url: str
    title: str = ""
    author: str = ""          # 誰が書いたか（スケッター名）
    author_url: str = ""
    facility: str = ""        # どこの施設の体験か
    facility_url: str = ""
    event_title: str = ""     # 紐づくお手伝い（募集）のタイトル
    event_url: str = ""
    posted_date: str = ""
    body: str = ""
    image_count: int = 0
    raw_links: dict = field(default_factory=dict)  # パース調整用の全リンク情報


# ---------------------------------------------------------------------------
# 取得エンジン
# ---------------------------------------------------------------------------

class RequestsEngine:
    def __init__(self, delay: float):
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self.delay = delay

    def get(self, url: str) -> tuple[int, str]:
        time.sleep(self.delay)
        resp = self.session.get(url, timeout=30)
        return resp.status_code, resp.text

    def close(self):
        self.session.close()


class PlaywrightEngine:
    """requests がボット対策で 403 になる場合のフォールバック。実ブラウザで取得する。"""

    def __init__(self, delay: float):
        from playwright.sync_api import sync_playwright
        self.delay = delay
        self._pw = sync_playwright().start()
        self._browser = self._pw.chromium.launch(headless=True)
        self._page = self._browser.new_page(user_agent=HEADERS["User-Agent"])

    def get(self, url: str) -> tuple[int, str]:
        time.sleep(self.delay)
        resp = self._page.goto(url, wait_until="networkidle", timeout=60000)
        status = resp.status if resp else 0
        return status, self._page.content()

    def close(self):
        self._browser.close()
        self._pw.stop()


# ---------------------------------------------------------------------------
# robots.txt
# ---------------------------------------------------------------------------

def check_robots(engine) -> urllib.robotparser.RobotFileParser:
    rp = urllib.robotparser.RobotFileParser()
    try:
        status, text = engine.get(f"{BASE}/robots.txt")
        if status == 200:
            rp.parse(text.splitlines())
        else:
            rp.parse([])  # robots.txt が無ければ全許可扱い
    except Exception as e:
        print(f"[warn] robots.txt を取得できませんでした（続行）: {e}")
        rp.parse([])
    return rp


# ---------------------------------------------------------------------------
# レポートIDの発見
# ---------------------------------------------------------------------------

REPORT_LINK_RE = re.compile(r"/reports/(\d+)")


def discover_from_listing(engine, max_pages: int = 2000) -> set[int]:
    """一覧ページ /reports のページネーションをたどってレポートIDを集める。"""
    ids: set[int] = set()
    for page in range(1, max_pages + 1):
        url = f"{BASE}/reports" if page == 1 else f"{BASE}/reports?page={page}"
        try:
            status, html = engine.get(url)
        except Exception as e:
            print(f"[warn] 一覧ページ取得失敗 page={page}: {e}")
            break
        if status != 200:
            print(f"[info] 一覧ページ page={page} が status={status}。ここで終了。")
            break
        found = {int(m) for m in REPORT_LINK_RE.findall(html)}
        new = found - ids
        print(f"[list] page={page}: {len(found)}件発見（新規 {len(new)}件）")
        if not new:
            break  # 新規が出なくなったら最終ページとみなす
        ids |= new
    return ids


def discover_from_scan(start: int, end: int) -> set[int]:
    return set(range(start, end + 1))


# ---------------------------------------------------------------------------
# パース
# ---------------------------------------------------------------------------

def parse_report_html(report_id: int, html: str) -> Report:
    """レポート詳細ページのHTMLから情報を抽出する。

    サイトのDOM構造が変わっても調整しやすいよう、
    (1) meta/JSON-LD などの汎用情報 (2) リンクパターン の2段構えで抽出し、
    生のリンク情報も raw_links に保持する。
    """
    soup = BeautifulSoup(html, "lxml")
    r = Report(report_id=report_id, url=f"{BASE}/reports/{report_id}")

    # --- タイトル ---
    og_title = soup.find("meta", property="og:title")
    if og_title and og_title.get("content"):
        r.title = re.sub(r"\s*[|｜].*$", "", og_title["content"]).strip()
    if not r.title:
        h1 = soup.find("h1")
        if h1:
            r.title = h1.get_text(strip=True)

    # --- JSON-LD（あれば日付や著者が取れる） ---
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
        except (json.JSONDecodeError, TypeError):
            continue
        items = data if isinstance(data, list) else [data]
        for item in items:
            if not isinstance(item, dict):
                continue
            if not r.posted_date:
                r.posted_date = item.get("datePublished", "") or item.get("dateCreated", "")
            author = item.get("author")
            if author and not r.author:
                r.author = author.get("name", "") if isinstance(author, dict) else str(author)

    # --- リンクパターンから 施設 / スケッター / お手伝い を推定 ---
    link_map: dict[str, list[dict]] = {"skets": [], "organizations": [], "users": [], "events": []}
    for a in soup.find_all("a", href=True):
        href = a["href"]
        text = a.get_text(strip=True)
        for key, pat in [
            ("skets", r"/skets/\d+"),          # スケッター（書いた人）プロフィール
            ("organizations", r"/(?:organizations|facilities|orgs)/\d+"),  # 施設・法人
            ("users", r"/users/\d+"),
            ("events", r"/events/\d+"),        # 紐づくお手伝い募集
        ]:
            if re.search(pat, href):
                link_map[key].append({"href": href, "text": text})
    r.raw_links = {k: v for k, v in link_map.items() if v}

    def first_with_text(entries: list[dict]) -> dict | None:
        for e in entries:
            if e["text"]:
                return e
        return entries[0] if entries else None

    sket = first_with_text(link_map["skets"])
    if sket:
        if not r.author:
            r.author = sket["text"]
        r.author_url = requests.compat.urljoin(BASE, sket["href"])

    org = first_with_text(link_map["organizations"]) or first_with_text(link_map["users"])
    if org:
        r.facility = org["text"]
        r.facility_url = requests.compat.urljoin(BASE, org["href"])

    ev = first_with_text(link_map["events"])
    if ev:
        r.event_title = ev["text"]
        r.event_url = requests.compat.urljoin(BASE, ev["href"])

    # --- 本文 ---
    # 候補: article タグ、本文らしいクラス名、最長のテキストブロック
    body = ""
    article = soup.find("article")
    if article:
        body = article.get_text("\n", strip=True)
    if not body:
        candidates = soup.find_all(["div", "section", "p"], class_=re.compile(
            r"(report|body|content|description|text)", re.I))
        if candidates:
            body = max((c.get_text("\n", strip=True) for c in candidates), key=len, default="")
    if not body:
        og_desc = soup.find("meta", property="og:description")
        if og_desc and og_desc.get("content"):
            body = og_desc["content"].strip()
    r.body = body

    # --- 日付（テキスト中の日付表記をフォールバックで拾う） ---
    if not r.posted_date:
        m = re.search(r"(20\d{2})[年/.\-](\d{1,2})[月/.\-](\d{1,2})", soup.get_text())
        if m:
            r.posted_date = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"

    # --- 画像数（4コマ・動画素材の当たりを付ける用） ---
    r.image_count = len([
        img for img in soup.find_all("img", src=True)
        if not re.search(r"(logo|icon|avatar|banner)", img["src"], re.I)
    ])

    return r


# ---------------------------------------------------------------------------
# メイン
# ---------------------------------------------------------------------------

def save_outputs(reports: list[Report]):
    reports.sort(key=lambda r: r.report_id)
    with JSONL_PATH.open("w", encoding="utf-8") as f:
        for r in reports:
            f.write(json.dumps(asdict(r), ensure_ascii=False) + "\n")
    with CSV_PATH.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=CSV_COLUMNS, extrasaction="ignore")
        w.writeheader()
        for r in reports:
            row = asdict(r)
            row["body"] = row["body"][:5000]  # Excel対策で本文は5000字まで（全文はjsonl）
            w.writerow(row)
    print(f"[done] {len(reports)}件を書き出しました → {JSONL_PATH} / {CSV_PATH}")


def main():
    ap = argparse.ArgumentParser(description="スケッター体験レポート収集")
    ap.add_argument("--delay", type=float, default=2.0, help="リクエスト間隔（秒）")
    ap.add_argument("--limit", type=int, default=0, help="収集件数の上限（0=無制限）")
    ap.add_argument("--scan-range", nargs=2, type=int, metavar=("START", "END"),
                    help="一覧の代わりにID総当たりで発見する")
    ap.add_argument("--engine", choices=["requests", "playwright"], default="requests")
    ap.add_argument("--parse-only", action="store_true",
                    help="保存済みraw_htmlの再パースのみ行う（通信しない）")
    args = ap.parse_args()

    RAW_DIR.mkdir(parents=True, exist_ok=True)

    if args.parse_only:
        reports = []
        for p in sorted(RAW_DIR.glob("*.html"), key=lambda p: int(p.stem)):
            reports.append(parse_report_html(int(p.stem), p.read_text(encoding="utf-8")))
        save_outputs(reports)
        return

    engine = (PlaywrightEngine(args.delay) if args.engine == "playwright"
              else RequestsEngine(args.delay))
    try:
        rp = check_robots(engine)
        if not rp.can_fetch(HEADERS["User-Agent"], f"{BASE}/reports/1"):
            print("[abort] robots.txt が /reports の取得を禁止しています。中止します。")
            sys.exit(1)

        if args.scan_range:
            ids = discover_from_scan(args.scan_range[0], args.scan_range[1])
        else:
            ids = discover_from_listing(engine)
            if not ids:
                print("[warn] 一覧から発見できませんでした。--scan-range 1 13500 を試してください。")
                sys.exit(1)

        print(f"[info] 対象 {len(ids)}件")
        target_ids = sorted(ids)
        if args.limit:
            target_ids = target_ids[: args.limit]

        fetched = 0
        for rid in target_ids:
            raw_path = RAW_DIR / f"{rid}.html"
            if raw_path.exists():
                continue  # 再開: 取得済みはスキップ
            try:
                status, html = engine.get(f"{BASE}/reports/{rid}")
            except Exception as e:
                print(f"[warn] id={rid} 取得失敗: {e}")
                continue
            if status == 200:
                raw_path.write_text(html, encoding="utf-8")
                fetched += 1
                if fetched % 50 == 0:
                    print(f"[fetch] {fetched}件取得済み...")
            elif status == 404:
                pass  # 欠番（スキャン時は多発するので黙ってスキップ）
            else:
                print(f"[warn] id={rid} status={status}")
        print(f"[info] 新規取得 {fetched}件")

        reports = []
        for p in sorted(RAW_DIR.glob("*.html"), key=lambda p: int(p.stem)):
            reports.append(parse_report_html(int(p.stem), p.read_text(encoding="utf-8")))
        save_outputs(reports)
    finally:
        engine.close()


if __name__ == "__main__":
    main()
