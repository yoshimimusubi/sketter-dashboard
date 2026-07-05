"""
体験レポートのコンテンツ企画用まとめ生成スクリプト

scrape_reports.py が出力した data/reports.jsonl を読み込み、
四コマ漫画・動画・X（Twitter）のネタ出しに使いやすい形に整理する。

出力:
  data/summary_by_facility.md   施設別まとめ（施設ごとのレポート一覧・投稿者・抜粋）
  data/summary_by_author.md     投稿者別まとめ（スケッターごとのレポート一覧）
  data/neta_candidates.csv      ネタ帳（1レポート=1行。企画メモを書き込む列付き）

使い方:
  python build_content_db.py
"""

from __future__ import annotations

import csv
import json
import re
from collections import defaultdict
from pathlib import Path

DATA_DIR = Path(__file__).parent / "data"
JSONL_PATH = DATA_DIR / "reports.jsonl"

# 4コマ・動画・Xのネタになりやすい要素の検出キーワード
NETA_SIGNALS = {
    "感動・涙": ["感動", "涙", "泣", "胸が熱く", "じーん", "ジーン"],
    "笑い・ほっこり": ["笑", "面白", "おもしろ", "ほっこり", "和や", "楽しい", "楽しかった"],
    "初体験・挑戦": ["初めて", "はじめて", "初スケッター", "緊張", "ドキドキ", "挑戦", "不安"],
    "失敗・奮闘": ["失敗", "難し", "大変", "奮闘", "不器用", "うまくいか", "苦戦"],
    "交流・会話": ["お話", "会話", "傾聴", "話しかけ", "昔の話", "思い出話"],
    "特技・レク": ["音楽", "演奏", "歌", "マジック", "将棋", "囲碁", "レク", "工作", "体操", "ダンス"],
    "学び・気づき": ["学び", "気づ", "勉強にな", "発見", "考えさせ", "視点"],
    "世代・意外性": ["高校生", "大学生", "社会人", "80代", "70代", "定年", "親子", "子ども"],
}


def load_reports() -> list[dict]:
    if not JSONL_PATH.exists():
        raise SystemExit(f"{JSONL_PATH} がありません。先に scrape_reports.py を実行してください。")
    reports = []
    with JSONL_PATH.open(encoding="utf-8") as f:
        for line in f:
            if line.strip():
                reports.append(json.loads(line))
    return reports


def excerpt(text: str, length: int = 120) -> str:
    text = re.sub(r"\s+", " ", text or "").strip()
    return text[:length] + ("…" if len(text) > length else "")


def detect_signals(report: dict) -> list[str]:
    text = f"{report.get('title', '')} {report.get('body', '')}"
    return [label for label, kws in NETA_SIGNALS.items() if any(k in text for k in kws)]


def build_summary(reports: list[dict], key: str, url_key: str, out_path: Path, heading: str):
    groups: dict[str, list[dict]] = defaultdict(list)
    for r in reports:
        groups[r.get(key) or "（不明）"].append(r)

    lines = [f"# {heading}", "",
             f"総レポート数: {len(reports)}件 / グループ数: {len(groups)}", ""]
    for name, items in sorted(groups.items(), key=lambda kv: -len(kv[1])):
        items.sort(key=lambda r: r.get("posted_date") or "")
        url = next((i.get(url_key) for i in items if i.get(url_key)), "")
        lines.append(f"## {name}（{len(items)}件）")
        if url:
            lines.append(f"- プロフィール: {url}")
        lines.append("")
        for r in items:
            who = r.get("author") or "投稿者不明"
            where = r.get("facility") or "施設不明"
            date = r.get("posted_date") or "日付不明"
            other = who if key == "facility" else where
            lines.append(f"### [{r.get('title') or '（無題）'}]({r.get('url')})")
            lines.append(f"- {date} / {'投稿者' if key == 'facility' else '施設'}: {other}")
            signals = detect_signals(r)
            if signals:
                lines.append(f"- ネタ要素: {', '.join(signals)}")
            body = excerpt(r.get("body", ""), 200)
            if body:
                lines.append(f"- 抜粋: {body}")
            lines.append("")
    out_path.write_text("\n".join(lines), encoding="utf-8")
    print(f"[done] {out_path}")


def build_neta_csv(reports: list[dict], out_path: Path):
    cols = [
        "report_id", "url", "title", "facility", "author", "posted_date",
        "ネタ要素", "抜粋",
        # ここから企画用の空欄（チームで書き込む）
        "媒体候補(4コマ/動画/X)", "エピソード要約", "オチ・ヤマ場", "セリフ候補",
        "使用可否確認(本人/施設許諾)", "制作ステータス", "メモ",
    ]
    with out_path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in sorted(reports, key=lambda r: r.get("posted_date") or "", reverse=True):
            w.writerow([
                r.get("report_id"), r.get("url"), r.get("title"),
                r.get("facility"), r.get("author"), r.get("posted_date"),
                " / ".join(detect_signals(r)), excerpt(r.get("body", ""), 300),
                "", "", "", "", "", "", "",
            ])
    print(f"[done] {out_path}")


def main():
    reports = load_reports()
    build_summary(reports, "facility", "facility_url",
                  DATA_DIR / "summary_by_facility.md", "施設別 体験レポートまとめ")
    build_summary(reports, "author", "author_url",
                  DATA_DIR / "summary_by_author.md", "投稿者（スケッター）別 体験レポートまとめ")
    build_neta_csv(reports, DATA_DIR / "neta_candidates.csv")


if __name__ == "__main__":
    main()
