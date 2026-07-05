"""
ダッシュボードの純粋ロジック（Streamlit 非依存）

app.py から import して利用する。UI（Streamlit）に依存しないため、
単体テストが可能なようにこのモジュールへ切り出している。
"""

import io
import re
from datetime import datetime

import pandas as pd

# ---------------------------------------------------------------------------
# 定数
# ---------------------------------------------------------------------------
HIGH_PRICE_KEYWORDS = ["特別養護老人ホーム", "特養", "病院", "クリニック", "有料老人ホーム", "老人保健施設", "老健"]
MID_PRICE_KEYWORDS = ["デイサービス", "デイ", "ケアハウス"]
COMPLETED_PHASES = ["契約", "契約済み", "契約完了", "受注"]


def extract_spreadsheet_id(url: str) -> str | None:
    """Google スプレッドシートの URL または ID 文字列から ID を抽出する。"""
    patterns = [r"/spreadsheets/d/([a-zA-Z0-9-_]+)", r"^([a-zA-Z0-9-_]{20,})$"]
    for pat in patterns:
        m = re.search(pat, url.strip())
        if m:
            return m.group(1)
    return None


def load_from_google_sheets(url: str, sheet_name: str = "") -> pd.DataFrame:
    """Google スプレッドシートを CSV エクスポート経由で読み込む。"""
    sid = extract_spreadsheet_id(url)
    if not sid:
        raise ValueError("URLを正しく認識できませんでした。")
    export_url = f"https://docs.google.com/spreadsheets/d/{sid}/gviz/tq?tqx=out:csv"
    if sheet_name:
        export_url += f"&sheet={sheet_name}"
    # スプレッドシート側のキャッシュを回避して常に最新データを取得する
    export_url += f"&_={int(datetime.now().timestamp())}"
    import requests

    resp = requests.get(export_url)
    resp.raise_for_status()
    return pd.read_csv(io.StringIO(resp.text))


def estimate_unit_price(row) -> int:
    """取引先名／法人名のキーワードから想定単価を推定する。"""
    name = str(row.get("取引先名", ""))
    if not name or name == "nan":
        name = str(row.get("法人名", ""))
    for kw in HIGH_PRICE_KEYWORDS:
        if kw in name:
            return 30_000
    for kw in MID_PRICE_KEYWORDS:
        if kw in name:
            return 20_000
    return 20_000


def is_completed(phase: str) -> bool:
    """フェーズ文字列が「契約済み等の完了状態」を示すか判定する。"""
    return any(cp in str(phase) for cp in COMPLETED_PHASES)


def calculate_probability(row) -> tuple:
    """案件行から ABC ヨミランクと見込み率を算出する。"""
    if is_completed(str(row.get("フェーズ", ""))):
        return "確定", 1.0

    kakudo_raw = row.get("契約確度", "")
    kakudo_col = "" if pd.isna(kakudo_raw) else str(kakudo_raw).strip().upper()
    kakudo_col = kakudo_col.translate(str.maketrans('ＡＢＣ', 'ABC'))
    if kakudo_col == "A":
        return "A", 0.8
    if kakudo_col == "B":
        return "B", 0.5
    if kakudo_col == "C":
        return "C", 0.2

    text = f"{row.get('フェーズ','')} {row.get('現状','')} {row.get('フォロー状況','')} {row.get('ご意向','')}"
    if any(k in text for k in ["稟議承認", "契約日", "開始日", "契約書", "最終段階", "理事長", "決裁"]):
        return "A", 0.8
    if any(k in text for k in ["導入準備", "合意", "稟議を上げる", "契約意思", "会議", "検討予定"]):
        return "B", 0.5
    if any(k in text for k in ["前向き", "導入前提", "相談"]):
        return "C", 0.2

    return "その他", 0.0
