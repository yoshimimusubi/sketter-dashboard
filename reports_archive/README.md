# スケッター体験レポート アーカイブ

スケッター（https://www.sketter.jp）に投稿されている**体験レポート全件**を収集し、
「どこの施設の体験か」「誰が書いたか」を整理して格納するためのツール一式。

収集したデータは、四コマ漫画・動画・X（Twitter）投稿などのコンテンツ企画の元ネタとして使う想定。

## 構成

```
reports_archive/
├── scrape_reports.py       # 収集スクリプト（一覧巡回 → raw HTML保存 → パース）
├── build_content_db.py     # 施設別/投稿者別まとめ・ネタ帳の生成
├── requirements.txt
└── data/
    ├── seed_report_urls.csv    # 検索で判明済みのレポートURL（動作確認用シード）
    ├── raw_html/               # 取得した生HTML（再パース可能なように保存）
    ├── reports.jsonl           # 構造化データ全件（本文全文入り）
    ├── reports.csv             # Excel/スプレッドシートで開ける一覧
    ├── summary_by_facility.md  # 施設別まとめ
    ├── summary_by_author.md    # 投稿者（スケッター）別まとめ
    └── neta_candidates.csv     # ネタ帳（企画メモ書き込み用の列付き）
```

## 使い方

```bash
pip install -r requirements.txt

# 1. 全件収集（一覧ページから発見。約2秒/リクエストの丁寧なペース）
python scrape_reports.py

#    一覧が辿れない場合はID総当たり（2026年7月時点で最大ID約13,000）
python scrape_reports.py --scan-range 1 13500

#    requestsがボット対策でブロックされる場合はブラウザ経由
pip install playwright && playwright install chromium
python scrape_reports.py --engine playwright

# 2. まとめ・ネタ帳を生成
python build_content_db.py
```

- 取得済みHTMLは `data/raw_html/` に残るため、**中断しても再実行すれば続きから**収集される
- パースロジックを直した後は `python scrape_reports.py --parse-only` で通信なしに再パースできる

## 各レポートから抽出する項目

| 項目 | 内容 |
|---|---|
| title | レポートのタイトル |
| author / author_url | 書いた人（スケッター名）とプロフィールURL |
| facility / facility_url | 体験した施設・法人名とページURL |
| event_title / event_url | 紐づくお手伝い募集 |
| posted_date | 投稿日 |
| body | 本文全文 |
| image_count | 掲載画像数（素材の当たり付け用） |

## コンテンツ企画での使い方

`data/neta_candidates.csv` が企画のワークシート。1レポート=1行で、本文キーワードから
自動判定した「ネタ要素」（感動・涙 / 笑い・ほっこり / 初体験・挑戦 / 失敗・奮闘 など）が
入っているので、媒体（4コマ/動画/X）ごとに向いているエピソードを絞り込める。

右側の空欄列（媒体候補・エピソード要約・オチ・セリフ候補・**使用可否確認**・制作ステータス・メモ）
はスプレッドシートに取り込んでチームで記入する想定。

> **注意（権利・プライバシー）**: 体験レポートは投稿者の著作物であり、施設名・個人名を含む。
> 4コマ・動画・X等で二次利用する際は、スケッター運営（プラスロボ社）および投稿者・施設の
> 許諾を確認すること。`neta_candidates.csv` の「使用可否確認」列で管理する。

## 実行環境について（重要）

Claude Code のリモート実行環境では、ネットワークポリシーにより `sketter.jp` への
アクセスが遮断されているため、**このリポジトリ上では収集を実行できない**。
以下のいずれかで実行する:

1. **手元のPCで実行**（推奨・確実）: 上記の手順をそのまま実行
2. Claude Code Web の環境設定 → ネットワークアクセスで `www.sketter.jp` を許可してから
   Claude にセッション内で実行させる

実行後、`data/` 以下の生成物をコミットすればアーカイブ完了。
