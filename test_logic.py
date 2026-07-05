"""
logic.py の単体テスト

実行方法:
    pip install -r requirements-dev.txt
    pytest -v
"""

from unittest.mock import patch

import pandas as pd
import pytest

from logic import (
    calculate_probability,
    estimate_unit_price,
    extract_spreadsheet_id,
    is_completed,
    load_from_google_sheets,
)


# ---------------------------------------------------------------------------
# extract_spreadsheet_id
# ---------------------------------------------------------------------------
class TestExtractSpreadsheetId:
    def test_full_url(self):
        url = "https://docs.google.com/spreadsheets/d/1AbC-dEfG_hIjK123456/edit#gid=0"
        assert extract_spreadsheet_id(url) == "1AbC-dEfG_hIjK123456"

    def test_url_with_surrounding_whitespace(self):
        url = "  https://docs.google.com/spreadsheets/d/ABCdef123456789/edit  "
        assert extract_spreadsheet_id(url) == "ABCdef123456789"

    def test_bare_id_20_chars_or_more(self):
        bare = "a" * 25
        assert extract_spreadsheet_id(bare) == bare

    def test_bare_id_too_short_returns_none(self):
        # 20文字未満の裸ID・不正入力は認識できない
        assert extract_spreadsheet_id("short-id") is None

    def test_empty_string_returns_none(self):
        assert extract_spreadsheet_id("") is None


# ---------------------------------------------------------------------------
# is_completed
# ---------------------------------------------------------------------------
class TestIsCompleted:
    @pytest.mark.parametrize(
        "phase", ["契約", "契約済み", "契約完了", "受注", "契約手続き中"]
    )
    def test_completed_phrases(self, phase):
        assert is_completed(phase) is True

    @pytest.mark.parametrize("phase", ["商談中", "検討中", "アプローチ", ""])
    def test_not_completed_phrases(self, phase):
        assert is_completed(phase) is False

    def test_non_string_input(self):
        # NaN など文字列以外でも例外を出さない
        assert is_completed(float("nan")) is False
        assert is_completed(None) is False


# ---------------------------------------------------------------------------
# estimate_unit_price
# ---------------------------------------------------------------------------
class TestEstimateUnitPrice:
    def test_high_price_keyword_in_torihikisaki(self):
        assert estimate_unit_price({"取引先名": "○○特別養護老人ホーム"}) == 30_000

    def test_high_price_keyword_hospital(self):
        assert estimate_unit_price({"取引先名": "△△病院"}) == 30_000

    def test_mid_price_keyword(self):
        assert estimate_unit_price({"取引先名": "□□デイサービス"}) == 20_000

    def test_no_keyword_defaults_to_20000(self):
        assert estimate_unit_price({"取引先名": "無関係な会社"}) == 20_000

    def test_falls_back_to_houjin_name_when_torihikisaki_empty(self):
        # 取引先名が空なら法人名を参照する
        row = {"取引先名": "", "法人名": "◎◎クリニック"}
        assert estimate_unit_price(row) == 30_000

    def test_falls_back_when_torihikisaki_is_nan_string(self):
        row = {"取引先名": "nan", "法人名": "特養ホーム"}
        assert estimate_unit_price(row) == 30_000

    def test_works_with_pandas_series(self):
        row = pd.Series({"取引先名": "老健施設"})
        assert estimate_unit_price(row) == 30_000


# ---------------------------------------------------------------------------
# calculate_probability
# ---------------------------------------------------------------------------
class TestCalculateProbability:
    def test_completed_phase_returns_kakutei(self):
        assert calculate_probability({"フェーズ": "契約完了"}) == ("確定", 1.0)

    def test_explicit_kakudo_A(self):
        assert calculate_probability({"契約確度": "A"}) == ("A", 0.8)

    def test_explicit_kakudo_B_lowercase(self):
        assert calculate_probability({"契約確度": "b"}) == ("B", 0.5)

    def test_explicit_kakudo_C_fullwidth(self):
        # 全角Ｃも半角Cに正規化される
        assert calculate_probability({"契約確度": "Ｃ"}) == ("C", 0.2)

    def test_kakudo_with_whitespace(self):
        assert calculate_probability({"契約確度": "  A  "}) == ("A", 0.8)

    def test_nan_kakudo_falls_through_to_keyword(self):
        row = {"契約確度": float("nan"), "現状": "稟議承認を取得済み"}
        assert calculate_probability(row) == ("A", 0.8)

    def test_keyword_based_A(self):
        assert calculate_probability({"フォロー状況": "契約書を送付"}) == ("A", 0.8)

    def test_keyword_based_B(self):
        assert calculate_probability({"現状": "導入準備を進めている"}) == ("B", 0.5)

    def test_keyword_based_C(self):
        assert calculate_probability({"ご意向": "前向きに検討"}) == ("C", 0.2)

    def test_no_match_returns_sonota(self):
        assert calculate_probability({"フェーズ": "初回接触"}) == ("その他", 0.0)

    def test_completed_takes_priority_over_kakudo(self):
        # 完了フェーズは契約確度より優先される
        row = {"フェーズ": "受注", "契約確度": "C"}
        assert calculate_probability(row) == ("確定", 1.0)

    def test_works_with_pandas_series(self):
        row = pd.Series({"フェーズ": "商談", "契約確度": "A"})
        assert calculate_probability(row) == ("A", 0.8)


# ---------------------------------------------------------------------------
# load_from_google_sheets（ネットワークはモック化）
# ---------------------------------------------------------------------------
class TestLoadFromGoogleSheets:
    def test_invalid_url_raises_value_error(self):
        with pytest.raises(ValueError):
            load_from_google_sheets("not-a-valid-url")

    def test_valid_url_builds_export_request(self):
        url = "https://docs.google.com/spreadsheets/d/ABCdef123456789/edit"
        csv_body = "法人名,フェーズ\nテスト法人,契約\n"

        class FakeResp:
            text = csv_body

            def raise_for_status(self):
                pass

        with patch("requests.get", return_value=FakeResp()) as mock_get:
            df = load_from_google_sheets(url)

        # 正しいスプレッドシートIDでエクスポートURLが組み立てられている
        called_url = mock_get.call_args[0][0]
        assert "ABCdef123456789/gviz/tq?tqx=out:csv" in called_url
        # CSV が DataFrame に読み込めている
        assert list(df.columns) == ["法人名", "フェーズ"]
        assert df.iloc[0]["法人名"] == "テスト法人"

    def test_sheet_name_appended_to_url(self):
        url = "https://docs.google.com/spreadsheets/d/ABCdef123456789/edit"

        class FakeResp:
            text = "a,b\n1,2\n"

            def raise_for_status(self):
                pass

        with patch("requests.get", return_value=FakeResp()) as mock_get:
            load_from_google_sheets(url, sheet_name="シート2")

        assert "sheet=シート2" in mock_get.call_args[0][0]
