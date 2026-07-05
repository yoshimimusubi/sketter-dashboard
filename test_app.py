"""
app.py のスモークテスト

Streamlit の AppTest を使い、アプリがエラーなく起動することを検証する。
（データ未入力時は案内メッセージを出して st.stop() するのが期待挙動）
"""

from streamlit.testing.v1 import AppTest


def test_app_boots_without_exception():
    at = AppTest.from_file("app.py", default_timeout=30).run()
    # スクリプト実行中に未処理の例外が発生していないこと
    assert not at.exception


def test_app_shows_guidance_when_no_data():
    at = AppTest.from_file("app.py", default_timeout=30).run()
    # データ未入力時は入力を促す info メッセージが表示される
    messages = [i.value for i in at.info]
    assert any("スプレッドシート" in m for m in messages)
