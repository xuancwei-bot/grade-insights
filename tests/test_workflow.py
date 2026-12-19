from pathlib import Path

from streamlit.testing.v1 import AppTest

from workflow import ReviewState, review_token, workbook_digest

APP = Path(__file__).resolve().parents[1] / "app.py"


def click(app, label):
    return next(b for b in app.button if b.label == label).click().run()


def downloads(app, label):
    return [b for b in app.get("download_button") if b.label == label]


def test_production_default_uses_real_upload_without_fixture_or_llm(monkeypatch):
    monkeypatch.delenv("GRADE_ENABLE_FIXTURES", raising=False)
    monkeypatch.setenv("LLM_API_KEY", "inert-api-key")
    app = AppTest.from_file(APP, default_timeout=35).run()
    assert not app.exception and len(app.get("file_uploader")) == 1
    assert not app.radio and not app.metric and not app.tabs
    assert not downloads(app, "下载分析报告")
    assert not any(b.label == "用已配置的大模型辅助评语" for b in app.button)
    assert downloads(app, "下载空白 Excel 模板")


def test_review_requires_clean_records_and_valid_order():
    assert ReviewState(20, 0, 1).can_release  # Nonblocking data reminder.
    assert not ReviewState(0, 0, 0).can_release
    assert not ReviewState(20, 1, 0).can_release
    assert not ReviewState(20, 0, 0, True).can_release


def test_review_token_changes_for_file_or_criteria():
    one = workbook_digest(b"first")
    two = workbook_digest(b"second")
    assert one != two
    token = review_token("upload", "a.xlsx", one, (.6, .65, .1, .2), ("月考", "期中"))
    assert token != review_token("upload", "a.xlsx", two, (.6, .65, .1, .2), ("月考", "期中"))
    assert token != review_token("upload", "a.xlsx", one, (.61, .65, .1, .2), ("月考", "期中"))
    assert token != review_token("upload", "a.xlsx", one, (.6, .65, .1, .2), ("期中", "月考"))


def test_blocked_workbook_issue_export_review_and_reset(monkeypatch):
    monkeypatch.setenv("GRADE_ENABLE_FIXTURES", "1")
    monkeypatch.delenv("LLM_API_KEY", raising=False)
    app = AppTest.from_file(APP, default_timeout=35).run()
    app.radio[0].set_value("异常演示").run()
    assert not app.exception and app.warning
    assert downloads(app, "导出问题行清单")
    assert not downloads(app, "下载分析报告")
    assert not any(b.label == "确认复核并生成报告" for b in app.button)

    app.radio[0].set_value("修正后演示").run()
    assert not app.exception and not app.warning
    assert not downloads(app, "下载分析报告")
    click(app, "确认复核并生成报告")
    assert not app.exception and downloads(app, "下载分析报告")
    app.slider[0].set_value(61).run()
    assert not app.exception and not downloads(app, "下载分析报告")
    app.text_input(key="batch_order_text").set_value("不存在的批次").run()
    assert not app.exception and not any(b.label == "确认复核并生成报告" for b in app.button)
    click(app, "清空本次工作区")
    assert not app.exception and len(app.get("file_uploader")) == 1
    assert not app.metric and not downloads(app, "下载分析报告")
