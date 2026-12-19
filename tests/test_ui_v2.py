import json
from io import BytesIO
from pathlib import Path

from streamlit.testing.v1 import AppTest

from llm_comment import GENERATION_LLM, GENERATION_TEMPLATE, generate_comment

ROOT = Path(__file__).resolve().parents[1]


def test_cannot_call_model_without_key_or_opt_in(monkeypatch):
    def unexpected(*args, **kwargs):
        raise AssertionError("network should not be touched")

    monkeypatch.setattr("llm_comment.build_opener", unexpected)
    monkeypatch.delenv("LLM_API_KEY", raising=False)
    assert generate_comment("真实模板。", {"rank": 2}, use_llm=True) == ("真实模板。", GENERATION_TEMPLATE)
    monkeypatch.setenv("LLM_API_KEY", "unit-test-key")
    assert generate_comment("真实模板。", {"rank": 2}) == ("真实模板。", GENERATION_TEMPLATE)


def test_model_selects_framing_from_only_anonymous_numeric_facts(monkeypatch):
    monkeypatch.setenv("LLM_API_KEY", "unit-test-key")
    monkeypatch.setenv("LLM_BASE_URL", "https://model.example.invalid/v1")
    monkeypatch.setenv("LLM_MODEL", "test-model")
    captured = []

    class Reply:
        def __enter__(self): return self
        def __exit__(self, *exc): return False
        def read(self, n): return b'{"choices":[{"message":{"content":"summary"}}]}'

    class Opener:
        def open(self, request, timeout):
            captured.append(request)
            assert timeout == 8
            return Reply()

    monkeypatch.setattr("llm_comment.build_opener", lambda *handlers: Opener())
    comment, source = generate_comment("第2名。", {"rank": 2, "subject": "私人科目", "student_id": "DEMO1",
                                             "batch_count": float("nan")}, use_llm=True)
    assert (comment, source) == ("学情概况：第2名。", GENERATION_LLM)
    assert captured[0].full_url == "https://model.example.invalid/v1/chat/completions"
    body = json.loads(captured[0].data)
    assert body["model"] == "test-model"
    assert json.loads(body["messages"][1]["content"]) == {"rank": 2}
    assert "DEMO1" not in captured[0].data.decode() and "私人科目" not in captured[0].data.decode()


def test_unreliable_model_answer_and_network_failure_fall_back(monkeypatch):
    monkeypatch.setenv("LLM_API_KEY", "unit-test-key")
    monkeypatch.setattr("llm_comment._request_style", lambda _: "优秀，排名第999。")
    assert generate_comment("第2名。", {"rank": 2}, use_llm=True) == ("第2名。", GENERATION_TEMPLATE)

    def fail(_):
        raise OSError("endpoint secret")

    monkeypatch.setattr("llm_comment._request_style", fail)
    assert generate_comment("第2名。", {"rank": 2}, use_llm=True) == ("第2名。", GENERATION_TEMPLATE)


def test_real_app_personal_path_warn_to_report_and_offline_demo(monkeypatch):
    monkeypatch.delenv("LLM_API_KEY", raising=False)
    monkeypatch.setenv("GRADE_ENABLE_FIXTURES", "1")
    app = AppTest.from_file(ROOT / "app.py", default_timeout=35).run()
    assert not app.exception and not app.metric
    app.radio[0].set_value("异常演示").run()
    assert not app.exception
    assert any(b.label == "导出问题行清单" for b in app.get("download_button"))
    app.radio[0].set_value("修正后演示").run()
    assert not app.exception
    assert any("需要至少两个批次" in x.value for x in app.info)
    assert any(t.label == "05 个人报告" for t in app.tabs)
    app.selectbox(key="personal_sid").set_value("DEMO001").run()
    assert not app.exception
    assert any("生成方式：规则模板" in x.value for x in app.caption)
    assert len(app.get("arrow_vega_lite_chart")) >= 2
    app.radio[0].set_value("大演示").run()
    assert not app.exception
    assert app.metric[0].value == "360"
    assert any(m.label == "测试集 R²" for m in app.metric)
    warning_selector = next(x for x in app.selectbox if x.label == "预警名单学号")
    target = warning_selector.options[-1]
    warning_selector.set_value(target).run()
    next(b for b in app.button if b.label == "把学号带到个人报告").click().run()
    assert not app.exception
    assert app.selectbox(key="personal_sid").value == target
    app.radio[0].set_value("大演示（含异常）").run()
    assert not app.exception and any("暂行统计" in w.value for w in app.warning)
