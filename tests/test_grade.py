from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
import pandas as pd
from streamlit.testing.v1 import AppTest

from analysis import analyze, export_result, read_workbook, TOTAL

ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ROOT / "examples"


def sample(name):
    return read_workbook((SAMPLES / name).read_bytes())


def test_dirty_data_exact_rows_and_no_choice_on_conflict():
    data = sample("demo_dirty.xlsx")
    issues = data.issues
    main = issues[issues["工作表"] == "成绩"]
    positions = {(int(x["Excel 行"]), x["类型"]) for x in main.to_dict("records")}
    assert positions == {(22,"重复记录"), (3,"冲突记录"), (23,"冲突记录"), (24,"分数无效"), (25,"缺考填分")}
    assert len(data.valid) == 19
    assert not ((data.valid["学号"] == "DEMO002") & (data.valid["科目"] == "Python")).any()


def test_hand_check_and_no_guess_from_total():
    data = sample("demo_clean.xlsx")
    assert len(data.valid) == 20 and len(data.issues) == 0
    group = data.groups.query('班级 == "计科 1 班" and 科目 == "Python"').iloc[0]
    assert list(group[["实考人数","缺考人数","及格人数","及格率","原始均分（同满分）"]]) == [4,1,2,.5,61.25]
    weak = data.practice.query('班级 == "计科 1 班" and 科目 == "Python" and 知识点 == "列表切片"').iloc[0]
    assert (weak["得分"], weak["可得分"], weak["得分率"], weak["已录/应录"], weak["诊断"]) == (58,160,.3625,"4/4","优先补练")
    without_items = analyze(pd.read_excel(SAMPLES / "demo_clean.xlsx", sheet_name="成绩"))
    assert without_items.practice.empty


def test_all_absent_is_not_zero_rate():
    result = analyze(pd.DataFrame([["期末","01","一班","Python",None,100,"缺考"]], columns=TOTAL))
    assert int(result.groups.iloc[0]["实考人数"]) == 0
    assert pd.isna(result.groups.iloc[0]["及格率"])


def test_low_question_coverage_does_not_recommend():
    path = SAMPLES / "demo_clean.xlsx"
    sheets = pd.read_excel(path, sheet_name=None)
    items = sheets["小题成绩"].iloc[[0]]
    result = analyze(sheets["成绩"],items,sheets["知识点映射"])
    point = result.practice.iloc[0]
    assert point["证据覆盖率"] == .25 and not point["建议"]
    assert point["诊断"] == "证据不足，不推荐"


def test_exact_duplicate_collapsed_and_rates_independent_of_raw_full_score():
    result = analyze(pd.DataFrame([
        ["期末","01","一班","Python",30,50,"实考"],
        ["期末","01","一班","Python","30.0",50,"实考"],
        ["期末","02","一班","Python",58,100,"实考"],
    ], columns=TOTAL))
    assert result.groups.iloc[0]["及格率"] == .5
    assert pd.isna(result.groups.iloc[0]["原始均分（同满分）"])
    assert result.issues["类型"].tolist() == ["重复记录"]


def test_excel_report_is_readable_and_literal_strings():
    d = analyze(pd.DataFrame([["=9+1","001","一班","Python",60,100,"实考"]], columns=TOTAL))
    book = load_workbook(BytesIO(export_result(d, .60, .65)),read_only=True)
    assert len(book.sheetnames) == 6
    row = list(book["有效成绩"].iter_rows(min_row=2, max_row=2))[0]
    assert row[0].value == "=9+1" and row[0].data_type == "s"
    assert row[1].value == "001"


def test_streamlit_entrypoint_and_demo_switch(monkeypatch):
    monkeypatch.setenv("GRADE_ENABLE_FIXTURES", "1")
    app = AppTest.from_file(ROOT / "app.py", default_timeout=30).run()
    assert not app.exception
    assert app.title[0].value == "班级成绩分析与学情诊断"
    assert len(app.get("file_uploader")) == 1 and not app.metric
    app.radio[0].set_value("异常演示").run()
    assert not app.exception and len(app.warning) == 1
    app.radio[0].set_value("修正后演示").run()
    assert not app.exception and not app.warning
    assert app.metric[0].value == "20"
    assert len(app.get("download_button")) == 1
    next(b for b in app.button if b.label == "确认复核并生成报告").click().run()
    assert not app.exception and len(app.get("download_button")) == 2
    app.radio[0].set_value("上传我的表格").run()
    assert not app.exception and len(app.get("file_uploader")) == 1


def test_blank_template_loads_without_crashing():
    result = sample("template.xlsx")
    assert result.valid.empty and result.issues.empty and result.groups.empty and result.practice.empty
