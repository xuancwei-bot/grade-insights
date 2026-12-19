from pathlib import Path

import pandas as pd
import pytest

from analysis import read_workbook
from examples.make_examples import BATCHES, COURSES, large_rows
from prediction import FORECAST_COLUMNS, predict


HERE = Path(__file__).resolve().parents[1] / "examples"
RANK_COLS = ["考试批次", "学号", "班级", "总得分率"]


def _sample_ranks(n=12, *, constant_target=False):
    data = []
    for j in range(n):
        first = .32 + .025*j
        second = .35 + .035*(j % 5) + .010*j
        third = .70 if constant_target else .1 + .35*first + .50*second
        for batch, rate in zip(BATCHES, (first, second, third)):
            data.append([batch, f"CASE{j:03}", "计科 1 班", rate])
    return pd.DataFrame(data, columns=RANK_COLS)


def test_prediction_refuses_insufficient_batches_or_complete_students():
    ranks = _sample_ranks(10)
    too_few_batches = predict(ranks, BATCHES[:2])
    assert not too_few_batches.ok and "目前只有 2 个" in too_few_batches.reason
    ranks.loc[(ranks["学号"]=="CASE000") & (ranks["考试批次"]==BATCHES[-1]), "总得分率"] = None
    incomplete = predict(ranks, BATCHES)
    assert not incomplete.ok and incomplete.eligible_count == 9
    assert incomplete.r2 is None and incomplete.mae is None and incomplete.forecast.empty


def test_prediction_holdout_matches_known_coefficients_and_next_inputs():
    ranks = _sample_ranks()
    # CASE-extra may be forecast for next time but cannot enter training or test.
    ranks = pd.concat([ranks,pd.DataFrame([
        [BATCHES[1], "CASE-extra", "计科 2 班", .7],
        [BATCHES[2], "CASE-extra", "计科 2 班", .8],
    ], columns=RANK_COLS)], ignore_index=True)
    result = predict(ranks, BATCHES)
    assert result.ok and result.eligible_count == 12
    assert (result.train_count, result.test_count) == (9,3)
    assert not set(result.train_ids).intersection(result.test_ids)
    assert "CASE-extra" not in (*result.train_ids, *result.test_ids)
    assert result.intercept == pytest.approx(.1)
    assert result.coefficients == pytest.approx((.35,.5))
    assert result.r2 == pytest.approx(1) and result.mae == pytest.approx(0)
    assert result.forecast.columns.tolist() == FORECAST_COLUMNS
    row = result.forecast.set_index("学号").loc["CASE-extra"]
    assert row["班级"] == "计科 2 班"
    assert row["下次预测得分率"] == pytest.approx(.1+.35*.7+.5*.8)
    assert not row["超出范围"]
    reordered = predict(ranks.sample(frac=1, random_state=42), BATCHES)
    assert result.train_ids == reordered.train_ids and result.test_ids == reordered.test_ids


def test_prediction_constant_heldout_target_has_no_r_squared():
    result = predict(_sample_ranks(constant_target=True), BATCHES)
    assert result.ok and result.r2 is None and result.mae == pytest.approx(0)
    assert "不定义" in result.r2_note


def test_large_fixtures_are_repeatable_with_mapped_items_and_real_anomalies():
    a = large_rows()
    assert a == large_rows()
    scores, details, reference, notices = a
    assert len(scores) == 2 * 20 * 3 * 3 and len(notices) == 4
    assert len(reference) == 3 * sum(len(pts) for _,pts in COURSES.values()) == 30
    assert len(details) == 40 * len(reference) == 1200
    clean = read_workbook((HERE / "demo_large.xlsx").read_bytes())
    dirty = read_workbook((HERE / "demo_large_dirty.xlsx").read_bytes())
    assert len(clean.valid) == 360 and clean.issues.empty
    assert clean.valid.groupby(["考试批次","班级","科目"]).size().eq(20).all()
    assert set(clean.valid["学号"]) == {f"LARGE{i:03}" for i in range(1,41)}
    assert len(dirty.valid) == 359
    assert {"重复记录","冲突记录","分数无效","缺考填分"}.issubset(dirty.issues["类型"])
    forced = clean.valid.query('学号 == "LARGE001" and 考试批次 == "期中" and 科目 == "Python"')
    assert forced["成绩"].iloc[0] == 44
    item_frame = pd.DataFrame(details, columns=["考试批次","学号","科目","题号","小题得分"])
    aligned = clean.valid.set_index(["考试批次","学号","科目"])["成绩"].sort_index()
    item_sums = item_frame.groupby(["考试批次","学号","科目"])["小题得分"].sum()
    assert (item_sums == aligned).all()
