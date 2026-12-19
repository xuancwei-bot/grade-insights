from io import BytesIO
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from academic import build_academic, order_batches
from analysis import TOTAL, analyze, export_result, read_workbook

SAMPLES = Path(__file__).resolve().parents[1] / "examples"


def make(rows):
    return analyze(pd.DataFrame(rows, columns=TOTAL))


def test_extended_statistics_sample_handcheck_and_excellent_rate():
    r = make([
        ["期中","1","一班","A",40,100,"实考"],
        ["期中","2","一班","A",60,100,"实考"],
        ["期中","3","一班","A",90,100,"实考"],
        ["期中","4","一班","A",None,100,"缺考"],
        ["期中","1","一班","B",40,50,"实考"],
        ["期中","1","一班","C",None,50,"缺考"],
        ["期中","1","一班","D",40,50,"实考"],
        ["期中","2","一班","D",60,100,"实考"],
    ])
    a,b,c,d = [r.groups[r.groups["科目"].eq(k)].iloc[0] for k in "ABCD"]
    expected_var = sum((x-190/3)**2 for x in (40,60,90))/2
    assert a["原始样本方差（同满分）"] == pytest.approx(expected_var)
    assert a["原始样本标准差（同满分）"] == pytest.approx(expected_var**.5)
    assert a["样本方差（得分率）"] == pytest.approx(expected_var/10000)
    assert list(a[["中位得分率","最高得分率","最低得分率","优秀人数","优秀率"]]) == [.6,.9,.4,1,1/3]
    assert pd.isna(b["样本标准差（得分率）"])
    assert pd.isna(c["优秀率"]) and pd.isna(c["最高得分率"])
    assert pd.isna(d["原始最高分（同满分）"]) and d["最高得分率"] == .8


def test_dense_batch_rank_missing_subject_and_unweighted_score():
    rows=[]
    for sid,cls,vals in [
        ("01","一班",[(100,100),(25,50)]),
        ("02","一班",[(50,100),(50,50)]),
        ("03","二班",[(50,100),(35,50)]),
        ("04","一班",[(90,100)]),
        ("05","二班",[(79,100),(500,50)]),
    ]:
        rows += [["期中",sid,cls,k,s,m,"实考"] for k,(s,m) in zip("AB",vals)]
    a = build_academic(make(rows)).ranks.set_index("学号")
    assert a["批次排名"].loc[["01","02","03"]].tolist() == [1,1,2]
    assert a.loc["03","班级排名"] == 1
    assert a.loc["01","总得分率"] == .75 and pd.isna(a.loc["01","总分"])
    assert a.loc["04","缺失科目"] == "B" and pd.isna(a.loc["04","批次排名"])
    assert a.loc["05","缺失科目"] == "B" and pd.isna(a.loc["05","总得分率"])


def test_expected_subject_uses_invalid_only_row():
    r = make([["期中","1","一班","A",60,100,"实考"],
              ["期中","1","一班","B",120,100,"实考"]])
    assert build_academic(r).ranks.iloc[0]["缺失科目"] == "B"


def test_three_warning_types_thresholds_strict_and_incomplete_gap_not_bridged():
    rows = []
    for exam, first_a, first_b, second_a, second_b in [
        ("月考",95,85,89,81), ("期中",90,70,89,90), ("期末",40,90,80,90)
    ]:
        for sid,a,b in [("01",first_a,first_b),("02",second_a,second_b)]:
            rows += [[exam,sid,"一班",subject,s,100,"实考"] for subject,s in [("A",a),("B",b)]]
    # Student 03 has month and final complete but their missing midterm prevents a drop flag.
    rows += [[e,"03","一班",sub,score,100,"实考"]
             for e,score in [("月考",95),("期末",20)] for sub in "AB"]
    a=build_academic(make(rows))
    final=a.warnings.query('学号 == "01" and 考试批次 == "期末"')
    assert set(final["预警类型"]) == {"不及格","批次间下滑","严重偏科"}
    assert final.loc[final["预警类型"].eq("批次间下滑"),"差距"].iloc[0] == pytest.approx(.15)
    assert a.warnings.query('学号 == "01" and 考试批次 == "期中" and 预警类型 == "批次间下滑"').empty
    assert a.warnings.query('学号 == "03" and 预警类型 == "批次间下滑"').empty
    assert "80.00% → 期末 65.00%，下降 15.00 个百分点" in final.loc[final["预警类型"].eq("批次间下滑"),"说明"].iloc[0]
    strict=build_academic(make(rows),drop_threshold=.15,imbalance_threshold=.25)
    assert strict.warnings.query('学号 == "01" and 预警类型 == "批次间下滑"').empty
    assert strict.warnings.query('学号 == "01" and 预警类型 == "严重偏科"').empty


def test_batch_order_semantic_natural_and_configurable():
    labels=["批次10","期末","批次2","月考1","期中"]
    assert order_batches(labels)==["月考1","期中","期末","批次2","批次10"]
    assert order_batches(labels,list(reversed(labels)))==list(reversed(labels))
    with pytest.raises(ValueError,match="每个只出现一次"):
        order_batches(labels,["期中","期中"])


def test_pearson_same_students_pair_counts_min_8_and_constant_blank():
    import math
    a_scores=[10,20,30,60,60,75,80,100]
    b_scores=[12,18,20,47,55,80,62,89]
    rows=[]
    for sid,(va,vb) in enumerate(zip(a_scores,b_scores)):
        rows.extend([["期中",str(sid),"一班" if sid<5 else "二班","A",va,100,"实考"],
                     ["期中",str(sid),"一班" if sid<5 else "二班","B",vb,100,"实考"],
                     ["期中",str(sid),"一班" if sid<5 else "二班","C",70,100,"实考"]])
    rows += [["期中","X","二班","A",99,100,"实考"],
             ["期中","Y","二班","B",None,100,"缺考"]]
    d=build_academic(make(rows))
    pair=lambda f, c,a,b: f[(f["班级"].isna() if c is None else f["班级"].eq(c))
                           & f["科目A"].eq(a) & f["科目B"].eq(b)].iloc[0]
    am=sum(a_scores)/8
    bm=sum(b_scores)/8
    r=(sum((a-am)*(b-bm) for a,b in zip(a_scores,b_scores))
       /math.sqrt(sum((a-am)**2 for a in a_scores)*sum((b-bm)**2 for b in b_scores)))
    assert pair(d.correlation,None,"A","B")["相关系数"] == pytest.approx(r)
    assert pair(d.pair_counts,None,"A","B")["配对人数"] == 8
    assert pair(d.pair_counts,"一班","A","B")["配对人数"] == 5
    assert pd.isna(pair(d.correlation,"一班","A","B")["相关系数"])
    assert pd.isna(pair(d.correlation,None,"A","C")["相关系数"])


def test_personal_report_uses_validated_item_evidence():
    r=read_workbook((SAMPLES/"demo_clean.xlsx").read_bytes())
    student=build_academic(r).student("DEMO001","期中演示")
    sub=student.subjects.query('科目 == "Python"').iloc[0]
    assert sub["班级平均得分率"] == pytest.approx(.6125)
    assert sub["较班级均值差距"] == pytest.approx(-.0325)
    point=student.practice.query('知识点 == "列表切片"').iloc[0]
    assert list(point[["得分","可得分","得分率","已录/应录","班级知识点得分率"]]) == [10,40,.25,"1/1",.3625]
    assert len(student.items)==4 and "69.50%" in student.comment and "第 4 名" in student.comment


def test_expanded_excel_nine_named_sheets_methodology_and_formula_safety():
    result=make([["期中","=HYPERLINK(1)","一班","A",60,100,"实考"]])
    a=build_academic(result)
    w=load_workbook(BytesIO(export_result(result,.6,.65,academic=a)),read_only=True)
    assert len(w.sheetnames)==9
    assert w.sheetnames[-3:]==["总分排名","学业预警","个人汇总"]
    assert dict(list(w["统计口径"].values)[1:]).keys() >= {"样本标准差／方差","优秀率","排序与名次","预测方法与限制","下滑预警"}
    sid=w["总分排名"]["B2"]
    assert sid.value=="=HYPERLINK(1)" and sid.data_type=="s"
