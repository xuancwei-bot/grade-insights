"""Streamlit entry point for grade diagnostics."""
from io import BytesIO
import math
import os
from pathlib import Path
import re

import altair as alt
import pandas as pd
import streamlit as st

from academic import build_academic
from analysis import export_result
from intake import IntakeError, import_workbook
from llm_comment import GENERATION_TEMPLATE, generate_comment, llm_ready
from prediction import predict
from workflow import ReviewState, review_token, workbook_digest

st.set_page_config(page_title="班级成绩分析与学情诊断", page_icon="📊", layout="wide")
EXAMPLES = Path(__file__).parent / "examples"
REAL_SOURCE = "上传我的表格"
FIXTURES_ENABLED = os.getenv("GRADE_ENABLE_FIXTURES") == "1"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DEMO = {
    "异常演示": "demo_dirty.xlsx",
    "修正后演示": "demo_clean.xlsx",
    "大演示": "demo_large.xlsx",
    "大演示（含异常）": "demo_large_dirty.xlsx",
}
PERCENT_COLUMNS = {
    "得分率", "及格率", "平均得分率", "证据覆盖率", "优秀率", "总得分率",
    "班级平均得分率", "当前得分率", "参照得分率", "个人得分率", "班级得分率",
    "班级知识点得分率", "个人证据覆盖率", "班级证据覆盖率",
    "最近前一次得分率", "最近一次得分率", "下次预测得分率",
    "中位得分率", "最高得分率", "最低得分率", "样本标准差（得分率）",
}


def show_frame(frame):
    configs = {c: st.column_config.NumberColumn(c, format="percent")
               for c in frame.columns if c in PERCENT_COLUMNS}
    return st.dataframe(frame, hide_index=True, use_container_width=True, column_config=configs)


def render_chart(chart):
    # Serialize small chart tables inline. Streamlit 1.44's hashed Arrow
    # dataset names can briefly point at stale Vega data during reruns.
    with alt.data_transformers.enable("default", consolidate_datasets=False, max_rows=None):
        spec = chart.to_dict()
    return st.vega_lite_chart(spec=spec, use_container_width=True)


def problem_rows(issues):
    buf = BytesIO()
    opts = {"options": {"strings_to_formulas": False, "strings_to_urls": False}}
    with pd.ExcelWriter(buf, engine="xlsxwriter", engine_kwargs=opts) as writer:
        issues.to_excel(writer, sheet_name="问题行", index=False)
        sheet = writer.sheets["问题行"]
        sheet.freeze_panes(1, 0)
        sheet.set_column(0, 3, 17)
        sheet.set_column(4, 4, 68)
    return buf.getvalue()


def radar_chart(frame):
    """Actual polar comparison, built using existing Altair cartesian marks."""
    n = len(frame)
    if n == 0:
        return None
    domains = alt.Scale(domain=[-1.24, 1.24], nice=False)
    x = alt.X("x:Q", scale=domains, axis=None)
    y = alt.Y("y:Q", scale=domains, axis=None)
    radials = [(math.sin(2 * math.pi * i / n), math.cos(2 * math.pi * i / n))
               for i in range(n)]
    axes = pd.DataFrame([{"x": 0, "y": 0, "x2": dx, "y2": dy} for dx, dy in radials])
    chart = alt.Chart(axes).mark_rule(color="#c7d4e1").encode(x=x, y=y, x2="x2:Q", y2="y2:Q")
    if n >= 3:
        outlines = pd.DataFrame([
            {"x": radials[j % n][0] * r, "y": radials[j % n][1] * r, "环": r, "位置": j}
            for r in (.25, .50, .75, 1.) for j in range(n + 1)
        ])
        chart += alt.Chart(outlines).mark_line(color="#d7e2eb").encode(x=x, y=y, detail="环:N", order="位置:Q")
    labels = pd.DataFrame([{"x": dx * 1.12, "y": dy * 1.12, "科目": name}
                           for (dx, dy), name in zip(radials, frame["科目"])])
    chart += alt.Chart(labels).mark_text(fontSize=12, color="#345473").encode(x=x, y=y, text="科目:N")
    palette = alt.Color("系列:N", scale=alt.Scale(domain=["本人", "班级均值"], range=["#155b99", "#d77928"]), title=None)
    for col, source in [("得分率", "本人"), ("班级平均得分率", "班级均值")]:
        pts = [{"x": dx * value, "y": dy * value, "科目": name, "得分率": value,
                "系列": source, "位置": j}
               for j, ((dx, dy), name, value) in enumerate(zip(radials, frame["科目"], frame[col]))
               if pd.notna(value)]
        if not pts:
            continue
        points = alt.Chart(pd.DataFrame(pts)).mark_point(size=62, filled=True).encode(
            x=x, y=y, color=palette, tooltip=["科目:N", "系列:N", alt.Tooltip("得分率:Q", format=".1%")])
        if len(pts) == n and n >= 3:
            closed = pts + [{**pts[0], "位置": n}]
            chart += alt.Chart(pd.DataFrame(closed)).mark_line(strokeWidth=2.8).encode(
                x=x, y=y, color=palette, order="位置:Q")
        chart += points
    return chart.properties(width=315, height=315, title="各科得分率对比").configure_view(strokeWidth=0)


def trend_chart(history, batch_order):
    order = {name: i for i, name in enumerate(batch_order)}
    rows = history[["考试批次", "总得分率"]].copy()
    if rows.empty or not rows["总得分率"].notna().any():
        return None
    # Segment explicitly at a missing or incomplete batch, rather than imply continuity.
    base = pd.DataFrame({"考试批次": batch_order})
    rows = base.merge(rows, how="left", on="考试批次")
    rows["顺序"] = rows["考试批次"].map(order)
    rows["段"] = rows["总得分率"].isna().cumsum().astype(str)
    return alt.Chart(rows).mark_line(point=True).encode(
        x=alt.X("考试批次:N", title="考试批次", sort=batch_order),
        y=alt.Y("总得分率:Q", scale=alt.Scale(domain=[0, 1]), axis=alt.Axis(format="%")),
        detail="段:N", order=alt.Order("顺序:Q"),
        tooltip=["考试批次:N", alt.Tooltip("总得分率:Q", format=".2%")],
    ).properties(height=300)


def correlations(academic, exam):
    counts = academic.pair_counts
    values = academic.correlation
    mask = counts["考试批次"].eq(exam)
    counts = counts.loc[mask].copy()
    values = values.loc[values["考试批次"].eq(exam)].copy()
    if "班级" in counts:
        counts["班级"] = counts["班级"].fillna("全部班级")
        values["班级"] = values["班级"].fillna("全部班级")
        scopes = counts["班级"].drop_duplicates().tolist()
        if not scopes:
            st.info("本批次没有可配对的实考数据。")
            return
        default = next((i for i, x in enumerate(scopes) if x == "全部班级"), 0)
        scope = st.selectbox("相关性范围", scopes, index=default)
        counts = counts[counts["班级"].eq(scope)]
        values = values[values["班级"].eq(scope)]
    keys = ["考试批次", "科目A", "科目B"] + (["班级"] if "班级" in counts else [])
    pairs = counts.merge(values[keys + ["相关系数"]], on=keys, how="left")
    if pairs.empty:
        st.info("本批次没有可配对的实考数据。")
        return
    pairs["格内显示"] = [
        (f"{value:.2f} · n={n}" if pd.notna(value) else f"— · n={n}")
        for value, n in zip(pairs["相关系数"], pairs["配对人数"])
    ]
    pairs["口径"] = [
        "样本不足（n<8）" if n < 8 else "一方无变异" if pd.isna(value) else "已配对计算"
        for value, n in zip(pairs["相关系数"], pairs["配对人数"])
    ]
    base = alt.Chart(pairs).encode(
        x=alt.X("科目A:N", title=None, axis=alt.Axis(labelAngle=0)),
        y=alt.Y("科目B:N", title=None),
        tooltip=["科目A:N", "科目B:N", "配对人数:Q", "相关系数:Q", "口径:N"],
    )
    heat = base.mark_rect(cornerRadius=4, stroke="white").encode(
        color=alt.condition("isValid(datum['相关系数'])",
                            alt.Color("相关系数:Q", scale=alt.Scale(domain=[-1, 1], scheme="redblue")),
                            alt.value("#e8edf2")))
    labels = base.mark_text(fontSize=12, fontWeight="bold").encode(
        text="格内显示:N",
        color=alt.condition("isValid(datum['相关系数']) && abs(datum['相关系数']) > 0.65",
                            alt.value("white"), alt.value("#15334f")))
    render_chart((heat + labels).properties(height=min(420, max(185, len(pairs["科目B"].unique()) * 60))))
    st.caption("按同一批次、同一学生、两科都实考逐对匹配。n < 8 时留空（样本不足）；任一科恒定时系数也留空。相关不等于因果。")


def personal_view(academic):
    st.subheader("个人报告")
    if academic.ranks.empty:
        st.info("没有可用的学号。")
        return
    ids = sorted(academic.ranks["学号"].dropna().unique())
    pick_key = "personal_sid"
    if st.session_state.get(pick_key) not in ids:
        st.session_state[pick_key] = ids[0]
    sid = st.selectbox("学号（可输入搜索）", ids, key=pick_key)
    history = academic.ranks[academic.ranks["学号"].eq(sid)]
    exams = [e for e in academic.batch_order if e in set(history["考试批次"])]
    if not exams:
        st.info("该学生没有可用批次。")
        return
    batch = st.selectbox("个人报告批次", exams, index=len(exams)-1, key=f"personal_exam_{sid}")
    report = academic.student(sid, batch)
    cols = st.columns([1, 1])
    with cols[0]:
        radar = radar_chart(report.subjects)
        if radar is not None:
            render_chart(radar)
        st.caption("雷达中心为 0%，外环为 100%；缺考不补 0，也不会伪造雷达点。")
    with cols[1]:
        st.markdown("**各批次总得分率趋势**")
        trend = trend_chart(report.rank_history, academic.batch_order)
        if trend is None:
            st.info("没有科目齐全的批次可画趋势。")
        else:
            render_chart(trend)
        st.caption("缺科批次不参与排名，趋势线也不跨缺口拼接。")
    st.markdown("**各科明细**")
    subjects = report.subjects.copy()
    if {"得分率", "班级平均得分率"} <= set(subjects):
        subjects["差距（百分点）"] = (subjects["得分率"] - subjects["班级平均得分率"]) * 100
    relevant = ["科目", "状态", "成绩", "满分", "得分率", "班级平均得分率", "差距（百分点）", "同组实考人数"]
    show_frame(subjects[[c for c in relevant if c in subjects]])
    st.markdown("**薄弱知识点与班级对照**")
    if report.practice.empty:
        st.info("个人小题证据不足；不从科目总分猜知识点。")
    else:
        show_frame(report.practice)
        if not report.practice["证据覆盖率"].ge(.8).any():
            st.info("已录小题证据覆盖不足 80%，不据此给个人补练建议。")
        st.caption("个人和班级按各自有效小题计分。证据覆盖率低于 80% 时不给补练建议。")

    st.markdown("**评语**")
    template = report.comment
    source = GENERATION_TEMPLATE
    comment = template
    response_key = (src, sid, batch, template, pass_rate, practice_cutoff, tuple(academic.batch_order))
    if FIXTURES_ENABLED and src in DEMO and llm_ready():
        st.caption("可选大模型只接收已核算的匿名数值，生成方式受控；不会发送学号、表格原文或上传文件。")
        if st.button("用已配置的大模型辅助评语"):
            row = report.rank_history[report.rank_history["考试批次"].eq(batch)]
            raw = subjects["得分率"].dropna() if "得分率" in subjects else pd.Series(dtype=float)
            rates = report.rank_history["总得分率"].dropna()
            curr = row.iloc[0] if not row.empty else {}
            facts = {"batch_count": len(rates),
                     "best_rate": float(raw.max()) if len(raw) else None,
                     "weakest_rate": float(raw.min()) if len(raw) else None,
                     "rank": float(curr.get("批次排名")) if pd.notna(curr.get("批次排名")) else None,
                     "ranked_subjects": float(curr.get("已考科目数")) if pd.notna(curr.get("已考科目数")) else None,
                     "trend_delta": float(rates.iloc[-1] - rates.iloc[-2]) if len(rates) >= 2 else None}
            st.session_state["llm_reply"] = (response_key, generate_comment(template, facts, use_llm=True))
        previous = st.session_state.get("llm_reply")
        if previous and previous[0] == response_key:
            comment, source = previous[1]
            if source == GENERATION_TEMPLATE:
                st.caption("大模型不可用或响应不合规，已回退规则模板。")
    if src == REAL_SOURCE:
        st.caption("实际上传的成绩只使用本地规则评语，不发送给大模型。")
    st.text(comment)
    st.caption(f"生成方式：{source}")


def clear_selected_data():
    for key in list(st.session_state.keys()):
        if key in {"parsed_workbook", "academic_view", "approved_review", "personal_sid", "llm_reply"} or key.startswith("personal_exam_"):
            del st.session_state[key]


def reset_workspace():
    st.session_state["upload_epoch"] = st.session_state.get("upload_epoch", 0) + 1
    clear_selected_data()
    st.session_state.pop("file_identity", None)
    st.session_state.pop("batch_order_text", None)
    if "work_source" in st.session_state:
        st.session_state["work_source"] = REAL_SOURCE


st.caption("成绩分析工作台 · 本地单机")
st.title("班级成绩分析与学情诊断")
st.write("上传成绩工作簿、校验数据、复核统计，再导出正式报告。")

with st.sidebar:
    st.header("当前工作区")
    src = st.radio("数据来源（仅开发测试可切换）", [REAL_SOURCE, *DEMO], index=0,
                   key="work_source") if FIXTURES_ENABLED else REAL_SOURCE
    st.download_button("下载空白 Excel 模板", (EXAMPLES / "template.xlsx").read_bytes(),
                       "成绩导入模板.xlsx", mime=XLSX_MIME)
    st.caption("成绩在本次会话内处理；不保存到账户、数据库或服务端文件，不发送给大模型。")
    st.button("清空本次工作区", on_click=reset_workspace, help="移除当前上传和复核状态；不会删除已下载的文件。")
    st.header("统计口径")
    pass_rate = st.slider("及格阈值（%）", 1, 100, 60) / 100
    practice_cutoff = st.slider("补练诊断阈值（%）", 1, 100, 65) / 100
    drop_cutoff = st.slider("下滑预警阈值（百分点）", 1, 100, 10) / 100
    bias_cutoff = st.slider("偏科预警阈值（百分点）", 1, 100, 20) / 100
    with st.expander("调整批次先后顺序"):
        order_text = st.text_input("考试批次顺序（逗号分隔，从旧到新）", key="batch_order_text")
        st.caption("不填用系统默认顺序；非标准批次名请手动核对顺序。")

if src == REAL_SOURCE:
    uploaded = st.file_uploader(
        "上传成绩工作簿（.xlsx）", type=["xlsx"],
        help="成绩表必填；小题成绩与知识点映射可选，单份不超过 8 MB。",
        key=f"workbook_{st.session_state.get('upload_epoch', 0)}",
    )
    if uploaded is None:
        clear_selected_data()
        st.session_state.pop("file_identity", None)
        st.info("请上传成绩工作簿。没有可用文件时，先下载侧栏的空白 Excel 模板。")
        st.markdown("**工作流程**")
        one, two, three = st.columns(3)
        one.markdown("**01 上传**\n\n填写模板中的「成绩」工作表；学号建议使用文本格式。")
        two.markdown("**02 校验与复核**\n\n按 Excel 原始行号修复问题，再核对人数、阈值和批次顺序。")
        three.markdown("**03 正式导出**\n\n阻塞错误清零且人工复核后，才能生成报告。")
        st.stop()
    payload, filename = uploaded.getvalue(), uploaded.name
else:
    filename = DEMO[src]
    payload = (EXAMPLES / filename).read_bytes()
    st.info("正在使用开发测试数据；所有记录均为虚构，导出会标注测试用途。")

digest = workbook_digest(payload)
identity = (src, filename, digest)
if st.session_state.get("file_identity") != identity:
    clear_selected_data()
    st.session_state["file_identity"] = identity
parse_key = (*identity, pass_rate, practice_cutoff)
cached = st.session_state.get("parsed_workbook")
if cached is None or cached[0] != parse_key:
    st.session_state.pop("parsed_workbook", None)
    st.session_state.pop("academic_view", None)
    st.session_state.pop("approved_review", None)
    try:
        imported = import_workbook(payload, filename, pass_rate=pass_rate, practice_cutoff=practice_cutoff)
    except IntakeError as error:
        st.error(f"无法导入工作簿：{error}")
        st.info("请根据提示修复原文件后重新上传；当前没有生成任何成绩报告。")
        st.stop()
    st.session_state["parsed_workbook"] = (parse_key, imported)
else:
    imported = cached[1]
result = imported.result
source_info = imported.source
st.text(f"当前文件：{source_info.filename}  |  成绩表 {source_info.row_count} 行  |  工作簿编号 {digest[:12]}")

batch_order = [x.strip() for x in re.split(r"[,，、]", order_text) if x.strip()] or None
academic_key = (parse_key, tuple(batch_order or ()), drop_cutoff, bias_cutoff)
academic_cached = st.session_state.get("academic_view")
if academic_cached and academic_cached[0] == academic_key:
    academic, order_error = academic_cached[1:]
else:
    order_error = False
    try:
        academic = build_academic(result, batch_order=batch_order, pass_rate=pass_rate,
                                  drop_threshold=drop_cutoff, imbalance_threshold=bias_cutoff,
                                  practice_cutoff=practice_cutoff)
    except ValueError as error:
        order_error = True
        st.session_state.pop("approved_review", None)
        academic = build_academic(result, pass_rate=pass_rate, drop_threshold=drop_cutoff,
                                  imbalance_threshold=bias_cutoff, practice_cutoff=practice_cutoff)
        order_error = str(error)
    st.session_state["academic_view"] = (academic_key, academic, order_error)
if order_error:
    st.info(f"填写的批次顺序未采用：{order_error}。下方使用系统顺序供临时核查，正式报告已暂停。")
if academic.batch_order:
    st.caption("批次由早到晚：" + " → ".join(academic.batch_order))

bad = int(result.issues["级别"].eq("错误").sum())
valid = result.valid
reminders = int(result.issues["级别"].eq("提醒").sum())
readiness = ReviewState(len(valid), bad, reminders, bool(order_error))
settings = (pass_rate, practice_cutoff, drop_cutoff, bias_cutoff)
token = review_token(src, source_info.filename, digest, settings, academic.batch_order)
if not readiness.can_release or st.session_state.get("approved_review") != token:
    st.session_state.pop("approved_review", None)
a, b, c, d = st.columns(4)
a.metric("有效科目记录", len(valid))
b.metric("实考科目记录", int(valid["状态"].eq("实考").sum()))
c.metric("缺考科目记录", int(valid["状态"].eq("缺考").sum()))
d.metric("问题条数（含提醒）", len(result.issues))
st.caption("同一学生参加两门科目记两条。指标不代表班级花名册人数。")
if bad:
    st.warning(f"检测到 {bad} 条错误提示。无效行已排除，下方所有结果为暂行统计，不代表全班最终成绩。")
else:
    st.success("未检出阻塞统计的错误。请复核统计口径后导出。" if len(valid) else "文件结构可读，但没有有效成绩记录。")

quality, overview, insights, delivery, personal, forecast = st.tabs(
    ["01 数据校验", "02 班级成绩", "03 补练建议", "04 报告导出", "05 个人报告", "06 成绩预测"]
)

with quality:
    st.subheader("把问题定位到 Excel 原始行")
    if result.issues.empty:
        st.write("没有发现异常。")
    else:
        show_frame(result.issues)
        st.download_button("导出问题行清单", problem_rows(result.issues), "问题行清单.xlsx", mime=XLSX_MIME)
    with st.expander("查看纳入统计的明细"):
        show_frame(valid)
    st.caption("完全重复保留首条；冲突记录不自动选边。按工作表和行号修正原 Excel 后重新上传。")

with overview:
    st.subheader("班级与科目对照")
    if academic.groups.empty:
        st.info("没有可统计的有效成绩。")
    else:
        exams = [e for e in academic.batch_order if e in set(academic.groups["考试批次"])]
        selected = st.selectbox("考试批次", exams)
        subset = academic.groups[academic.groups["考试批次"].eq(selected)]
        classes = sorted(subset["班级"].unique())
        chosen = st.multiselect("班级（留空看全部）", classes)
        if chosen:
            subset = subset[subset["班级"].isin(chosen)]
        show_frame(subset)
        if subset["及格率"].notna().any():
            bars = alt.Chart(subset.dropna(subset=["及格率"])).mark_bar().encode(
                x=alt.X("科目:N", title=None),
                xOffset="班级:N",
                y=alt.Y("及格率:Q", axis=alt.Axis(format="%"), scale=alt.Scale(domain=[0, 1])),
                color="班级:N", tooltip=["科目:N", "班级:N", alt.Tooltip("及格率:Q", format=".2%")],
            )
            render_chart(bars)
            weakest = subset.loc[subset["及格率"].idxmin()]
            st.info(f"当前筛选中及格率最低：{weakest['班级']} · {weakest['科目']}，"
                    f"{weakest['及格人数']}/{weakest['实考人数']} 人及格（{weakest['及格率']:.0%}），"
                    f"另有 {weakest['缺考人数']} 人缺考。")
        st.caption("样本标准差和样本方差采用 n−1；少于两名实考时留空。优秀率 = 得分率 ≥90% 的实考人数 ÷ 实考人数。不同满分只比较得分率。")
        with st.expander("查看固定分数段"):
            bands = result.bands[result.bands["考试批次"].eq(selected)]
            show_frame(bands if not chosen else bands[bands["班级"].isin(chosen)])
        st.subheader("总分排名")
        rankings = academic.ranks[academic.ranks["考试批次"].eq(selected)]
        show_frame(rankings if not chosen else rankings[rankings["班级"].isin(chosen)])
        st.caption("总得分率是各科得分率的等权均值；科目不齐不进排名。并列同名次，下一名不跳号。班级筛选不改写原排名。")
        st.subheader("学业预警")
        if len(academic.batch_order) < 2:
            st.info("批次间下滑预警：需要至少两个批次。")
        warnings = academic.warnings[academic.warnings["考试批次"].eq(selected)]
        if chosen:
            warnings = warnings[warnings["班级"].isin(chosen)]
        kind = st.selectbox("预警类型筛选", ["全部", "不及格", "批次间下滑", "严重偏科"])
        if kind != "全部":
            warnings = warnings[warnings["预警类型"].str.contains(kind, regex=False)]
        if warnings.empty:
            st.info("当前筛选下没有命中的预警。")
        else:
            show_frame(warnings)
            alert_ids = sorted(warnings["学号"].unique())
            target = st.selectbox("预警名单学号", alert_ids)
            if st.button("把学号带到个人报告"):
                st.session_state["personal_sid"] = target
                st.success("已选中该学号。点击上方「05 个人报告」查看。")
        st.caption("预警是核查线索，不是对学生的定性结论。相邻批次仅比较科目齐全且科目集合相同的学生。")
        st.subheader("学科相关性")
        correlations(academic, selected)

with insights:
    st.subheader("每条补练建议都能追溯")
    if result.practice.empty:
        st.info("没有可用的小题证据。仅凭总成绩不能判断具体知识点，请补齐小题成绩和映射表。")
    else:
        practice = result.practice.sort_values("得分率")
        show_frame(practice)
        suggested = practice[practice["诊断"].eq("优先补练")]
        if not suggested.empty:
            weak = suggested.iloc[0]
            st.info(f"{weak['班级']} · {weak['科目']} · {weak['知识点']}："
                    f"{weak['得分']:g}/{weak['可得分']:g} 分（{weak['得分率']:.2%}）。{weak['建议']}")
        st.caption("每个知识点按有效小题总得分 ÷ 可得分计算；有效记录覆盖率至少 80% 才推荐。缺失小题不当作 0 分。")

with delivery:
    st.subheader("复核与导出报告")
    st.write("报告共九张表，包含班级统计、总分排名、预警、个人汇总、问题行和统计口径；不受页面筛选限制。")
    if not readiness.can_release:
        st.info("正式报告未开放：" + "；".join(readiness.reasons) + "。检查「01 数据校验」，修正原 Excel 后重新上传。")
    else:
        st.caption(f"复核范围：{len(valid)} 条有效记录，{reminders} 条提醒；请核对成绩范围、缺考人数、批次顺序和侧栏阈值。")
        if st.button("确认复核并生成报告", type="primary"):
            st.session_state["approved_review"] = token
        if st.session_state.get("approved_review") == token:
            if src == REAL_SOURCE:
                release_scope = f"正式报告（用户已在本会话完成复核）：{source_info.filename}；工作簿编号 {digest[:12]}。"
                report_name = f"学情诊断报告_{digest[:12]}.xlsx"
                st.success("已复核，正式报告可以下载。")
            else:
                release_scope = f"开发测试报告（全为虚构数据）：{source_info.filename}；工作簿编号 {digest[:12]}。"
                report_name = f"学情诊断报告_测试数据_{digest[:12]}.xlsx"
                st.success("已复核，测试报告可以下载。")
            try:
                report = export_result(result, pass_rate, practice_cutoff, academic=academic,
                                       scope=release_scope + "全量工作簿，不受页面筛选影响。")
            except ValueError:
                # Worksheets beyond Excel's dimensions cannot become a usable formal report.
                st.error("报告数据超出 Excel 允许的范围，请拆分成绩表再重试。")
            else:
                st.download_button("下载分析报告", report, report_name, mime=XLSX_MIME)
    st.caption("实际成绩报告可能含学号和分数。仅供被授权的相关人员使用，不要公开分享。")

with personal:
    personal_view(academic)

with forecast:
    st.subheader("成绩预测")
    st.caption("线性回归结果只作参考，不作成绩或学业决定；模拟数据不代表实际预测效果。")
    model = predict(academic.ranks, academic.batch_order)
    if not model.ok:
        st.info(model.reason)
    else:
        train_a, train_b, target_batch = model.batches
        st.write(f"使用 {train_a}、{train_b} 的总得分率预测 {target_batch}；"
                 f"三次科目齐全学生 {model.eligible_count} 人，按学生固定随机划分："
                 f"训练 {model.train_count} 人 / 测试 {model.test_count} 人（种子 {model.seed}）。")
        b1, b2 = model.coefficients
        st.code(f"ŷ = {model.intercept:.5f} {b1:+.5f} × x1 {b2:+.5f} × x2")
        st.caption("x1 为较早成绩率，x2 为较晚成绩率；系数和输入按比例值（0–1）解释。")
        m1, m2 = st.columns(2)
        m1.metric("测试集 R²", "不可计算" if model.r2 is None else f"{model.r2:.4f}")
        m2.metric("测试集 MAE", "不可计算" if model.mae is None else f"{model.mae * 100:.2f} 个百分点")
        st.caption("R² 可能为负，代表不如用测试目标均值作为参照。MAE 是预测与实际差值的平均绝对值。")
        if model.r2_note:
            st.info(model.r2_note)
        if model.design_rank < 3:
            st.info("训练特征线性依赖，采用最小范数解；单个系数不宜独立解读。")
        st.markdown("**下一批次预测**")
        show_frame(model.forecast)
        st.caption("用相同模型代入最近两个批次。超 0–100% 保留原始预测并标出，不截断美化。")
