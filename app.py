"""Streamlit entry point for grade diagnostics."""
from io import BytesIO
import math
from pathlib import Path
import re
from zipfile import ZipFile

import altair as alt
import pandas as pd
import streamlit as st

from academic import build_academic
from analysis import export_result, read_workbook
from llm_comment import GENERATION_TEMPLATE, generate_comment, llm_ready
from prediction import predict

st.set_page_config(page_title="班级成绩分析与学情诊断", page_icon="📊", layout="wide")
EXAMPLES = Path(__file__).parent / "examples"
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
    if llm_ready():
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
    st.text(comment)
    st.caption(f"生成方式：{source}")


st.caption("PYTHON 实践项目 · 课程成绩分析")
st.title("班级成绩分析与学情诊断")
st.write("从成绩表定位数据问题，查看班级与个人学情，再用小题证据生成补练建议。")

with st.sidebar:
    st.header("数据和统计口径")
    src = st.radio("选择数据", ["异常演示", "修正后演示", "大演示", "大演示（含异常）", "上传我的表格"], index=0)
    pass_rate = st.slider("及格阈值（%）", 1, 100, 60) / 100
    practice_cutoff = st.slider("补练诊断阈值（%）", 1, 100, 65) / 100
    drop_cutoff = st.slider("下滑预警阈值（百分点）", 1, 100, 10) / 100
    bias_cutoff = st.slider("偏科预警阈值（百分点）", 1, 100, 20) / 100
    with st.expander("调整批次先后顺序"):
        order_text = st.text_input("考试批次顺序（逗号分隔，从旧到新）", value="")
        st.caption("不填用系统默认顺序；非标准批次名请手动核对顺序。")
    st.download_button("下载空白 Excel 模板", (EXAMPLES / "template.xlsx").read_bytes(),
                       "成绩导入模板.xlsx", mime=XLSX_MIME)
    st.caption("缺考不当 0 分；只有实考进入及格率分母。演示表中全部记录均为模拟数据。")

if src == "上传我的表格":
    uploaded = st.file_uploader("上传 .xlsx 文件", type=["xlsx"], help="成绩表必填；小题成绩与知识点映射可选。")
    if uploaded is None:
        st.info("先下载侧栏模板，按首行列名填写；学号建议设为文本。")
        st.stop()
    if uploaded.size > 8 * 1024 * 1024:
        st.error("文件过大，单份最多 8 MB。")
        st.stop()
    payload = uploaded.getvalue()
else:
    payload = (EXAMPLES / DEMO[src]).read_bytes()
    st.info("当前为模拟数据。两套修正前后示例是不同工作簿，不是对原表的静默改写。")

try:
    with ZipFile(BytesIO(payload)) as book:
        if sum(x.file_size for x in book.infolist()) > 48 * 1024 * 1024:
            raise ValueError("工作簿解压后过大，请删减无关工作表或拆分。")
    result = read_workbook(payload, pass_rate, practice_cutoff)
except (OSError, ValueError, TypeError, KeyError) as error:
    st.error(f"无法读取工作簿：{error}")
    st.stop()
except Exception:
    st.error("无法读取工作簿：请确认文件是有效的 .xlsx。")
    st.stop()

batch_order = [x.strip() for x in re.split(r"[,，、]", order_text) if x.strip()] or None
try:
    academic = build_academic(result, batch_order=batch_order, pass_rate=pass_rate,
                              drop_threshold=drop_cutoff, imbalance_threshold=bias_cutoff,
                              practice_cutoff=practice_cutoff)
except ValueError as error:
    st.info(f"批次顺序未采用：{error}")
    academic = build_academic(result, pass_rate=pass_rate, drop_threshold=drop_cutoff,
                              imbalance_threshold=bias_cutoff, practice_cutoff=practice_cutoff)
if academic.batch_order:
    st.caption("批次由早到晚：" + " → ".join(academic.batch_order))

bad = int(result.issues["级别"].eq("错误").sum())
valid = result.valid
a, b, c, d = st.columns(4)
a.metric("有效科目记录", len(valid))
b.metric("实考科目记录", int(valid["状态"].eq("实考").sum()))
c.metric("缺考科目记录", int(valid["状态"].eq("缺考").sum()))
d.metric("问题条数（含提醒）", len(result.issues))
st.caption("同一学生参加两门科目记两条。指标不代表班级花名册人数。")
if bad:
    st.warning(f"检测到 {bad} 条错误提示。无效行已排除，下方所有结果为暂行统计，不代表全班最终成绩。")
else:
    st.success("未检出阻塞统计的错误。" if len(valid) else "文件结构可读，但没有有效成绩记录。")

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
    st.subheader("下载可复算的 Excel 报告")
    st.write("含班级科目汇总、分数段、知识点诊断、异常清单、有效成绩、统计口径、总分排名、学业预警、个人汇总。导出不受页面筛选限制。")
    st.download_button("下载分析报告", export_result(result, pass_rate, practice_cutoff, academic=academic),
                       "学情诊断报告.xlsx", mime=XLSX_MIME, type="primary")
    st.caption("如上传了真实成绩，报告也含学号和分数。请只在经授权的本地环境处理，避免分享原表或报告。")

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
