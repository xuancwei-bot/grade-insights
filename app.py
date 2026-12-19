"""Streamlit entry point for the grade insights project."""
from pathlib import Path
from io import BytesIO
from zipfile import ZipFile

import streamlit as st

from analysis import export_result, read_workbook

st.set_page_config(page_title="班级成绩分析与学情诊断", page_icon="📊", layout="wide")
EXAMPLES = Path(__file__).parent / "examples"

st.caption("PYTHON 实践项目 · 课程成绩分析")
st.title("班级成绩分析与学情诊断")
st.write("从成绩表定位数据问题，对照班级学情，再用小题证据生成补练建议。")

with st.sidebar:
    st.header("数据和统计口径")
    src = st.radio("选择数据", ["异常演示", "修正后演示", "上传我的表格"], index=0)
    pass_rate = st.slider("及格阈值（%）", 1, 100, 60) / 100
    practice_cutoff = st.slider("补练诊断阈值（%）", 1, 100, 65) / 100
    st.download_button("下载空白 Excel 模板", (EXAMPLES / "template.xlsx").read_bytes(),
                       "成绩导入模板.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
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
    payload = (EXAMPLES / ("demo_dirty.xlsx" if src == "异常演示" else "demo_clean.xlsx")).read_bytes()
    st.info("当前为模拟数据。可在侧栏切换「修正后演示」；不是对原工作簿的静默改写。")

try:
    with ZipFile(BytesIO(payload)) as book:
        if sum(x.file_size for x in book.infolist()) > 48 * 1024 * 1024:
            raise ValueError("工作簿解压后过大，请删减无关工作表或拆分。")
    result = read_workbook(payload, pass_rate, practice_cutoff)
except Exception as error:
    st.error(f"无法读取工作簿：{error}")
    st.stop()

bad = int(result.issues["级别"].eq("错误").sum())
valid = result.valid
a,b,c,d = st.columns(4)
a.metric("有效科目记录", len(valid))
b.metric("实考科目记录", int(valid["状态"].eq("实考").sum()))
c.metric("缺考科目记录", int(valid["状态"].eq("缺考").sum()))
d.metric("问题条数（含提醒）", len(result.issues))
st.caption("同一学生参加两门科目记两条。指标不代表班级花名册人数。")

if bad:
    st.warning(f"检测到 {bad} 条错误提示。相关无效行已排除，下方是可用记录的暂行统计，不代表全班最终成绩。")
else:
    st.success("未检出阻塞统计的错误。" if len(valid) else "文件结构可读，但没有有效成绩记录。")

quality, overview, insights, delivery = st.tabs(["01 数据校验", "02 班级成绩", "03 补练建议", "04 报告导出"])
percent_config = {
    column: st.column_config.NumberColumn(column, format="percent")
    for column in ["得分率", "及格率", "平均得分率", "证据覆盖率"]
}

with quality:
    st.subheader("把问题定位到 Excel 原始行")
    if result.issues.empty:
        st.write("没有发现异常。")
    else:
        st.dataframe(result.issues, hide_index=True, use_container_width=True)
    with st.expander("查看纳入统计的明细"):
        st.dataframe(valid, hide_index=True, use_container_width=True, column_config=percent_config)
    st.caption("完全重复保留首条；冲突记录不自动选边。修正原 Excel 后重新上传，或切换到随附的修正演示。")

with overview:
    st.subheader("班级与科目对照")
    if result.groups.empty:
        st.info("没有可统计的有效成绩。")
    else:
        exams = sorted(result.groups["考试批次"].unique())
        selected = st.selectbox("考试批次", exams)
        subset = result.groups[result.groups["考试批次"] == selected]
        classes = sorted(subset["班级"].unique())
        chosen = st.multiselect("班级（留空看全部）", classes)
        if chosen:
            subset = subset[subset["班级"].isin(chosen)]
        st.dataframe(subset, hide_index=True, use_container_width=True, column_config=percent_config)
        if subset["及格率"].notna().any():
            st.bar_chart(subset.dropna(subset=["及格率"]).assign(及格率百分数=lambda s: 100*s["及格率"]),
                         x="科目", y="及格率百分数", color="班级", stack=False, y_label="及格率（%）")
            weakest = subset.loc[subset["及格率"].idxmin()]
            st.info(f"当前筛选中及格率最低：{weakest['班级']} · {weakest['科目']}，"
                    f"{weakest['及格人数']}/{weakest['实考人数']} 人及格（{weakest['及格率']:.0%}），"
                    f"另有 {weakest['缺考人数']} 人缺考。")
        with st.expander("查看固定分数段"):
            bands = result.bands[result.bands["考试批次"] == selected]
            st.dataframe(bands if not chosen else bands[bands["班级"].isin(chosen)],
                         hide_index=True, use_container_width=True)
        st.caption("分数段按得分 ÷ 满分划分，左闭右开，最后一段包含 100%。不同满分混合时不报原始均分。")

with insights:
    st.subheader("每条补练建议都能追溯")
    if result.practice.empty:
        st.info("没有可用的小题证据。仅凭总成绩不能判断具体知识点，请补齐小题成绩和映射表。")
    else:
        practice = result.practice.sort_values("得分率")
        st.dataframe(practice, hide_index=True, use_container_width=True, column_config=percent_config)
        suggested = practice[practice["诊断"] == "优先补练"]
        if not suggested.empty:
            weak = suggested.iloc[0]
            st.info(f"{weak['班级']} · {weak['科目']} · {weak['知识点']}："
                    f"{weak['得分']:g}/{weak['可得分']:g} 分（{weak['得分率']:.0%}）。{weak['建议']}")
        st.caption("每个知识点按有效小题的总得分 ÷ 可得分计算；有效记录覆盖率至少 80% 才推荐。缺失小题不当作 0 分。")

with delivery:
    st.subheader("下载可复算的 Excel 报告")
    st.write("含班级科目汇总、分数段、知识点诊断、异常清单、有效成绩、统计口径。导出不受展示筛选限制。")
    st.download_button("下载分析报告", export_result(result, pass_rate, practice_cutoff), "学情诊断报告.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    st.caption("如上传了真实成绩，报告也含学号和分数。请只在经授权的本地环境处理，避免分享原表或报告。")
