"""Workbook validation, statistics and rule-based recommendations."""
from collections import defaultdict
from dataclasses import dataclass
from io import BytesIO
import math

import pandas as pd

TOTAL = ["考试批次", "学号", "班级", "科目", "成绩", "满分", "状态"]
ITEM = ["考试批次", "学号", "科目", "题号", "小题得分"]
MAP = ["考试批次", "科目", "题号", "知识点", "小题满分", "练习建议"]
KEY = TOTAL[:2] + ["科目"]
GROUP = ["考试批次", "班级", "科目"]
ISSUE = ["工作表", "Excel 行", "级别", "类型", "说明"]
PRACTICE = GROUP + ["知识点", "得分", "可得分", "得分率", "已录/应录", "证据覆盖率", "诊断", "建议"]


@dataclass
class Result:
    valid: pd.DataFrame
    issues: pd.DataFrame
    groups: pd.DataFrame
    bands: pd.DataFrame
    practice: pd.DataFrame


def clean(value):
    return str(value).strip() if pd.notna(value) else ""


def amount(value):
    try:
        n = float(value)
        return n if math.isfinite(n) else None
    except (ValueError, TypeError, OverflowError):
        return None


def table(book, name, required):
    d = pd.read_excel(book, sheet_name=name, dtype=str, keep_default_na=False)
    d.columns = d.columns.map(lambda s: clean(s).lstrip("\ufeff"))
    missing = set(required).difference(d.columns)
    if missing:
        raise ValueError(f"「{name}」缺少列：{'、'.join(sorted(missing))}")
    if any(any(c.startswith(k + ".") for c in d.columns if c not in required) for k in required):
        raise ValueError(f"「{name}」有重名列，请保留唯一表头。")
    if len(d) > 100_000:
        raise ValueError(f"「{name}」最多支持 100,000 行。")
    return d[required]


def read_workbook(blob, pass_rate=0.60, practice_cutoff=0.65):
    if not 0 < pass_rate <= 1 or not 0 < practice_cutoff <= 1:
        raise ValueError("阈值必须在 0 与 1 之间且大于 0。")
    with pd.ExcelFile(BytesIO(blob), engine="openpyxl") as book:
        if "成绩" not in book.sheet_names:
            raise ValueError("找不到名为「成绩」的工作表。")
        raw = table(book, "成绩", TOTAL)
        items = table(book, "小题成绩", ITEM) if "小题成绩" in book.sheet_names else None
        mapping = table(book, "知识点映射", MAP) if "知识点映射" in book.sheet_names else None
    return analyze(raw, items, mapping, pass_rate, practice_cutoff)


def analyze(raw, items=None, mapping=None, pass_rate=.60, practice_cutoff=.65):
    issues = []

    def note(sheet, row, kind, text, severity="错误"):
        issues.append([sheet, row, severity, kind, text])

    by_key = defaultdict(list)
    malformed_keys = defaultdict(set)
    for row, values in enumerate(raw[TOTAL].itertuples(index=False, name=None), 2):
        values = [clean(v) for v in values]
        if not any(values):
            continue
        exam, sid, cls, subject, score, max_score, status = values
        if not all([exam, sid, cls, subject]):
            note("成绩", row, "识别列缺失", "考试批次、学号、班级、科目均不能为空。")
            if all([exam, sid, subject]):
                malformed_keys[(exam, sid, subject)].add(row)
            continue
        by_key[(exam, sid, subject)].append((row, *values))

    records = []
    for key, entries in by_key.items():
        rows_text = "、".join(str(e[0]) for e in entries)
        signatures = {
            (e[3], amount(e[5]) if amount(e[5]) is not None else e[5],
             amount(e[6]) if amount(e[6]) is not None else e[6], e[7])
            for e in entries
        }
        conflicting = len(signatures) > 1 or bool(malformed_keys[key])
        if conflicting:
            joined = "、".join(map(str, sorted({e[0] for e in entries} | malformed_keys[key])))
            for e in entries:
                note("成绩", e[0], "冲突记录", f"同一考试、学号和科目的记录互相冲突或有缺项（行 {joined}），全部暂不统计。")
        elif len(entries) > 1:
            for e in entries[1:]:
                note("成绩", e[0], "重复记录", f"完全重复（行 {rows_text}），只保留首条有效记录。", "提醒")
        for i, (row, exam, sid, cls, subject, s, m, status) in enumerate(entries):
            score, full = amount(s), amount(m)
            if status not in {"实考", "缺考"}:
                note("成绩", row, "状态无效", "状态必须为「实考」或「缺考」。")
                continue
            if full is None or full <= 0:
                note("成绩", row, "满分无效", "满分必须是有限正数。")
                continue
            if status == "缺考" and s:
                note("成绩", row, "缺考填分", "缺考行的成绩必须留空，不能填 0。")
                continue
            if status == "实考" and (score is None or score < 0 or score > full):
                note("成绩", row, "分数无效", f"实考成绩必须为 0 至 {full:g} 的数字。")
                continue
            if not conflicting and i == 0:
                records.append([exam, sid, cls, subject, score if status == "实考" else None, full, status, row])
    valid = pd.DataFrame(records, columns=TOTAL + ["Excel 行"])
    valid["得分率"] = valid["成绩"].astype(float) / valid["满分"].astype(float)
    valid["及格"] = valid["得分率"].ge(pass_rate - 1e-12) & valid["状态"].eq("实考")
    groups, bins = [], []
    for group, part in valid.groupby(GROUP, sort=True):
        real = part[part["状态"] == "实考"]
        n, passed = len(real), int(real["及格"].sum())
        groups.append([*group, len(part), n, len(part)-n, passed,
                       passed/n if n else None, real["得分率"].mean() if n else None,
                       real["成绩"].mean() if n and real["满分"].nunique() == 1 else None])
        for low, high in [(0,.60),(.60,.70),(.70,.80),(.80,.90),(.90,1.01)]:
            count = int(real["得分率"].ge(low).mul(real["得分率"].lt(high)).sum())
            bins.append([*group, f"{low:.0%}–{min(high,1):.0%}" if high <= 1 else "90%–100%（含）", count])
    summary = pd.DataFrame(groups, columns=GROUP + ["有效记录", "实考人数", "缺考人数", "及格人数", "及格率", "平均得分率", "原始均分（同满分）"])
    bands = pd.DataFrame(bins, columns=GROUP + ["得分率区间", "人数"])

    scored = valid[valid["状态"] == "实考"]
    valid_lookup = {tuple(d[k] for k in KEY): d["班级"] for d in scored.to_dict("records")}
    exercise = []
    if items is not None and mapping is not None:
        map_by = defaultdict(list)
        for row, vals in enumerate(mapping[MAP].itertuples(index=False, name=None), 2):
            exam, subject, item, point, possible, advice = map(clean, vals)
            if not any([exam, subject, item, point, possible, advice]):
                continue
            if not all([exam, subject, item]):
                note("知识点映射", row, "字段无效", "考试批次、科目、题号不能为空。")
                continue
            map_by[exam, subject, item].append((row, point, amount(possible), advice))
        mapped, coverage = {}, defaultdict(set)
        for key, rows in map_by.items():
            if len(rows) != 1:
                for row, *_ in rows:
                    note("知识点映射", row, "题号重复", "同一考试科目的题号只允许映射到一个知识点。")
                continue
            row, point, poss, advice = rows[0]
            if not point or poss is None or poss <= 0:
                note("知识点映射", row, "字段无效", "知识点非空且小题满分为有限正数。")
                continue
            mapped[key] = (point, poss, advice)
            coverage[key[0], key[1], point].add(key[2])
        raw_by = defaultdict(list)
        for row, vals in enumerate(items[ITEM].itertuples(index=False, name=None), 2):
            exam, sid, subject, item, s = map(clean, vals)
            if not any([exam, sid, subject, item, s]):
                continue
            raw_by[exam, sid, subject, item].append((row, amount(s)))
        obtained = defaultdict(list)
        for (exam, sid, subject, item), rows in raw_by.items():
            cls = valid_lookup.get((exam, sid, subject))
            mapped_item = mapped.get((exam, subject, item))
            if len(rows) > 1:
                for row, _ in rows:
                    note("小题成绩", row, "小题记录重复", "该学生同批次同科同题的所有重复行均已排除。")
                continue
            row, n = rows[0]
            if cls is None or mapped_item is None:
                note("小题成绩", row, "无有效关联", "找不到有效实考记录或唯一题号映射。")
                continue
            point, poss, advice = mapped_item
            if n is None or n < 0 or n > poss:
                note("小题成绩", row, "小题分无效", f"请输入 0 至 {poss:g} 的数字。")
                continue
            obtained[exam, cls, subject, point].append((n, poss, advice))
        real_counts = scored.groupby(GROUP).size().to_dict()
        for (exam, cls, subject, point), rows in sorted(obtained.items()):
            n = len(rows)
            expected = real_counts[(exam, cls, subject)] * len(coverage[exam, subject, point])
            got, possible = sum(x[0] for x in rows), sum(x[1] for x in rows)
            ratio, evidence = got/possible, n/expected
            diag = "证据不足，不推荐" if evidence < .8 else "优先补练" if ratio < practice_cutoff else "不列为薄弱项"
            advice = "；".join(dict.fromkeys(x[2] for x in rows if x[2]))
            exercise.append([exam, cls, subject, point, got, possible, ratio, f"{n}/{expected}", evidence, diag,
                             (advice or "复做本知识点错题并复测。") if diag == "优先补练" else ""])
    elif items is not None or mapping is not None:
        note("小题分析", None, "缺少工作表", "需要同时提供「小题成绩」和「知识点映射」，只分析科目总成绩。", "提醒")

    issues = pd.DataFrame(issues, columns=ISSUE).sort_values(["工作表", "Excel 行", "类型"], kind="stable")
    return Result(valid, issues, summary, bands, pd.DataFrame(exercise, columns=PRACTICE))


def export_result(result, pass_rate, practice_cutoff):
    """Multi-sheet in-memory report flow, adapted from upstream MIT project."""
    buf = BytesIO()
    tables = {
        "班级科目汇总": result.groups, "分数段": result.bands, "知识点诊断": result.practice,
        "异常清单": result.issues, "有效成绩": result.valid,
        "统计口径": pd.DataFrame({
            "项目": ["及格阈值", "补练阈值", "最低证据覆盖率", "及格率", "数据范围"],
            "说明": [pass_rate, practice_cutoff, .8, "及格人数 ÷ 实考人数；无实考则留空",
                     "有效记录仅指通过校验的记录，不是班级花名册；缺考不算 0 分。"],
        }),
    }
    percent = {"得分率", "及格率", "平均得分率", "证据覆盖率"}
    with pd.ExcelWriter(buf, engine="xlsxwriter", engine_kwargs={"options": {"strings_to_formulas": False, "strings_to_urls": False}}) as writer:
        fmt = writer.book.add_format({"num_format": "0.0%"})
        for name, frame in tables.items():
            frame.to_excel(writer, sheet_name=name, index=False)
            sheet = writer.sheets[name]
            sheet.freeze_panes(1, 0)
            sheet.autofilter(0, 0, len(frame), len(frame.columns)-1)
            for i, col in enumerate(frame.columns):
                width = 52 if col in {"说明", "建议"} else 21
                sheet.set_column(i, i, width, fmt if col in percent else None)
    return buf.getvalue()
