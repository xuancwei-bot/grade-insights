"""Traceable longitudinal analytics. Only validated actual exams enter a rate."""
from dataclasses import dataclass
import re

import pandas as pd

from analysis import GROUP, ITEM_DETAIL, PRACTICE


RANK = ["考试批次", "学号", "班级", "应考科目数", "已考科目数", "缺失科目", "排名状态",
        "总得分率", "总分", "总满分", "批次排名", "班级排名"]
WARNING = ["考试批次", "学号", "班级", "科目", "预警类型", "当前得分率", "参照得分率", "差距", "说明"]
PAIR = ["考试批次", "班级", "科目A", "科目B"]
COMPARE = ["班级平均得分率", "同组实考人数", "较班级均值差距"]
PERSONAL_PRACTICE = PRACTICE[:2] + ["学号"] + PRACTICE[2:] + ["班级知识点得分率", "班级证据覆盖率"]
KNOWN_PHASE = ("月考", "期中", "期末")
EPS = 1e-12


def _natural(label):
    return tuple((0, int(p)) if p.isdigit() else (1, p.casefold())
                 for p in re.split(r"(\d+)", label))


def order_batches(batches, provided=None):
    """Known semantic order, then natural label order (not guessed exam dates)."""
    unique = set(batches)
    if provided is not None:
        order = [str(x).strip() for x in provided]
        if len(order) != len(unique) or set(order) != unique:
            raise ValueError("自定义批次顺序必须列出原表所有批次，每个只出现一次。")
        return order
    def key(label):
        phase = next((i for i, token in enumerate(KNOWN_PHASE) if token in label), 3)
        return phase, _natural(label), label
    return sorted(unique, key=key)


def _rank_tables(result, roster, order):
    expected = {(e,c): frozenset(p["科目"]) for (e,c), p in roster.groupby(["考试批次","班级"])}
    for (e,c), p in result.valid.groupby(["考试批次","班级"]):
        expected[e,c] = expected.get((e,c), frozenset()) | frozenset(p["科目"])
    by_student = {(e,s,c): p for (e,s,c), p in result.valid.groupby(["考试批次","学号","班级"])}
    scope = {}
    rows = []
    for (exam, sid), raw in roster.loc[roster["学号"].ne("")].groupby(["考试批次","学号"], sort=False):
        classes = sorted(set(raw["班级"]))
        if len(classes) != 1:
            rows.append([exam,sid," / ".join(classes),None,0,"","班级冲突，未排名",None,None,None,None,None])
            continue
        cls = classes[0]
        subject_scope = expected[exam, cls]
        scope[(exam,sid)] = subject_scope
        scores = by_student.get((exam,sid,cls), result.valid.iloc[0:0])
        scores = scores[scores["状态"] == "实考"]
        missing = sorted(subject_scope - set(scores["科目"]))
        is_complete = bool(subject_scope) and not missing
        rate = float(scores["得分率"].mean()) if is_complete else None
        raw_ok = is_complete and scores["满分"].nunique() == 1
        rows.append([exam,sid,cls,len(subject_scope),len(scores),"、".join(missing),
                     "已排名" if is_complete else "缺科，未排名",rate,
                     float(scores["成绩"].sum()) if raw_ok else None,
                     float(scores["满分"].sum()) if raw_ok else None,None,None])
    ranks = pd.DataFrame(rows, columns=RANK)
    ranks["总得分率"] = pd.to_numeric(ranks["总得分率"])
    ranks["批次排名"] = ranks["总得分率"].round(12).groupby(ranks["考试批次"]).rank(
        ascending=False, method="dense").astype("Int64")
    ranks["班级排名"] = ranks["总得分率"].round(12).groupby([ranks["考试批次"], ranks["班级"]]).rank(
        ascending=False, method="dense").astype("Int64")
    batch_index = {name: idx for idx,name in enumerate(order)}
    ranks = ranks.assign(_order=ranks["考试批次"].map(batch_index)).sort_values(
        ["_order","批次排名","学号"],na_position="last").drop(columns="_order").reset_index(drop=True)
    return ranks, scope


def _warnings(real, means, ranks, scope, order, pass_rate, drop_threshold, imbalance_threshold):
    rows = []
    for exam,sid,cls,subject,rate in real[["考试批次","学号","班级","科目","得分率"]].itertuples(index=False,name=None):
        if rate < pass_rate - EPS:
            rows.append([exam,sid,cls,subject,"不及格",rate,pass_rate,pass_rate-rate,
                         f"单科得分率 {rate:.2%} 低于及格阈值 {pass_rate:.2%}。"])
    for (exam,sid,cls), part in real.groupby(["考试批次","学号","班级"]):
        if len(part) < 2:
            continue
        average = part["得分率"].mean()
        for subject, rate in part[["科目","得分率"]].itertuples(index=False, name=None):
            class_mean = means[exam,cls,subject]
            if average-rate > imbalance_threshold + EPS and rate < class_mean - EPS:
                rows.append([exam,sid,cls,subject,"严重偏科",rate,average,average-rate,
                             f"本科 {rate:.2%}，低于本人各实考科均值 {average:.2%} "
                             f"共 {(average-rate)*100:.2f} 个百分点，且低于该班本科均值 {class_mean:.2%}。"])
    complete = {(x["考试批次"],x["学号"]): x for x in ranks[ranks["总得分率"].notna()].to_dict("records")}
    previous_exam = {name: order[i-1] for i,name in enumerate(order) if i}
    for (exam,sid), current in complete.items():
        prev_exam = previous_exam.get(exam)
        previous = complete.get((prev_exam,sid))
        if previous is None or scope.get((prev_exam,sid)) != scope.get((exam,sid)):
            continue
        old, new = previous["总得分率"], current["总得分率"]
        if old-new > drop_threshold + EPS:
            rows.append([exam,sid,current["班级"],"全科","批次间下滑",new,old,old-new,
                         f"{prev_exam} {old:.2%} → {exam} {new:.2%}，下降 {(old-new)*100:.2f} 个百分点。"])
    return pd.DataFrame(rows, columns=WARNING).sort_values(
        ["考试批次","预警类型","差距","学号","科目"],ascending=[True,True,False,True,True])


def _correlations(real, roster):
    coefficients, counts = [], []
    # Include even a subject with no valid actual rows if observed in workbook.
    exam_groups = [(e, None, p) for e,p in roster.groupby("考试批次")]
    exam_groups += [(e,c,p) for (e,c),p in roster.groupby(["考试批次","班级"])]
    by_exam = dict(iter(real.groupby("考试批次")))
    by_class = dict(iter(real.groupby(["考试批次","班级"])))
    for exam, cls, scope in exam_groups:
        subjects = sorted(set(scope["科目"]))
        base = by_exam.get(exam, real.iloc[0:0]) if cls is None else by_class.get((exam,cls), real.iloc[0:0])
        pivot = base.pivot(index="学号", columns="科目", values="得分率").reindex(columns=subjects)
        pearson = pivot.corr(method="pearson", min_periods=8)
        present = pivot.notna().astype("int64")
        overlap = present.T.dot(present)
        for ia,a in enumerate(subjects):
            for ib,b in enumerate(subjects):
                n = int(overlap.iat[ia,ib])
                val = pearson.iat[ia,ib]
                # pandas can represent a constant diagonal as 1; no variance means undefined r.
                if ia == ib and pivot[a].nunique() < 2:
                    val = None
                coefficients.append([exam,cls,a,b, None if n < 8 or pd.isna(val) else float(val)])
                counts.append([exam,cls,a,b,n])
    return (pd.DataFrame(coefficients, columns=PAIR+["相关系数"]),
            pd.DataFrame(counts, columns=PAIR+["配对人数"]))


@dataclass
class StudentReport:
    subjects: pd.DataFrame
    items: pd.DataFrame
    practice: pd.DataFrame
    rank_history: pd.DataFrame
    comment: str


@dataclass
class Academic:
    result: object
    groups: pd.DataFrame
    ranks: pd.DataFrame
    warnings: pd.DataFrame
    correlation: pd.DataFrame
    pair_counts: pd.DataFrame
    batch_order: list
    drop_threshold: float
    imbalance_threshold: float
    practice_cutoff: float
    subjects: pd.DataFrame
    scope: dict

    def _comment(self, history, subjects, exam=None):
        if history.empty:
            return "没有该学号的可用记录，无法生成评语。"
        options = history if exam is None else history[history["考试批次"] == exam]
        if options.empty:
            return "该学号在所选批次没有可用记录，无法生成评语。"
        current = options.iloc[-1]
        batch, sid = current["考试批次"], current["学号"]
        at_exam = subjects[subjects["考试批次"] == batch]
        score_rows = at_exam[at_exam["得分率"].notna()].sort_values(["得分率","科目"])
        fragments = [f"{batch}"]
        if pd.notna(current["批次排名"]):
            fragments.append(f"总得分率 {current['总得分率']:.2%}，批次第 {current['批次排名']} 名")
        elif current["排名状态"] == "班级冲突，未排名":
            fragments.append("同批次班级记录不一致，未参与排名")
        else:
            fragments.append(f"缺少有效实考科目（{current['缺失科目']}），未参与排名")
        prev_index = self.batch_order.index(batch)-1
        prev = history[history["考试批次"] == self.batch_order[prev_index]] if prev_index >= 0 else history.iloc[0:0]
        if (not prev.empty and pd.notna(prev.iloc[0]["总得分率"]) and pd.notna(current["总得分率"])
            and self.scope.get((prev.iloc[0]["考试批次"],sid)) == self.scope.get((batch,sid))):
            change = (current["总得分率"] - prev.iloc[0]["总得分率"])*100
            fragments.append(f"较相邻批次{'上升' if change > 0 else '下降'} {abs(change):.2f} 个百分点" if abs(change)>EPS else "与相邻批次持平")
        else:
            fragments.append("缺少同科目范围、全科实考的相邻批次，暂不比较趋势")
        if len(score_rows) == 1:
            subject = score_rows.iloc[0]
            fragments.append(f"仅 {subject['科目']} 有有效实考得分率（{subject['得分率']:.2%}）")
        elif not score_rows.empty:
            low, high = score_rows.iloc[0]["得分率"], score_rows.iloc[-1]["得分率"]
            if abs(high-low) <= EPS:
                fragments.append(f"实考科目得分率均为 {low:.2%}")
            else:
                low_names = "、".join(score_rows.loc[score_rows["得分率"].sub(low).abs()<=EPS,"科目"])
                high_names = "、".join(score_rows.loc[score_rows["得分率"].sub(high).abs()<=EPS,"科目"])
                fragments.append(f"实考最强 {high_names}（{high:.2%}），最弱 {low_names}（{low:.2%}）")
        return "；".join(fragments)+"。"

    def student(self, student_id, exam=None):
        sid = str(student_id).strip()
        history = self.ranks[self.ranks["学号"] == sid]
        subject_all = self.subjects[self.subjects["学号"] == sid]
        subject_rows = subject_all if exam is None else subject_all[subject_all["考试批次"] == exam]
        details = self.result.item_details
        personal = details[details["学号"] == sid]
        if exam is not None:
            personal = personal[personal["考试批次"] == exam]
        lookup = {(r["考试批次"],r["班级"],r["科目"],r["知识点"]): r
                  for r in self.result.practice.to_dict("records")}
        rows = []
        for (e,c,s,point), part in personal.groupby(GROUP+["知识点"]):
            expected = len(self.result.item_mapping[(e,s,point)])
            n = len(part)
            got, available = part["小题得分"].sum(),part["小题满分"].sum()
            ratio, ev = got/available, n/expected
            status = "证据不足，不推荐" if ev < .8 else "优先补练" if ratio < self.practice_cutoff else "不列为薄弱项"
            advice = "；".join(dict.fromkeys(v for v in part["练习建议"] if v))
            clazz = lookup.get((e,c,s,point), {})
            rows.append([e,c,sid,s,point,got,available,ratio,f"{n}/{expected}",ev,status,
                         (advice or "复做本知识点错题并复测。") if status == "优先补练" else "",
                         clazz.get("得分率"),clazz.get("证据覆盖率")])
        practice = pd.DataFrame(rows, columns=PERSONAL_PRACTICE)
        return StudentReport(subject_rows.copy(), personal.copy(), practice, history.copy(),
                             self._comment(history, subject_all, exam))

    def personal_summary(self):
        subset = self.ranks[["学号","考试批次","班级","总得分率","批次排名","排名状态"]].copy()
        histories = dict(iter(self.ranks.groupby("学号")))
        subjects = dict(iter(self.subjects.groupby("学号")))
        subset["模板评语"] = [self._comment(histories[s],subjects.get(s,self.subjects.iloc[:0]),e)
                             for s,e in subset[["学号","考试批次"]].itertuples(index=False,name=None)]
        return subset


def build_academic(result, batch_order=None, *, pass_rate=.60, drop_threshold=.10,
                   imbalance_threshold=.20, practice_cutoff=.65):
    for value in (pass_rate, drop_threshold, imbalance_threshold, practice_cutoff):
        if not 0 <= value <= 1:
            raise ValueError("阈值必须介于 0 与 1。")
    roster = result.roster if not result.roster.empty else result.valid[["考试批次","学号","班级","科目"]]
    order = order_batches(roster["考试批次"], batch_order)
    ranks, scope = _rank_tables(result,roster,order)
    real = result.valid[result.valid["状态"]=="实考"]
    groups = result.groups
    means = groups.set_index(GROUP)["平均得分率"].to_dict()
    warnings = _warnings(real,means,ranks,scope,order,pass_rate,drop_threshold,imbalance_threshold)
    coeffs, counts = _correlations(real,roster)
    subjects = result.valid.merge(groups[GROUP+["平均得分率","实考人数"]],
                                 on=GROUP, how="left").rename(
                                     columns={"平均得分率":"班级平均得分率","实考人数":"同组实考人数"})
    subjects["较班级均值差距"] = subjects["得分率"] - pd.to_numeric(subjects["班级平均得分率"])
    return Academic(result,groups,ranks,warnings,coeffs,counts,order,drop_threshold,imbalance_threshold,
                    practice_cutoff,subjects,scope)
