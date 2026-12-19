"""Regenerate the anonymous synthetic demo workbooks (no external sources)."""
import sys
from pathlib import Path
import pandas as pd
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from analysis import TOTAL, MAP, ITEM

HERE = Path(__file__).resolve().parent
totals, items = [], []
maps = []
for course, points in [
    ("Python", [["P01","列表切片",40,"做 3 道负索引与边界题，再独立改写一道切片题。"],["P02","循环与计数",60,"复做循环计数题，逐步跟踪循环变量。"]]),
    ("高等数学", [["M01","函数极限",40,"比较左右极限，用等价无穷小复算两题。"],["M02","导数应用",60,"复做单调性和极值题，再检查端点。"]]),
]:
    for item, point, possible, advice in points:
        maps.append(["期中演示", course, item, point, possible, advice])

for cls, start, python, math in [
    ("计科 1 班", 1, [(10,48),(16,50),None,(20,55),(12,34)], [(33,48),(24,46),(25,55),(22,38),(24,34)]),
    ("计科 2 班", 6, [(30,50),(30,40),(24,52),(22,34),(29,58)], [(29,50),(32,45),(20,31),(23,47),(40,49)]),
]:
    for course, values, prefix in [("Python", python, "P"), ("高等数学", math, "M")]:
        for i, pair in enumerate(values, start):
            sid = f"DEMO{i:03}"
            totals.append(["期中演示",sid,cls,course,sum(pair) if pair else None,100,"实考" if pair else "缺考"])
            if pair is not None:
                for j, score in enumerate(pair, 1):
                    items.append(["期中演示", sid, course, f"{prefix}0{j}", score])

dirty = totals + [
    totals[0].copy(),
    ["期中演示","DEMO002","计科 1 班","Python", 94, 100, "实考"],
    ["期中演示","DEMO011","计科 1 班","Python", 108, 100, "实考"],
    ["期中演示","DEMO012","计科 2 班","高等数学", 0, 100, "缺考"],
]

def save(name, t, i, m):
    with pd.ExcelWriter(HERE/name, engine="xlsxwriter") as writer:
        for sheet, cols, rows in [("成绩",TOTAL,t), ("小题成绩",ITEM,i), ("知识点映射",MAP,m)]:
            pd.DataFrame(rows, columns=cols).to_excel(writer, sheet_name=sheet,index=False)
            ws = writer.sheets[sheet]
            ws.freeze_panes(1,0)
            ws.set_column(0,len(cols)-1,21)
            if sheet != "知识点映射":
                ws.set_column(1,1,21,writer.book.add_format({"num_format":"@"}))
            else:
                ws.set_column(5,5,55)

LARGE_SEED = 20261219
BATCHES = ("月考", "期中", "期末")
COURSES = {
    "Python": ("P", [
        ("列表切片", 35, "练习负索引、切片边界与步长。"),
        ("循环与计数", 35, "写两种计数循环，逐步检查变量。"),
        ("函数参数", 30, "对比默认参数和关键字参数。"),
    ]),
    "高等数学": ("M", [
        ("函数极限", 25, "先比较左右极限，再做等价无穷小练习。"),
        ("导数应用", 25, "复做单调性和极值，检查端点。"),
        ("定积分", 25, "分步练习换元积分。"),
        ("数列收敛", 25, "列出数列有界与单调条件。"),
    ]),
    "大学英语": ("E", [
        ("语境词汇", 30, "用上下文线索复盘五个生词。"),
        ("阅读推断", 40, "在短文中标记支持判断的原句。"),
        ("句式辨析", 30, "练习非谓语及从句辨析。"),
    ]),
}


def large_rows():
    """Simulate common aptitude, per-subject differences and evolution over time."""
    from random import Random

    rng = Random(LARGE_SEED)
    scores, details, reference = [], [], []
    for exam in BATCHES:
        for course, (prefix, points) in COURSES.items():
            for i, (point, maximum, advice) in enumerate(points, 1):
                reference.append([exam, course, f"{prefix}{i:02}", point, maximum, advice])

    for index in range(1, 41):
        sid = f"LARGE{index:03}"
        cls = "计科 1 班" if index <= 20 else "计科 2 班"
        aptitude = rng.gauss(0, .095)
        growth = rng.gauss(.021, .033)
        strengths = {course: rng.gauss(0, .06) for course in COURSES}
        previous = None
        for t, exam in enumerate(BATCHES):
            exam_noise = rng.gauss(0, .045)
            temporal = .72 + aptitude + (0 if t == 0 else t*growth) + exam_noise
            if previous is not None:
                temporal = .60*temporal + .40*(previous + growth)
            previous = temporal
            for course_i, (course, (prefix, points)) in enumerate(COURSES.items()):
                # Course, class and batch differences share a common student component.
                ratio = temporal + strengths[course] + rng.gauss(0, .042)
                if cls == "计科 1 班" and course == "高等数学":
                    ratio -= .13
                if cls == "计科 2 班" and course == "大学英语":
                    ratio -= .035
                item_scores = [
                    max(0, min(maximum, round(maximum * (ratio + rng.gauss(0, .085)))))
                    for _, maximum, _ in points
                ]
                if index == 1:
                    # Named, reproducible tripwire for all three warning rules.
                    target = ((90, 88, 88), (44, 76, 78), (68, 80, 82))[t][course_i]
                    maxima = [p[1] for p in points]
                    item_scores = [target*m//100 for m in maxima]
                    remainder = target - sum(item_scores)
                    for j in range(remainder):
                        item_scores[j] += 1
                scores.append([exam, sid, cls, course, sum(item_scores), 100, "实考"])
                for i, val in enumerate(item_scores, 1):
                    details.append([exam, sid, course, f"{prefix}{i:02}", val])
    dirty_only = [
        scores[0].copy(),
        [*scores[1][:4], scores[1][4]-10, scores[1][5], scores[1][6]],
        ["月考", "LARGE_BAD01", "计科 1 班", "Python", 108, 100, "实考"],
        ["期中", "LARGE_BAD02", "计科 2 班", "大学英语", 0, 100, "缺考"],
    ]
    return scores, details, reference, dirty_only


def main():
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--large-only", action="store_true", help="保留小样例文件原样，只生成大样例。")
    args = parser.parse_args()
    if not args.large_only:
        save("demo_clean.xlsx", totals, items, maps)
        save("demo_dirty.xlsx", dirty, items, maps)
        save("template.xlsx", [], [], [])
    scores, details, reference, dirty_only = large_rows()
    save("demo_large.xlsx", scores, details, reference)
    save("demo_large_dirty.xlsx", scores + dirty_only, details, reference)


if __name__ == "__main__":
    main()
