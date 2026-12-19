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

save("demo_clean.xlsx", totals, items, maps)
save("demo_dirty.xlsx", dirty, items, maps)
save("template.xlsx", [], [], [])
