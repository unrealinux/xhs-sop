"""把 4 份人群 json + 旧两品的正文表拼成 xlsx。"""
import glob
import json
import os
import re

from openpyxl import Workbook, load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
DAYS = ["12-29", "12-30", "12-31", "01-01", "01-02", "01-03", "01-04",
        "01-05", "01-06", "01-07", "01-08", "01-09", "01-10", "01-11"]
WEEK = ["周二", "周三", "周四", "周五", "周六", "周日", "周一"] * 2

notes = []
for path in sorted(glob.glob(os.path.join(HERE, "*_周*.json"))):
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    for n in data["笔记"]:
        n["产品"] = "拼豆挂件" if "拼豆" in data["产品"] else "雪地靴"
        n["周"] = data["周"]
        n["人群"] = data["人群"]
        notes.append(n)

# 每天每个品 4 篇：2 AI图带货 + 2 大字报
for day in DAYS:
    for product in ("拼豆挂件", "雪地靴"):
        got = [n for n in notes if n["日期"] == day and n["产品"] == product]
        assert len(got) == 4, (day, product, len(got))

wb = Workbook()

# 旧两品：每天 1 篇，正文取自各自 笔记.xlsx 的当前人群列（干洗剂=穿德训鞋的人 / 浴室=懒人）
ROOT = os.path.dirname(HERE)


def take_posts(xlsx, col, n=len(DAYS)):
    wb0 = load_workbook(os.path.join(ROOT, xlsx))
    rows = list(wb0["正文"].iter_rows(min_row=2, values_only=True))
    out = []
    for r in rows[:n]:
        body = (r[col] or "").strip()
        assert body, (xlsx, col, len(out))
        first = body.splitlines()[0].strip().strip("【】")
        out.append({"标题": first, "正文": body})
    assert len(out) == n, (xlsx, len(out))
    return out


DRYER_GROUPS = [
    "#麂皮绒鞋子怎么清洗 #麂皮鞋怎么清洗 #翻毛皮的鞋子怎么清洗 #翻毛皮清洁剂 #刷鞋怎么刷干净 #刷鞋",
    "#翻毛皮的鞋面脏了怎么清理 #翻毛皮的鞋子怎么打理 #麂皮绒鞋子清洗 #刷鞋清洁剂推荐 #怎么刷鞋 #ugg雪地靴清洗 #晒鞋子怎么能避免发黄",
    "#麂皮鞋怎么清洗 #翻毛皮的鞋子怎么清洗 #刷鞋怎么刷干净 #雪地靴怎么清洗",
    "#麂皮绒鞋子怎么清洗 #麂皮鞋怎么清洗 #翻毛皮的鞋子怎么打理 #麂皮绒鞋子清洗 #刷鞋 #刷鞋清洁剂推荐 #晒鞋子神器",
    "#翻毛皮的鞋子怎么清洗 #翻毛皮清洁剂 #刷鞋清洁剂推荐 #怎么刷鞋",
    "#麂皮鞋怎么清洗 #翻毛皮的鞋子怎么清洗 #翻毛皮清洁剂 #刷鞋怎么刷干净 #刷鞋 #晒鞋子怎么能避免发黄",
    "#麂皮绒鞋子怎么清洗 #麂皮鞋怎么清洗 #翻毛皮的鞋子怎么清洗 #怎么刷鞋 #ugg雪地靴清洗",
    "#翻毛皮清洁剂 #翻毛皮的鞋面脏了怎么清理 #翻毛皮的鞋子怎么打理 #刷鞋 #晒鞋子神器",
    "#翻毛皮的鞋子怎么打理 #麂皮绒鞋子清洗 #刷鞋怎么刷干净 #雪地靴怎么清洗",
    "#刷鞋怎么刷干净 #刷鞋 #刷鞋清洁剂推荐 #麂皮绒鞋子怎么清洗 #晒鞋子怎么能避免发黄",
    "#刷鞋清洁剂推荐 #怎么刷鞋 #ugg雪地靴清洗 #翻毛皮的鞋子怎么清洗 #翻毛皮清洁剂",
]


def bath_groups():
    wb0 = load_workbook(os.path.join(ROOT, "浴室清洁剂_笔记.xlsx"))
    rows = list(wb0["话题"].iter_rows(min_row=3, values_only=True))
    return [str(r[1]).strip() for r in rows if r[1]]


dryer = take_posts("绒皮干洗剂_笔记.xlsx", 1)
bath = take_posts("浴室清洁剂_笔记.xlsx", 1)
bath_g = bath_groups()
for i, p in enumerate(dryer):
    p["话题"] = DRYER_GROUPS[i % len(DRYER_GROUPS)]
for i, p in enumerate(bath):
    p["话题"] = bath_g[i % len(bath_g)]

wb = Workbook()

ws = wb.active
ws.title = "排期"
ws.append(["日期", "星期", "周次", "账号A（拼豆4 + 绒皮干洗剂1 = 5篇）", "账号B（雪地靴4 + 浴室清洁剂1 = 5篇）"])
for i, day in enumerate(DAYS):
    week = "第1周" if i < 7 else "第2周"
    ws.append([day, WEEK[i], week,
               "拼豆 2 AI图 + 2 大字报；绒皮干洗剂：" + dryer[i]["标题"],
               "雪地靴 2 AI图 + 2 大字报；浴室清洁剂：" + bath[i]["标题"]])

for title in ("拼豆挂件", "雪地靴"):
    ws = wb.create_sheet(title)
    ws.append(["日期", "周", "人群", "类型", "封面", "标题", "正文", "话题"])
    rows = sorted([n for n in notes if n["产品"] == title],
                  key=lambda n: (DAYS.index(n["日期"]), n["类型"] == "大字报"))
    for n in rows:
        ws.append([n["日期"], n["周"], n["人群"], n["类型"], n.get("封面", ""),
                   n["标题"], n["正文"], n["话题"]])

ws = wb.create_sheet("话题组")
ws.append(["人群", "日期", "话题"])
seen = set()
for n in sorted(notes, key=lambda n: DAYS.index(n["日期"])):
    if (n["人群"], n["话题"]) in seen:
        continue
    seen.add((n["人群"], n["话题"]))
    ws.append([n["人群"], n["日期"], n["话题"]])

for name, posts, crowd in (("旧品_绒皮干洗剂", dryer, "穿德训鞋的人"),
                           ("旧品_浴室清洁剂", bath, "懒人")):
    ws = wb.create_sheet(name)
    ws.append(["日期", "人群", "类型", "标题", "正文", "话题"])
    for day, p in zip(DAYS, posts):
        ws.append([day, crowd, "AI图带货", p["标题"], p["正文"], p["话题"]])

out = os.path.join(HERE, "双品测品笔记_1229-0111.xlsx")
try:
    wb.save(out)
except PermissionError:
    out = out.replace(".xlsx", "_新.xlsx")
    wb.save(out)
    print("原文件被占用（Excel 开着？），另存为:", out)
print("完成:", out, len(notes) + len(dryer) + len(bath), "篇")
