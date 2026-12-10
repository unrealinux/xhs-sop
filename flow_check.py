# -*- coding: utf-8 -*-
"""工作流节点硬门自检（对应 工作流-完整版.md 第三节）。

用法:
    py flow_check.py N2 24小时加购商品表-20261203_小红书选品.xlsx
    py flow_check.py N4 ~/Desktop/某产品_测品卡/测品卡.json
    py flow_check.py N5 ~/Desktop/某产品_笔记.xlsx
    py flow_check.py N7 复盘.json
    py flow_check.py --selftest          # 用临时假数据自检

退出码 0 = 过，1 = 不过（并列出哪几条不过）。
"""
import argparse
import json
import os
import sys

CONCLUSIONS = {"补执行", "继续测", "留下放大", "淘汰换品"}


def check_n2(path):
    """30 分页里至少有几个品可选。"""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    problems = []
    if not any(s.startswith("30") for s in wb.sheetnames):
        return ["没有「30分」页，不像新手选品脚本的输出"]
    ws = [wb[s] for s in wb.sheetnames if s.startswith("30")][0]
    n = max(ws.max_row - 1, 0)
    if n < 2:
        problems.append(f"30 分只有 {n} 个品，凑不到 2 个品立项（去看 60 分页）")
    return problems


def check_n4(path):
    """测品卡.json：3 个人群，每人群有场景和需求，需求带原样搜索词。"""
    d = json.load(open(path, encoding="utf-8"))
    problems = []
    crowds = d.get("人群") or []
    if len(crowds) != 3:
        problems.append(f"人群 {len(crowds)} 个，手册要求 3 个")
    if not crowds:
        return problems
    if crowds[0].get("来源") != "竞品已爆":
        problems.append("人群 1 应为「竞品已爆」人群（照抄对象）")
    for c in crowds:
        tag = f"人群{c.get('序号', '?')}({c.get('人群', '?')})"
        if not c.get("场景"):
            problems.append(f"{tag} 没写场景")
        needs = c.get("需求") or []
        if not needs:
            problems.append(f"{tag} 没写需求")
        for need in needs:
            if not need.get("搜索词"):
                problems.append(f"{tag} 需求「{need.get('需求', '?')}」没有原样搜索词")
    if not d.get("不能写"):
        problems.append("没填「不能写」（功效词/承诺词禁区）")
    return problems


def check_n5(path):
    """笔记 Excel：四张表都在，标题合计 ≥300 条。"""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    problems = []
    need = {"标题": "标题", "正文": "正文", "话题": "话题", "话题性笔记": "话题性"}
    for key, kw in need.items():
        hit = [s for s in wb.sheetnames if kw in s]
        if not hit:
            problems.append(f"缺「{key}」表")
        elif key == "标题":
            ws = wb[hit[0]]
            rows = 0
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i == 0:
                    continue
                if row and any(v not in (None, "") for v in row):
                    rows += 1
            if rows < 300:
                problems.append(f"标题只有 {rows} 条，手册要求 ≥300")
    return problems


def check_n7(path):
    """复盘 json：结论必须是四种之一。"""
    d = json.load(open(path, encoding="utf-8"))
    v = d.get("结论") or d.get("verdict")
    if v not in CONCLUSIONS:
        return [f"结论是 {v!r}，只能是 {'/'.join(sorted(CONCLUSIONS))} 之一"]
    return []


CHECKS = {"N2": check_n2, "N4": check_n4, "N5": check_n5, "N7": check_n7}


def selftest():
    """假数据自检：每个节点造一份「过」和一份「不过」。"""
    import shutil
    import tempfile
    from openpyxl import Workbook

    tmp = tempfile.mkdtemp()
    fails = []
    try:
        def book(path, sheets):
            wb = Workbook()
            wb.remove(wb.active)
            for name, rows in sheets.items():
                ws = wb.create_sheet(name)
                for r in rows:
                    ws.append(r)
            wb.save(path)

        def j(path, obj):
            json.dump(obj, open(path, "w", encoding="utf-8"), ensure_ascii=False)

        good_card = {"人群": [
            {"序号": 1, "人群": "毛衣党", "来源": "竞品已爆", "场景": ["卧室"],
             "需求": [{"需求": "清洗", "搜索词": ["毛衣怎么洗"]}]},
            {"序号": 2, "人群": "学生", "来源": "竞品没打", "场景": ["宿舍"],
             "需求": [{"需求": "收纳", "搜索词": ["宿舍收纳"]}]},
            {"序号": 3, "人群": "Lo娘", "来源": "竞品没打", "场景": ["卧室"],
             "需求": [{"需求": "护理", "搜索词": ["lo裙怎么洗"]}]},
        ], "不能写": ["杀菌"]}

        cases = [
            ("N2", "过", lambda p: book(p, {"30分 · 先挑": [["a"]] * 5, "60分": [["b"]]}), []),
            ("N2", "不过", lambda p: book(p, {"30分 · 先挑": [["a"]]}), "凑不到 2 个品"),
            ("N4", "过", lambda p: j(p, good_card), []),
            ("N4", "不过", lambda p: j(p, {"人群": good_card["人群"][:2], "不能写": []}), "手册要求 3 个"),
            ("N4", "不过2", lambda p: j(p, {**good_card, "人群": [
                dict(good_card["人群"][0], 场景=[])] + good_card["人群"][1:]}), "没写场景"),
            ("N5", "过", lambda p: book(p, {"标题": [["点", "类", "人群"]] + [["x"]] * 320,
                                             "正文": [["a"]], "话题": [["a"]], "话题性笔记": [["a"]]}), []),
            ("N5", "不过", lambda p: book(p, {"标题": [["点"]] + [["x"]] * 10,
                                            "正文": [["a"]], "话题": [["a"]]}), "缺「话题性笔记」表"),
            ("N7", "过", lambda p: j(p, {"结论": "继续测"}), []),
            ("N7", "不过", lambda p: j(p, {"结论": "再看看"}), "只能是"),
        ]
        for node, tag, make, want in cases:
            ext = ".json" if node in ("N4", "N7") else ".xlsx"
            path = os.path.join(tmp, f"{node}_{tag}{ext}")
            make(path)
            problems = CHECKS[node](path)
            if want == []:
                ok = problems == []
            else:
                ok = any(want in p for p in problems)
            print(f"  {'OK ' if ok else 'FAIL'} {node} {tag:<4} -> {problems or '过'}")
            if not ok:
                fails.append(f"{node} {tag}: 期望包含 {want!r}，实际 {problems!r}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    if fails:
        print("❌ 自检失败:")
        for f in fails:
            print("   -", f)
        sys.exit(1)
    print("✅ 自检通过")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("node", nargs="?", choices=sorted(CHECKS))
    ap.add_argument("path", nargs="?")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()

    if a.selftest:
        selftest()
        return
    if not a.node or not a.path:
        sys.exit("用法: py flow_check.py N2|N4|N5|N7 <文件路径>  或  --selftest")
    if not os.path.exists(os.path.expanduser(a.path)):
        sys.exit(f"文件不存在: {a.path}")

    problems = CHECKS[a.node](os.path.expanduser(a.path))
    if problems:
        print(f"✗ {a.node} 不过，{len(problems)} 条:")
        for p in problems:
            print("   -", p)
        sys.exit(1)
    print(f"✓ {a.node} 过")


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    main()
