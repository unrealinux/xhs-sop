# -*- coding: utf-8 -*-
"""把银河广场导出转成选品 Skill 认的 7 列加购表（只改列名，不改数据）。"""
import openpyxl

SRC = "选品广场-1230.xlsx"
DST = "选品广场-1230_加购表.xlsx"

wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb[wb.sheetnames[0]]
src_hdr = [c.value for c in ws[1]]

MAP = {
    "产品名": "商品名称",
    "链接": "商品链接",
    "到手价": "价格",
    "24小时加购": "24h加购",
    "总销量": "销量",
    "店铺粉丝": "店铺粉丝",
}
idx = {MAP[h]: i for i, h in enumerate(src_hdr) if h in MAP}
print("映射:", {k: src_hdr[v] for k, v in idx.items()})

out_wb = openpyxl.Workbook()
out = out_wb.active
out.title = "加购表"
cols = ["商品名称", "商品链接", "价格", "24h加购", "销量", "店铺名称", "店铺粉丝"]
out.append(cols)
n = 0
for row in ws.iter_rows(min_row=2, values_only=True):
    if not row or not row[idx["商品名称"]]:
        continue
    out.append([row[idx[c]] if c in idx else None for c in cols])
    n += 1
out_wb.save(DST)
print("写出", DST, n, "行")
