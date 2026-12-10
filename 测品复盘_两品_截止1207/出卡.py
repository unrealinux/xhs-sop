# -*- coding: utf-8 -*-
"""两品合并测品复盘卡：A5 一页，出 png + pdf + 同名 md。复用「新手测品复盘」的样式与本机浏览器出图。"""
import os, sys, html, pathlib, tempfile

HERE = pathlib.Path(__file__).resolve().parent
S = pathlib.Path(os.path.expanduser('~/.agents/skills/新手测品复盘/scripts'))
PUB = S.parent.parent / '新手公用数据'
sys.path.insert(0, str(PUB))
sys.path.insert(0, str(S))
import 平台                      # noqa: E402
import card                      # noqa: E402  复用 FONTS / CARD_CSS / e，只读不改

e = html.escape
ROWS = [
    ('开始测', '12-04（第 4 天）', '12-04（第 4 天）'),
    ('发了', '16 篇', '13 篇'),
    ('小眼睛', '合计 3 · 中位 0', '合计 1 · 中位 0'),
    ('出单', '0 单', '0 单'),
    ('第 1 周人群', '租房的人', '送礼的人'),
    ('第 2 周人群', '懒人', '香薰党'),
    ('judge 结论', '继续测（换人群）', '继续测（换人群）'),
]
BLOCK = [
    ('29 篇合计 4 阅读', '两个品都没进推荐池。'),
    ('今天出了第 1 单', '落在没出卡的绒皮干洗剂：20 篇 40 阅读、12-04 那篇 3 阅读带 1 单。号能出单。'),
    ('1 篇挂错商品', '浴室清洁剂里那篇「送人不用猜口味的蜡烛」是蜡烛标题。'),
]
TODO = [
    ('浴室清洁剂', '懒人 ／ 淋浴房 ／ 每天 2 篇 ／ 写「玻璃、花洒」'),
    ('圣诞蜡烛', '香薰党 ／ 卧室、衣柜 ／ 每天 2 篇 ／ 写「蜡烛、房间」'),
    ('两个都做', '先换首图重发 2 天；阅读过 20/篇再谈换人群，过不了是封面问题。'),
]
MY_CSS = """
.cmp{width:100%;border-collapse:collapse;font-size:9.6pt}
.cmp th,.cmp td{border-bottom:.3mm solid var(--silver-line);padding:1.6mm 1mm;text-align:left;vertical-align:top}
.cmp th{font-weight:700;font-size:8.6pt;color:#fff;background:var(--red)}
.cmp th:first-child{background:var(--red-deep);width:27%}
.cmp td:first-child{font-family:var(--serif);font-weight:700;color:var(--red-deep);width:27%;font-size:9pt}
.cmp td:nth-child(3){border-left:.3mm solid var(--silver-line);padding-left:2.2mm}
.cmp th:nth-child(3){border-left:.3mm solid var(--silver-line)}
.blk{margin-top:4mm}
.blk .it{display:flex;gap:2.4mm;padding:1.2mm 0;border-bottom:.3mm dotted var(--silver-line);font-size:9pt;line-height:1.45}
.blk .it b{color:var(--red);flex-shrink:0;font-size:9pt}
.blk .it span{color:var(--ink-2)}
.todo .it2{display:flex;gap:2.6mm;padding:1.5mm 0;border-bottom:.3mm solid var(--silver-line);font-size:9pt;line-height:1.5}
.todo .it2 em{font-family:var(--serif);font-style:normal;font-weight:700;color:var(--navy);flex-shrink:0;width:26mm}
.cs{margin-top:4mm;border:.45mm solid var(--navy);border-radius:1.4mm;overflow:hidden}
.cs-h{background:var(--navy);color:#fff;padding:1.4mm 2.8mm;font-size:10pt;font-weight:700}
.cs-b{padding:2mm 2.8mm;font-size:9pt;line-height:1.55;color:var(--ink-2);background:var(--navy-pale)}
"""


def page():
    rows = ''.join(f'<tr><td>{e(k)}</td><td>{e(a)}</td><td>{e(b)}</td></tr>' for k, a, b in ROWS)
    blk = ''.join(f'<div class="it"><b>{e(k)}</b><span>{e(v)}</span></div>' for k, v in BLOCK)
    todo = ''.join(f'<div class="it2"><em>{e(k)}</em><span>{e(v)}</span></div>' for k, v in TODO)
    return f'''<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>测品复盘卡（两品）</title>{card.FONTS}
<style>{card.load_css()}{card.CARD_CSS}{MY_CSS}</style></head><body><div class="card slim">
<div class="head"><div class="meta"><span>银河 · 小红书电商</span><span>新手 · 测品</span></div>
<div class="title"><h1>测品复盘卡</h1><span class="sub">两品合并 · 第 1 周 · 12.04–12.07</span></div></div>
<div class="body">
<div class="tp-sit"><div class="sec-h">这周情况</div>
<table class="cmp"><tr><th>项目</th><th>浴室清洁剂</th><th>圣诞蜡烛</th></tr>{rows}</table></div>
<div class="blk"><div class="sec-h">共同卡点</div>{blk}</div>
<div class="todo"><div class="sec-h">下周做什么</div>{todo}</div>
<div class="cs"><div class="cs-h">结论：两个品都继续测，第 2 周换人群</div>
<div class="cs-b">先换首图重发，阅读过 20/篇再谈换人群；曝光没起来时人群测不出来。绒皮干洗剂已开单，另有单独卡。</div></div>
</div>
<div class="foot"><span class="tag">数据截至 12-07</span><span class="src">{card.STAR}——《银河的小红书课程》</span></div>
</div></body></html>'''


def md():
    t = ['# 两个产品测品复盘（12-04～12-07，共 4 天）', '',
         '> 数据来源：千帆后台「商品笔记数据」2026-12-04～12-07，脚本只读读出；'
         '测品卡：`桌面\\浴室清洁剂_测品卡`、`桌面\\圣诞蜡烛_测品卡`。第 1 周还没走完（到 12-10）。', '',
         '## 数字', '', '| 项目 | 浴室清洁剂 | 圣诞蜡烛 |', '|---|---|---|']
    t += [f'| {k} | {a} | {b} |' for k, a, b in ROWS]
    t += ['', '## 共同卡点', ''] + [f'- **{k}** — {v}' for k, v in BLOCK]
    t += ['', '## 下周做什么', ''] + [f'{i+1}. **{k}**：{v}' for i, (k, v) in enumerate(TODO)]
    t += ['', '## 结论', '',
          '两个品 judge 都判「继续测（第 2 周换人群）」。但曝光是 0–1 阅读，',
          '换人群前先把首图换掉重发，跑 2 天看阅读能不能过 20/篇。', '',
          '## 出单', '',
          '12-07 出了第 1 单，落在**绒皮干洗剂**（这次没出卡的那个品）：',
          '12-04 02:09 发的「30+一瓶沉甸甸。。。竟是翻毛皮清洁剂」，阅读 3，带 1 单。',
          '这个品 20 篇合计 40 阅读 —— 号能出单，说明问题在这两个品的封面和选题。', '',
          '## 单款明细', '',
          '浴室清洁剂 16 篇，阅读合计 3，最高 1。圣诞蜡烛 13 篇，阅读合计 1，最高 1。']
    return '\n'.join(t) + '\n'


def main():
    s = page()
    tmp = pathlib.Path(tempfile.mkdtemp(prefix='liangpin_'))
    h = tmp / 'c.html'
    h.write_text(s, encoding='utf-8')
    png, pdf = HERE / '测品复盘卡_两品_第1周_1204-1207.png', HERE / '测品复盘卡_两品_第1周_1204-1207.pdf'
    ok, why = 平台.shoot(h, png, pdf, (559, 794))
    if not ok:
        (HERE / '测品复盘卡_两品.html').write_text(s, encoding='utf-8')
        sys.exit(f'✗ 出图失败：{why}；html 已留在 {HERE}')
    (HERE / '复盘.md').write_text(md(), encoding='utf-8')
    print('出卡', png)
    print('出卡', pdf)
    print('出文', HERE / '复盘.md')


if __name__ == '__main__':
    main()
