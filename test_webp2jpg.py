# -*- coding: utf-8 -*-
"""webp2jpg.py 自检：透明通道、跳过已存在、批量、删除开关。

跑法: py test_webp2jpg.py
"""
import os
import shutil
import sys
import tempfile

from PIL import Image

import webp2jpg

FAILS = []


def check(label, got, want):
    ok = got == want
    if not ok:
        FAILS.append(f"{label}: 得到 {got!r}，期望 {want!r}")
    print(f"  {'OK ' if ok else 'FAIL'} {label:<38} {got!r}")


def make_webp(path, mode="RGB", size=(60, 80), color=(200, 30, 30, 255), frames=1):
    im = Image.new(mode if mode != "P" else "RGB", size, color if mode != "P" else color[:3])
    im.save(path, "WEBP")


def main():
    tmp = tempfile.mkdtemp()
    sub = os.path.join(tmp, "子目录")
    os.makedirs(sub)
    try:
        # 普通 RGB
        make_webp(os.path.join(tmp, "a.webp"))
        # 带透明通道：转完中心点必须是白的，不能是黑的
        im = Image.new("RGBA", (40, 40), (0, 0, 0, 0))
        im.save(os.path.join(tmp, "alpha.webp"), "WEBP")
        # 子目录里的一个
        make_webp(os.path.join(sub, "b.webp"))
        # 已有同名 jpg：应该跳过，不覆盖
        make_webp(os.path.join(tmp, "exists.webp"))
        Image.new("RGB", (10, 10), (1, 2, 3)).save(os.path.join(tmp, "exists.jpg"), "JPEG")

        print("单个转换")
        dst, note = webp2jpg.convert_one(os.path.join(tmp, "a.webp"))
        check("a.webp 生成 a.jpg", os.path.isfile(dst), True)
        check("a.jpg 尺寸", Image.open(dst).size, (60, 80))
        check("a.jpg 不是透明模式", Image.open(dst).mode, "RGB")

        print("透明通道铺白底")
        dst2, _ = webp2jpg.convert_one(os.path.join(tmp, "alpha.webp"))
        px = Image.open(dst2).convert("RGB").getpixel((20, 20))
        check("全透明图转完是白色", px, (255, 255, 255))

        print("已存在则跳过")
        before = os.path.getmtime(os.path.join(tmp, "exists.jpg"))
        dst3, note3 = webp2jpg.convert_one(os.path.join(tmp, "exists.webp"))
        check("返回值说明", "跳过" in note3, True)
        check("原 jpg 未被覆盖", os.path.getmtime(os.path.join(tmp, "exists.jpg")), before)

        print("递归 + quality + 原图保留")
        sys.argv = ["webp2jpg.py", tmp, "--quality", "80"]
        webp2jpg.main()
        check("子目录 b.webp 已转", os.path.isfile(os.path.join(sub, "b.jpg")), True)
        check("原 webp 保留", os.path.isfile(os.path.join(tmp, "a.webp")), True)

        print("--delete 删原图")
        sys.argv = ["webp2jpg.py", tmp, "--delete"]
        webp2jpg.main()
        check("a.webp 已删", os.path.isfile(os.path.join(tmp, "a.webp")), False)
        check("a.jpg 还在", os.path.isfile(os.path.join(tmp, "a.jpg")), True)
        check("子目录 b.webp 已删", os.path.isfile(os.path.join(sub, "b.webp")), False)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    if FAILS:
        print(f"❌ {len(FAILS)} 项不符:")
        for f in FAILS:
            print("   -", f)
        sys.exit(1)
    print("✅ 全部通过")


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    main()
