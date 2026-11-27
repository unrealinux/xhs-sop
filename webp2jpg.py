# -*- coding: utf-8 -*-
"""webp → jpg 批量转换（递归子目录）。

用法:
    py webp2jpg.py                      # 转换当前目录
    py webp2jpg.py 20261126产品评论      # 转换指定目录
    py webp2jpg.py . --quality 95       # 指定 jpg 质量（默认 92）
    py webp2jpg.py . --delete           # 转换成功后删掉原 webp

规则:
- 保留原 webp，除非加 --delete
- 同名 jpg 已存在则跳过，不覆盖
- 透明通道自动铺白底（webp 带 alpha 时直接存 jpg 会变黑）
- 动图 webp 只转第一帧
"""
import argparse
import os
import sys

from PIL import Image

WEBP_EXT = ".webp"


def convert_one(src, quality=92):
    """转一个文件，返回 (jpg 路径, 说明)。抛异常表示失败。"""
    dst = os.path.splitext(src)[0] + ".jpg"
    if os.path.exists(dst):
        return dst, "已存在，跳过"
    im = Image.open(src)
    if im.mode in ("RGBA", "LA", "P"):
        # 透明通道：先铺白底再转，否则透明区域会变黑
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    im.save(dst, "JPEG", quality=quality, optimize=True)
    note = "动图，只转第一帧" if getattr(Image.open(src), "n_frames", 1) > 1 else ""
    return dst, note


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("target", nargs="?", default=".", help="目录，默认当前目录")
    ap.add_argument("--quality", type=int, default=92, help="jpg 质量，默认 92")
    ap.add_argument("--delete", action="store_true", help="转换成功后删掉原 webp")
    a = ap.parse_args()

    root = os.path.abspath(a.target)
    if not os.path.isdir(root):
        sys.exit("不是目录: " + root)

    sources = []
    for dirpath, _, names in os.walk(root):
        for n in names:
            if n.lower().endswith(WEBP_EXT):
                sources.append(os.path.join(dirpath, n))

    if not sources:
        print("没有找到 webp 文件:", root)
        return

    ok, skipped, failed = [], [], []
    for src in sorted(sources):
        try:
            dst, note = convert_one(src, a.quality)
        except Exception as e:
            failed.append((src, f"{type(e).__name__}: {e}"))
            continue
        rel = os.path.relpath(dst, root)
        if "跳过" in note:
            skipped.append(rel)
            print(f"  -  {rel}（{note}）")
            continue
        ok.append(rel)
        print(f"  ✓  {rel}{'（' + note + '）' if note else ''}")

    # 只有全部成功的才删（跳过的不算失败，原图保留）
    deleted = 0
    if a.delete:
        for src in sources:
            dst = os.path.splitext(src)[0] + ".jpg"
            if os.path.exists(dst):
                try:
                    os.remove(src)
                    deleted += 1
                except OSError as e:
                    failed.append((src, f"删除失败: {e}"))

    print(f"\n目录: {root}")
    print(f"转换 {len(ok)} 个，跳过 {len(skipped)} 个（同名 jpg 已存在）"
          + (f"，删除原 webp {deleted} 个" if a.delete else "，原 webp 保留"))
    if failed:
        print(f"失败 {len(failed)} 个:")
        for f, why in failed:
            print(f"  ✗ {os.path.relpath(f, root)} -> {why}")
        sys.exit(1)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    main()
