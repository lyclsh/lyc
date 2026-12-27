#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""列出一个往返工程里各 SVG 页面的文本槽（文本框、位置、字号、所属 frame），
供编写 edits.json（文字替换表）与 titles.json（新增标题表）时定位。

用法：
  python3 inspect.py <工程目录>                     # 列出全部页
  python3 inspect.py <工程目录> --only 15,9,07      # 只看指定页（slide 编号）
  python3 inspect.py <工程目录> --only chapter_03   # 也可按文件名
  python3 inspect.py <工程目录> --all               # 连页脚文字一起显示
"""
import re
import sys
from pathlib import Path

TOKEN = re.compile(r'<g\b([^>]*)>|</g>|<text\b([^>]*)>(.*?)</text>', re.S)
ATTR = re.compile(r'([\w:-]+)\s*=\s*"([^"]*)"')


def flatten(body):
    """把 <text> 的 body 还原成逻辑行列表。"""
    parts = re.split(r'<tspan[^>]*data-paragraph-line-break="1"[^>]*>', body)
    lines = [re.sub(r'<[^>]+>', '', p).strip() for p in parts]
    return [l for l in lines if l]


def collect(svg_text):
    out, stack = [], []
    for m in TOKEN.finditer(svg_text):
        g_attrs, t_attrs, t_body = m.group(1), m.group(2), m.group(3)
        if g_attrs is not None:
            self_close = g_attrs.rstrip().endswith("/")
            attrs = dict(ATTR.findall(g_attrs))
            frame = attrs.get("data-pptx-frame") or attrs.get("data-pptx-bounds")
            stack.append(None if self_close else (frame, attrs.get("id", ""), attrs.get("data-ph-type", "")))
        elif m.group(0) == "</g>":
            if stack:
                stack.pop()
        else:
            attrs = dict(ATTR.findall(t_attrs or ""))
            frame, gid, ph = None, "", ""
            for f, g, p in reversed(stack):
                if f:
                    frame, gid, ph = f, g, p
                    break
            out.append({
                "index": len(out),
                "x": float(attrs.get("x", 0)),
                "y": float(attrs.get("y", 0)),
                "fs": float(attrs.get("font-size", 0)),
                "fill": attrs.get("fill", ""),
                "anchor": attrs.get("text-anchor", "start"),
                "bold": attrs.get("font-weight", "") in ("bold", "700"),
                "frame": frame,
                "gid": gid,
                "ph": ph,
                "lines": flatten(t_body or ""),
            })
    return out


def want(f, only):
    if not only:
        return True
    stem = f.stem
    for o in only:
        if o == stem:
            return True
        if stem.startswith("slide_"):
            try:
                if int(o) == int(stem.split("_")[1]):
                    return True
            except ValueError:
                pass
    return False


def main():
    args = sys.argv[1:]
    if not args or args[0] in ("-h", "--help"):
        print(__doc__)
        return
    proj = Path(args[0]).resolve()
    only = None
    if "--only" in args:
        only = [s.strip() for s in args[args.index("--only") + 1].split(",") if s.strip()]
    show_all = "--all" in args
    flat = proj / "authoring-svg-flat"
    if not flat.is_dir():
        print("找不到 %s，请确认工程目录已导入。" % flat)
        sys.exit(2)
    files = sorted(flat.glob("slide_*.svg"), key=lambda p: int(re.findall(r"\d+", p.stem)[0]))
    files += sorted(p for p in flat.glob("*.svg") if not p.name.startswith("slide_"))
    for f in files:
        if not want(f, only):
            continue
        items = collect(f.read_text(encoding="utf-8"))
        print("=" * 100)
        print("## %s  （%d 个文本）" % (f.name, len(items)))
        for it in items:
            text = " / ".join(it["lines"])
            if not show_all and ("富勒科技" in text or "www.flux" in text or "©" in text):
                continue
            frame = ("frame[%s]" % it["frame"].replace(" ", ",")) if it["frame"] else "no-frame"
            tag = "TITLE " if (it["gid"] == "page-title" or it["ph"] == "title") else ""
            print("  #%-2d %s(x=%g,y=%g fs=%g %s %s %s) %s  \"%s\"" % (
                it["index"], tag, it["x"], it["y"], it["fs"],
                "bold" if it["bold"] else "normal", it["fill"] or "-", it["anchor"], frame, text))


if __name__ == "__main__":
    main()
