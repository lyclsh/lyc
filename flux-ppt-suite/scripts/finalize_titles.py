#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把导出 PPTX 里“写入原生标题占位符”的标题，还原成模板原生的极简写法。

覆盖两类标题占位符（都是 `p:ph type="title"`）：
  - 内容页顶部标题栏占位符（kind="pg"，如 flux 的 shape-4）；
  - 章节页标题占位符（kind="ch"，如 flux 色带内的 shape-2）。

背景：往返导出器（svg_to_pptx --roundtrip）会给带文字的标题占位符写入显式的
`<p:spPr><a:xfrm>…`、`<a:bodyPr wrap="none" anchor="t" …>` 以及写死的 run 属性
（sz/b/color）。渲染位置虽与 SVG 一致，但在 PowerPoint 里再编辑时不会像模板自带
标题那样继承母版/版式（锚点底对齐或垂直居中、自动换行/缩放）。本脚本在导出后把
page_plan 对应页的标题占位符重写为模板自带标题的同款结构：

  <p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>
    <a:rPr lang="zh-CN" altLang="en-US" dirty="0"/><a:t>标题</a:t>
  </a:r></a:p></p:txBody>

只处理 titles.json 里 kind 为 pg/ch 且与占位符当前文字完全一致的页（浮动回退页
没有标题占位符会 SKIP 并提示）；找不到或文字不一致会 SKIP 并提示，不会误改模板
原有标题。

用法：
  python3 finalize_titles.py <导出的pptx> <工程目录> [--out <另存路径>]
工程目录下需有 page_plan.json（输出页 → 源模板页/svg）与 titles.json。
"""
import json
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path

SP_TITLE = re.compile(
    r'<p:sp>(?:(?!</p:sp>).)*?<p:ph type="title"\s*/>(?:(?!</p:sp>).)*?</p:sp>', re.S)
NATIVE_BODY = ('<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>'
               '<a:rPr lang="zh-CN" altLang="en-US" dirty="0"/><a:t>%s</a:t>'
               '</a:r></a:p></p:txBody>')


def page_svg(p):
    if p.get("svg"):
        return p["svg"]
    return "slide_%02d.svg" % int(p["source_slide"])


def main():
    argv = sys.argv[1:]
    out, args, i = None, [], 0
    while i < len(argv):
        if argv[i] == "--out" and i + 1 < len(argv):
            out = Path(argv[i + 1]).resolve()
            i += 2
            continue
        if not argv[i].startswith("--"):
            args.append(argv[i])
        i += 1
    if len(args) < 2:
        print(__doc__)
        return
    pptx = Path(args[0]).resolve()
    proj = Path(args[1]).resolve()
    plan = json.loads((proj / "page_plan.json").read_text(encoding="utf-8"))
    titles = json.loads((proj / "titles.json").read_text(encoding="utf-8")).get("titles") or []
    pages = plan.get("pages") or []
    # svg -> 期望标题（kind=pg 内容页顶部标题 / kind=ch 章节页标题，均为原生占位符）
    want = {}
    for it in titles:
        if it.get("kind", "pg") in ("pg", "ch"):
            want.setdefault(it["svg"], it["title"])
    # 输出页序号（pptx 中 slide{N}.xml） -> 期望标题
    target = {}
    for idx, p in enumerate(pages, start=1):
        svg = page_svg(p)
        if svg in want:
            target[idx] = (svg, want[svg])
    if not target:
        print("[finalize] titles.json 里没有 pg/ch 标题，无需处理。")
        return

    dst = out or pptx.with_name(pptx.stem + ".__fin__.pptx")
    patched, skipped = [], []
    with zipfile.ZipFile(pptx) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            m = re.match(r"ppt/slides/slide(\d+)\.xml$", item.filename)
            if m and int(m.group(1)) in target:
                n = int(m.group(1))
                svg, expect = target[n]
                x = data.decode("utf-8")
                sm = SP_TITLE.search(x)
                if not sm:
                    skipped.append((n, svg, "没有标题占位符（可能是浮动回退页）"))
                else:
                    sp = sm.group(0)
                    raw = "".join(re.findall(r'<a:t>(.*?)</a:t>', sp))
                    if raw.strip() != expect.strip():
                        skipped.append((n, svg, "占位符文字不一致：%r" % raw[:30]))
                    else:
                        nv = re.search(r'<p:nvSpPr>.*?</p:nvSpPr>', sp, re.S).group(0)
                        new = '<p:sp>' + nv + (NATIVE_BODY % raw) + '</p:sp>'
                        x = x[:sm.start()] + new + x[sm.end():]
                        data = x.encode("utf-8")
                        patched.append((n, svg))
            zout.writestr(item, data)
    if out is None:
        os.replace(dst, pptx)
        where = pptx
    else:
        where = dst
    print("[finalize] 已还原原生标题占位符写法 %d 页：%s" % (
        len(patched), ", ".join("slide%d<-%s" % t for t in patched) or "-"))
    for n, svg, why in skipped:
        print("[finalize][SKIP] slide%d (%s)：%s" % (n, svg, why))
    print("[finalize] 输出：%s" % where)


if __name__ == "__main__":
    main()
