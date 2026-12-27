#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""为往返工程页面写入“页面标题”：章节页标题 / 内容页顶部标题栏标题。

用户规范（固定）：
  - 内容页标题必须放在页面最上面的“标题栏”里，写入模板原生标题占位符
    （p:ph type="title"，如 flux 模板位于页眉横线上方、Logo 右侧），与模板自带页面
    （如“配色说明”）的标题完全同款；只有模板确实没有顶部标题占位符时，才在顶部标题栏
    位置新建浮动标题。
  - 章节页标题写入章节页原生的“标题占位符”（p:ph type="title"，位于章节编号/红色色带
    内，如 flux 模板 shape-2，frame 377.21 341.41 631.27 68.95）；只有模板章节页没有
    标题占位符时，才在色带上方新建浮动标题。

写入方式：
  pg（内容页，默认 native）：找 `<g ... data-ph-type="title">` 且 frame 顶部 y < 120
      的顶部占位符分组，把 <text> 写进去。样式自动学习模板里已有标题的占位符页
      （flux 为“配色说明”页：x=87.6 y=63.2946 fs=32 bold #404040），学不到时用同一组
      兜底值。找不到顶部占位符则回退为顶部浮动分组（带 bounds）。
  ch（章节页，默认 native）：找 `<g ... data-ph-type="title">` 且 frame 顶部 y >= 200
      的章节页标题占位符分组，把白色粗体 <text> 写进去（默认 fs=42.67=32pt、
      fill=#FFFFFF、bold、左对齐；x=frame.x+9.6，y=frame 垂直中心+fs*0.36 基线，
      等效于版式 anchor=ctr 的垂直居中）。旧的色带上方浮动标题会自动清除并迁移；
      找不到章节页标题占位符才回退为色带上方浮动分组（带 bounds）。

用法：
  python3 add_titles.py <工程目录> <titles.json> [--replace]

titles.json：
{
  "titles": [
    {"svg": "slide_03.svg", "kind": "ch", "title": "调研概况"},
    {"svg": "slide_17.svg", "kind": "pg", "title": "客户画像：……"},
    {"svg": "slide_14.svg", "kind": "pg", "title": "……", "style": {"y": 62.5}}
  ]
}
顶层可用 "ch"（章节页无占位符时的浮动回退参数）/ "pg_fallback" 覆盖默认参数；
单页可用 "style" 覆盖任意字段（x,y,fs,fill,bold,anchor,bounds）。--replace：已有标题
（page-title 分组或占位符内已写入的标题）先清除再重写；不加时已有标题的页会 SKIP。

注意：导出后请再运行 finalize_titles.py <pptx> <工程目录>，把往返导出器给标题占位符
（内容页顶部 / 章节页）写入的硬编码 bodyPr/xfrm 还原成模板原生的极简写法
（<a:bodyPr/> 继承母版），保证在 PowerPoint 里编辑时换行/字号/居中行为与模板一致。
"""
import json
import re
import sys
from pathlib import Path

DEFAULTS = {
    # 章节页标题“无占位符回退”：章节编号/红色色带上方（浮动，带 bounds 供检查器校验）
    "ch": {"x": 386.81, "y": 300, "fs": 40, "fill": "#262626", "bold": True,
           "anchor": "start", "bounds": "382 260 640 56"},
    # 内容页顶部标题栏：原生占位符不存在时的回退位置（Logo 右侧、页眉线上方）
    "pg_fallback": {"x": 96, "y": 63, "fs": 32, "fill": "#404040", "bold": True,
                    "anchor": "start", "bounds": "92 26 1100 48"},
}
# flux 模板原生标题占位符的样式（从模板“配色说明”页学不到样本时的兜底）
PG_NATIVE_FALLBACK = {"x": 87.6, "y": 63.29459318, "fs": 32, "fill": "#404040",
                      "bold": True, "anchor": "start"}
# flux 模板章节页原生标题占位符（shape-2，色带内）样式：32pt 白色粗体、左对齐、垂直居中
CH_NATIVE_FALLBACK = {"fs": 42.67, "fill": "#FFFFFF", "bold": True, "anchor": "start"}
CH_PAD_X = 9.6           # 占位符左边距（0.1in），使文字左端与色带内文字对齐
BASELINE_OFFSET = 0.36   # 近似垂直居中：基线 = frame 中心 + fs*0.36
TOP_PLACEHOLDER_MAX_Y = 120     # frame 顶部 y < 此值：内容页顶部标题栏占位符
CHAPTER_PLACEHOLDER_MIN_Y = 200  # frame 顶部 y >= 此值：章节页标题占位符
OLD_GROUP = re.compile(r'\s*<g id="page-title"[^>]*>.*?</g>', re.S)
TITLE_G = re.compile(r'(<g\b[^>]*\bdata-ph-type="title"[^>]*>)(.*?)(</g>)', re.S)
ATTR = re.compile(r'([\w:-]+)\s*=\s*"([^"]*)"')
TEXT_EL = re.compile(r'<text\b[^>]*>.*?</text>\s*', re.S)


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _fmt(v):
    return ("%.8f" % float(v)).rstrip("0").rstrip(".")


def _frame(attrs):
    """解析 data-pptx-frame="x y w h"，返回 [x, y, w, h] 或 None。"""
    m = re.search(r'data-pptx-frame="([^"]+)"', attrs)
    if not m:
        return None
    try:
        parts = [float(v) for v in m.group(1).split()]
    except ValueError:
        return None
    return parts if len(parts) >= 4 else None


def find_top_title_placeholder(svg):
    """返回页面顶部（frame y < 120）的原生标题占位符分组匹配；没有返回 None。"""
    for m in TITLE_G.finditer(svg):
        fr = _frame(m.group(1))
        if fr is not None and fr[1] < TOP_PLACEHOLDER_MAX_Y:
            return m
    return None


def find_chapter_title_placeholder(svg):
    """返回章节页（frame y >= 200，不在顶部）的原生标题占位符分组匹配；没有返回 None。"""
    for m in TITLE_G.finditer(svg):
        fr = _frame(m.group(1))
        if fr is not None and fr[1] >= CHAPTER_PLACEHOLDER_MIN_Y:
            return m
    return None


def learn_native_title_style(flat, skip_files):
    """从模板里已经写有标题的原生占位符（如 flux 的“配色说明”页）学习标题样式。"""
    for p in sorted(flat.glob("*.svg")):
        if p.name in skip_files:
            continue
        svg = p.read_text(encoding="utf-8")
        m = find_top_title_placeholder(svg)
        if not m:
            continue
        tm = re.search(r'<text\b([^>]*)>(.*?)</text>', m.group(2), re.S)
        if not tm or not re.sub(r"<[^>]+>", "", tm.group(2)).strip():
            continue
        a = dict(ATTR.findall(tm.group(1)))
        try:
            return {
                "x": float(a.get("x")), "y": float(a.get("y")),
                "fs": float(a.get("font-size")),
                "fill": a.get("fill") or "#404040",
                "bold": a.get("font-weight", "") in ("bold", "700"),
                "anchor": a.get("text-anchor", "start"),
            }
        except (TypeError, ValueError):
            continue
    return None


def text_element(p, title):
    weight = ' font-weight="bold"' if p.get("bold", True) else ""
    return ('<text x="%s" y="%s" text-anchor="%s" xml:space="preserve" font-size="%s" '
            'fill="%s"%s data-pptx-text-baseline="metrics-v1">%s</text>'
            % (_fmt(p["x"]), _fmt(p["y"]), p.get("anchor", "start"),
               _fmt(p["fs"]), p["fill"], weight, esc(title)))


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    replace = "--replace" in sys.argv[1:]
    if len(args) < 2:
        print(__doc__)
        return
    proj = Path(args[0]).resolve()
    spec = json.loads(Path(args[1]).read_text(encoding="utf-8"))
    flat = proj / "authoring-svg-flat"
    titles = spec.get("titles") or []
    if not titles:
        print("titles.json 中没有 titles 列表。")
        sys.exit(2)

    conf = {k: dict(v) for k, v in DEFAULTS.items()}
    for k in DEFAULTS:
        conf[k].update({kk: vv for kk, vv in (spec.get(k) or {}).items() if kk in conf[k]})
    native = learn_native_title_style(flat, {it["svg"] for it in titles}) or dict(PG_NATIVE_FALLBACK)

    done = 0
    for it in titles:
        svg_path = flat / it["svg"]
        if not svg_path.exists():
            print("MISS: 文件不存在 %s" % it["svg"])
            sys.exit(1)
        kind = it.get("kind", "pg")
        if kind not in ("ch", "pg"):
            print("MISS: 未知 kind=%r（可用 ch / pg）" % kind)
            sys.exit(1)
        svg = svg_path.read_text(encoding="utf-8")
        style = it.get("style") or {}

        if kind == "ch":
            # ---- 章节页：优先写入章节页原生标题占位符（色带内 shape-2）----
            ph = find_chapter_title_placeholder(svg)
            has_old = '<g id="page-title"' in svg
            if ph:
                tm = re.search(r'<text\b[^>]*>(.*?)</text>', ph.group(2), re.S)
                has_ph_text = bool(tm and re.sub(r"<[^>]+>", "", tm.group(1)).strip())
                if has_ph_text and not replace:
                    print("SKIP %-18s 已有章节页标题（加 --replace 可覆盖）" % it["svg"])
                    continue
                fr = _frame(ph.group(1)) or [0.0, 0.0, 0.0, 0.0]
                p = dict(CH_NATIVE_FALLBACK)
                fs = float(style.get("fs", p["fs"]))
                p["fs"] = fs
                p["x"] = style.get("x", fr[0] + CH_PAD_X)
                p["y"] = style.get("y", round(fr[1] + fr[3] / 2.0 + fs * BASELINE_OFFSET, 2))
                p.update({k: v for k, v in style.items()
                          if k not in ("x", "y", "bounds")})
                if has_old:
                    svg = OLD_GROUP.sub("", svg)  # 旧的色带上方浮动标题自动迁移
                ph = find_chapter_title_placeholder(svg)
                head, body, tail = ph.group(1), ph.group(2), ph.group(3)
                body = TEXT_EL.sub("", body).rstrip()
                new_body = body + "\n" + text_element(p, it["title"]) + "\n"
                svg = svg[:ph.start()] + head + new_body + tail + svg[ph.end():]
                svg_path.write_text(svg, encoding="utf-8", newline="")
                gid = re.search(r'id="([^"]+)"', head)
                print("TITLE %-18s [ch 章节页·原生占位符 %s] %s"
                      % (it["svg"], gid.group(1) if gid else "title", it["title"]))
                done += 1
                continue

            # 模板章节页没有标题占位符 → 回退：色带上方浮动分组（带 bounds）
            p = dict(conf["ch"])
            p.update(style)
            if has_old and not replace:
                print("SKIP %-18s 已有 page-title（加 --replace 可覆盖）" % it["svg"])
                continue
            if has_old:
                svg = OLD_GROUP.sub("", svg)
            group = ('<g id="page-title" data-pptx-bounds="%s">\n%s\n</g>\n'
                     % (p["bounds"], text_element(p, it["title"])))
            svg = svg.rstrip()
            assert svg.endswith("</svg>")
            svg = svg[:-len("</svg>")] + group + "</svg>\n"
            svg_path.write_text(svg, encoding="utf-8", newline="")
            print("TITLE %-18s [ch 章节页·浮动回退] %s" % (it["svg"], it["title"]))
            done += 1
            continue

        # ---- kind == "pg"：内容页，优先写入顶部原生标题占位符 ----
        ph = find_top_title_placeholder(svg)
        has_old_group = '<g id="page-title"' in svg
        if ph:
            tm = re.search(r'<text\b[^>]*>(.*?)</text>', ph.group(2), re.S)
            has_ph_text = bool(tm and re.sub(r"<[^>]+>", "", tm.group(1)).strip())
            if has_ph_text and not replace:
                print("SKIP %-18s 已有标题（加 --replace 可覆盖）" % it["svg"])
                continue
            # 旧式浮动标题（page-title 分组）会自动迁移进顶部占位符
            p = dict(native)
            p.update(style)
            svg = OLD_GROUP.sub("", svg)
            ph = find_top_title_placeholder(svg)
            head, body, tail = ph.group(1), ph.group(2), ph.group(3)
            body = TEXT_EL.sub("", body).rstrip()
            new_body = body + "\n" + text_element(p, it["title"]) + "\n"
            svg = svg[:ph.start()] + head + new_body + tail + svg[ph.end():]
            svg_path.write_text(svg, encoding="utf-8", newline="")
            gid = re.search(r'id="([^"]+)"', head)
            print("TITLE %-18s [pg 顶部标题栏·原生占位符 %s] %s"
                  % (it["svg"], gid.group(1) if gid else "title", it["title"]))
            done += 1
            continue

        # 模板没有顶部标题占位符 → 顶部标题栏位置新建浮动分组（带 bounds）
        p = dict(conf["pg_fallback"])
        p.update(style)
        if has_old_group and not replace:
            print("SKIP %-18s 已有 page-title（加 --replace 可覆盖）" % it["svg"])
            continue
        if has_old_group:
            svg = OLD_GROUP.sub("", svg)
        group = ('<g id="page-title" data-pptx-bounds="%s">\n%s\n</g>\n'
                 % (p["bounds"], text_element(p, it["title"])))
        svg = svg.rstrip()
        assert svg.endswith("</svg>")
        svg = svg[:-len("</svg>")] + group + "</svg>\n"
        svg_path.write_text(svg, encoding="utf-8", newline="")
        print("TITLE %-18s [pg 顶部标题栏·浮动回退] %s" % (it["svg"], it["title"]))
        done += 1

    print("\n已写入 %d 页标题。" % done)


if __name__ == "__main__":
    main()
