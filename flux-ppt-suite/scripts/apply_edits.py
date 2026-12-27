#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按 JSON 编辑表批量替换 authoring SVG 里的文本内容（保留文本框属性与位置）。

编辑表格式（两种写法都支持）：
{
  "edits": [
    {"file": "slide_06.svg", "index": 0, "lines": ["单行文本"]},
    {"file": "slide_15.svg", "match": "各区域库容", "lines": ["第一行", "第二行"]},
    {"file": "slide_08.svg", "match": "待办", "nth": 1, "lines": ["..."]}
  ]
}
也可写成 {"slide_06.svg": [ {...}, ... ]}。

定位规则：
  - index：该 SVG 内第 N 个 <text>（0 起，含页脚与已加的 page-title，可用 inspect.py 查看）
  - match：文本包含该子串；命中多个时必须给 nth（0 起）消歧
  - 同时给 index 与 match 时以 index 为准，并校验旧文本包含 match
lines 为 1 行时写纯文本；多行时自动生成往返引擎要求的 tspan 断行结构。
"""
import json
import re
import sys
from pathlib import Path

TEXT_RE = re.compile(r'<text\b([^>]*)>(.*?)</text>', re.S)


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def flatten(body):
    parts = re.split(r'<tspan[^>]*data-paragraph-line-break="1"[^>]*>', body)
    return " / ".join(re.sub(r'<[^>]+>', '', p).strip() for p in parts).strip()


def build_body(lines):
    lines = [str(x) for x in lines]
    if len(lines) == 1:
        return esc(lines[0])
    body = "<tspan><tspan>%s</tspan></tspan>" % esc(lines[0])
    for l in lines[1:]:
        body += '<tspan data-paragraph-line-break="1">%s</tspan>' % esc(l)
    return body


def norm_edits(data):
    if isinstance(data, list):
        items = data
    elif isinstance(data, dict) and "edits" in data:
        items = data["edits"]
    elif isinstance(data, dict):
        items = []
        for fn, lst in data.items():
            for it in lst:
                it = dict(it)
                it["file"] = fn
                items.append(it)
    else:
        raise ValueError("编辑表格式无法识别")
    for it in items:
        if "file" not in it or "lines" not in it:
            raise ValueError("每条编辑必须含 file 与 lines：%r" % (it,))
        if isinstance(it["lines"], str):
            it["lines"] = [it["lines"]]
        if not it["lines"]:
            raise ValueError("lines 不能为空：%r" % (it,))
    return items


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    flags = {a for a in sys.argv[1:] if a.startswith("--")}
    if not args:
        print(__doc__)
        return
    plan = Path(args[0]).resolve()
    edits = norm_edits(json.loads(plan.read_text(encoding="utf-8")))
    proj = Path(args[1]).resolve() if len(args) > 1 else None
    if proj is None:
        for base in (plan.parent, plan.parent / "projects"):
            hits = list(base.glob("*/authoring-svg-flat"))
            if hits:
                flat = hits[0]
                break
        else:
            print("无法推断工程目录，请把工程目录作为第二个参数传入。")
            sys.exit(2)
    else:
        flat = proj / "authoring-svg-flat"
    dry = "--dry-run" in flags
    files = {}
    errors = 0
    for it in edits:
        fn = it["file"]
        path = flat / fn
        if not path.exists():
            print("MISS: 文件不存在 %s" % fn)
            errors += 1
            continue
        svg = files.get(fn) or path.read_text(encoding="utf-8")
        ms = list(TEXT_RE.finditer(svg))
        target, old_txt = None, ""
        if "index" in it:
            idx = int(it["index"])
            if idx < 0 or idx >= len(ms):
                print("MISS: %s #%d 越界（共 %d 个文本）" % (fn, idx, len(ms)))
                errors += 1
                continue
            target = ms[idx]
            old_txt = flatten(target.group(2))
            if "match" in it and it["match"] not in old_txt:
                print("MISS: %s #%d 旧文本不含 %r，实际为 %r" % (fn, idx, it["match"], old_txt))
                errors += 1
                continue
        else:
            hits = [m for m in ms if it["match"] in flatten(m.group(2))]
            nth = int(it.get("nth", 0))
            if not hits:
                print("MISS: %s 找不到含 %r 的文本" % (fn, it["match"]))
                errors += 1
                continue
            if len(hits) > 1 and "nth" not in it:
                print("AMBIGUOUS: %s %r 命中 %d 处，请给 nth 或改用 index：" % (fn, it["match"], len(hits)))
                for h in hits:
                    print("    ->", flatten(h.group(2))[:60])
                errors += 1
                continue
            if nth >= len(hits):
                print("MISS: %s nth=%d 超出命中数 %d" % (fn, nth, len(hits)))
                errors += 1
                continue
            target = hits[nth]
            old_txt = flatten(target.group(2))
        attrs = target.group(1)
        if it.get("set"):
            for k, v in it["set"].items():
                if re.search(r'\b%s="[^"]*"' % re.escape(k), attrs):
                    attrs = re.sub(r'\b%s="[^"]*"' % re.escape(k), '%s="%s"' % (k, v), attrs)
                else:
                    attrs = attrs + ' %s="%s"' % (k, v)
        body = build_body(it["lines"])
        svg = svg[:target.start()] + "<text%s>%s</text>" % (attrs, body) + svg[target.end():]
        files[fn] = svg
        new_txt = " / ".join(it["lines"])
        ratio = len(new_txt) / max(1, len(old_txt))
        flag = "  << 变长 %.0f%%，注意框宽" % ((ratio - 1) * 100) if ratio > 1.15 else ""
        print("OK  %-18s %-2s  %r  ->  %r%s" % (fn, it.get("index", "m"), old_txt[:38], new_txt[:60], flag))
    if not dry:
        for fn, svg in files.items():
            (flat / fn).write_text(svg, encoding="utf-8", newline="")
        print("\n已写回 %d 个文件。" % len(files))
    else:
        print("\n[dry-run] 未写回文件。")
    if errors:
        print("\n有 %d 条编辑未命中，未写回前请先修正。" % errors)
        sys.exit(1)


if __name__ == "__main__":
    main()
