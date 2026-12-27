#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把往返工程里的 authoring SVG 渲染成 PNG 预览（用于目视检查换行、重叠、越界）。

说明：authoring SVG 的 <text data-pptx-text-model="lines"> 使用自定义断行约定，
浏览器直接打开会挤成一行，所以脚本会先转成标准 SVG tspan(x, dy) 再截图。

用法：
  python3 preview.py <工程目录>                # 按 page_plan.json 的输出顺序渲染
  python3 preview.py <工程目录> --only 1,4,6   # 只渲染输出页 1/4/6
  python3 preview.py <工程目录> --svgs slide_06.svg,slide_07.svg   # 直接指定源 SVG
  python3 preview.py <工程目录> --out preview_check --size 1280x720
输出：<out>/p01.png ... 或 <out>/<stem>.png；退出码非 0 表示有页面未渲染成功。
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

BROWSERS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    "/usr/bin/google-chrome",
    "/usr/bin/chromium",
    "/usr/bin/chromium-browser",
]


def find_browser():
    for b in BROWSERS:
        if Path(b).exists():
            return b
    for name in ("msedge", "chrome", "google-chrome", "chromium", "chromium-browser"):
        p = shutil.which(name)
        if p:
            return p
    return None


def preview_svg(svg_text):
    """把 lines 断行模型转成浏览器可渲染的 tspan(x, dy)。"""
    def fix(m):
        head, body = m.group(1), m.group(2)
        if 'data-pptx-text-model="lines"' not in head:
            return m.group(0)
        x = re.search(r'\bx="([\d.\-]+)"', head)
        h = re.search(r'data-paragraph-line-height="([\d.]+)"', head)
        if not x or not h:
            return m.group(0)
        parts = re.split(r'<tspan data-paragraph-line-break="1">', body)
        lines = [re.sub(r'<[^>]+>', '', p) for p in parts]
        res = ""
        for j, L in enumerate(lines):
            res += '<tspan x="%s" dy="%s">%s</tspan>' % (x.group(1), "0" if j == 0 else h.group(1), L)
        return head + res + "</text>"
    return re.sub(r'(<text\b[^>]*>)(.*?)</text>', fix, svg_text, flags=re.S)


def plan_pages(proj):
    """返回 [(标签, 源svg文件名)]。"""
    plan_path = proj / "page_plan.json"
    if not plan_path.exists():
        raise SystemExit("找不到 %s，无法确定输出页顺序；可用 --svgs 直接指定。" % plan_path)
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    pages = plan.get("pages") or plan.get("slides") or []
    out = []
    for i, p in enumerate(pages, 1):
        if isinstance(p, int):
            out.append(("p%02d" % i, "slide_%02d.svg" % p))
        else:
            svg = p.get("svg") or "slide_%02d.svg" % int(p.get("source_slide", 0))
            out.append(("p%02d" % i, svg))
    return out


def main():
    args = sys.argv[1:]
    if not args or args[0].startswith("-"):
        print(__doc__)
        return
    proj = Path(args[0]).resolve()
    flat = proj / "authoring-svg-flat"
    out_dir = proj / "preview_check"
    size = "1280x720"
    only = None
    svgs = None
    if "--out" in args:
        out_dir = Path(args[args.index("--out") + 1]).resolve()
    if "--size" in args:
        size = args[args.index("--size") + 1]
    if "--only" in args:
        only = {int(x) for x in args[args.index("--only") + 1].split(",") if x.strip()}
    if "--svgs" in args:
        svgs = [s.strip() for s in args[args.index("--svgs") + 1].split(",") if s.strip()]
    browser = find_browser()
    if not browser:
        print("未找到可用的 Edge/Chrome，无法渲染预览。可跳过预览，但需用质量检查补充校验。")
        sys.exit(2)
    if svgs:
        pages = [(Path(s).stem, s) for s in svgs]
    else:
        pages = plan_pages(proj)
        if only:
            pages = [p for p in pages if int(p[0][1:]) in only]
    out_dir.mkdir(parents=True, exist_ok=True)
    missing = []
    for label, svg_name in pages:
        src = flat / svg_name
        if not src.exists():
            print("MISSING SVG %s" % svg_name)
            missing.append(svg_name)
            continue
        pv = out_dir / ("%s.svg" % label)
        pv.write_text(preview_svg(src.read_text(encoding="utf-8")), encoding="utf-8")
        png = out_dir / ("%s.png" % label)
        if png.exists():
            png.unlink()
        for attempt in range(1, 4):
            profile = Path(tempfile.gettempdir()) / ("edge_pv_%s_%d" % (label, attempt))
            shutil.rmtree(profile, ignore_errors=True)
            cmd = [browser, "--headless=new", "--no-sandbox", "--disable-gpu",
                   "--hide-scrollbars", "--force-device-scale-factor=1",
                   "--user-data-dir=%s" % profile, "--window-size=%s" % size.replace("x", ","),
                   "--virtual-time-budget=4000", "--screenshot=%s" % png, pv.as_uri()]
            try:
                subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=60)
            except subprocess.TimeoutExpired:
                pass
            # Windows 上 msedge 启动器会立即返回，截图由子进程稍后写出，需轮询等待落盘
            deadline = time.time() + 25
            last = -1
            while time.time() < deadline:
                if png.exists():
                    sz = png.stat().st_size
                    if sz > 1000 and sz == last:
                        break
                    last = sz
                time.sleep(0.4)
            if png.exists() and png.stat().st_size > 1000:
                break
            time.sleep(0.5)
        ok = png.exists() and png.stat().st_size > 1000
        print("%s %-4s <- %-18s %s" % ("OK " if ok else "FAIL", label, svg_name,
                                       ("%d KB" % (png.stat().st_size // 1024)) if ok else ""))
        if not ok:
            missing.append(svg_name)
    print("\n预览完成：%d/%d 页，输出目录 %s" % (len(pages) - len(missing), len(pages), out_dir))
    if missing:
        print("未成功：%s" % "、".join(missing))
        sys.exit(1)


if __name__ == "__main__":
    main()
