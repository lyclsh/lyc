# 工作流细节与命令清单

> `<S>` = `C:\Users\Lenovo\.workbuddy\skills\flux-ppt-suite\scripts`
> `<P>` = `projects/<主题>_<日期>`（往返工程目录，位于当前工作区下）

## 0. 环境前提

- 依赖已安装的用户级技能 `qh-ppt-master-zh` 与官方引擎缓存（`%LOCALAPPDATA%\qh-ppt-master\Cache\<版本>\bootstrap-receipt.json`）。
- `pm.py` 会自动读回执定位 `skill_dir / venv python / bin`，并按官方要求以 `run_upstream.py` 包装调用上游脚本、设置 `PYTHONDONTWRITEBYTECODE=1` 与 PATH。
- 回执不存在时 `pm.py` 会自动执行 `qh-ppt-master-zh/scripts/bootstrap.py`（需网络，数分钟）。若 GitHub 直连很慢：先手动下载 `ppt-master-skill-v6.8.0.zip` 到缓存目录，再 `python3 <adapter>/scripts/bootstrap.py --archive <zip绝对路径>`。
- 健康检查：`python3 <S>/pm.py status` 应输出 `"ready": true`。

## 1. 读素材

内容文档（.docx）逐段提取：

```python
import zipfile, re
z = zipfile.ZipFile("内容.docx")
xml = z.read("word/document.xml").decode("utf-8")
for p in re.findall(r"<w:p[ >].*?</w:p>", xml, flags=re.S):
    t = "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", p, flags=re.S)).strip()
    if t:
        print(t)
```

模板结构速览（页数 / 每页文字 / 图片 / 表格 / 图表）：

```python
import zipfile, re
z = zipfile.ZipFile("模板.pptx")
names = z.namelist()
slides = sorted([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                key=lambda s: int(re.findall(r"\d+", s)[0]))
print("slides", len(slides), "media", len([n for n in names if n.startswith("ppt/media/")]),
      "layouts", len([n for n in names if n.startswith("ppt/slideLayouts/")]),
      "masters", len([n for n in names if n.startswith("ppt/slideMasters/")]))
for n in slides:
    x = z.read(n).decode("utf-8")
    print(n, "pics", x.count("<p:pic>"), "tbl", x.count("<a:tbl>"), "|", " / ".join(re.findall(r"<a:t>(.*?)</a:t>", x))[:120])
```

主题色/字体：读 `ppt/theme/theme1.xml` 里的 `a:clrScheme`、`a:fontScheme`（写标题配色时对齐模板）。

## 2. 导入

```bash
python3 <S>/pm.py import D:/path/模板.pptx --project projects/<主题>_<日期>
python3 <S>/inspect.py projects/<主题>_<日期>
python3 <S>/inspect.py projects/<主题>_<日期> --only 9,15,chapter_03
python3 <S>/inspect.py projects/<主题>_<日期> --all          # 含页脚
```

`inspect.py` 每行含义：`#index  (x,y fs 颜色 对齐) frame[帧x,帧y,帧宽,帧高]  "当前文本 / 第2行"`。
- `index` 用于 `edits.json` 的 `index` 字段（含页脚，所以页脚通常是 #0）。
- `frame` 宽高是检查器估算文本容量的依据：**每行汉字数 ≈ 帧宽 ÷ (字号 × 1.1)**，保险再 −1。
- `TITLE` 标记的条目是标题：已写入原生标题占位符的标题（内容页顶部 `frame` 如 `78,-0.35,1117.62,76.33`，章节页色带内 `377.21,341.41,631.27,68.95`）或仅回退时的 `page-title` 浮动分组。

## 3. page_plan.json 与输出计划

```json
{
  "schema": "ppt-master.roundtrip-page-plan.v1",
  "pages": [
    {"source_slide": 1},
    {"source_slide": 2},
    {"source_slide": 3},
    {"source_slide": 9},
    {"source_slide": 6},
    {"source_slide": 3, "svg": "chapter_03.svg"},
    {"source_slide": 14},
    {"source_slide": 37}
  ]
}
```

复用版式：`python3 -c "import shutil;shutil.copyfile('projects/x/authoring-svg-flat/slide_03.svg','projects/x/authoring-svg-flat/chapter_03.svg')"`，然后改 `chapter_03.svg` 的章节号/标题/副标题。

输出计划表（给用户确认，Markdown）：

```
| 输出页 | 模板页 | 处理 | 内容 | 新增标题 |
|---|---|---|---|---|
| P1 | 第1页 封面 | 改标题 | XXX调研 | — |
| P2 | 第2页 目录 | 改5条 | 1 概况 / 2 … | — |
| P3 | 第3页 章节页 | 改文字 | 01 调研概况 | 调研概况 |
| P4 | 第9页 四步箭头 | 改4×2 | 时间线… | 调研议程：四项议题与时间安排 |
...
```

表后附"取舍说明"（如：其余示例页不进输出；章节 03/04/05 用第 3 页副本；离场琐事只留一句概述），末尾一句"确认后开始替换文字并导出"。**等用户回"确认"。**

## 4. edits.json → apply_edits.py

```json
{
  "edits": [
    {"file": "slide_06.svg", "index": 0, "lines": ["12月24日现场调研，四项议题、听记25分钟"]},
    {"file": "slide_15.svg", "match": "各区域库容", "lines": ["各区域库容严重不足，现场", "用到极限；成品外堆易刮伤。"]},
    {"file": "slide_09.svg", "index": 1, "lines": ["老厂现状与规划"]}
  ]
}
```

```bash
python3 <S>/apply_edits.py edits.json projects/<主题>_<日期> --dry-run   # 预演：看命中与原文
python3 <S>/apply_edits.py edits.json projects/<主题>_<日期>             # 写回
```

- `lines` 1 项 → 纯文本；多项 → 自动拼 `tspan` 断行结构（与往返引擎要求一致）。
- 变长超过 15% 会提示 `<< 变长 xx%`，注意复核框宽。
- 匹配失败/多命中会列出候选并 `exit 1`，且**不写回任何文件**。
- 改字号/颜色极少数情况需要：加 `"set": {"font-size": "14"}`（不建议，优先改写文案）。

## 5. titles.json → add_titles.py

**用户规范：所有标题都写入模板原生标题占位符。** 内容页标题必须放在页面最上面的标题栏
（`p:ph type="title"`，flux 模板里位于页眉横线上方、Logo 右侧，与模板自带「配色说明」页同款）；
章节页标题写入章节页原生标题占位符（同上 `p:ph type="title"`，flux 模板在红色色带内、编号右侧，
与带内副标题左对齐、垂直居中）。**不要**用页眉线下方或色带上方自建的浮动文本框。

先确认模板有没有顶部标题占位符（有已填标题的页最好，样式直接照抄）：

```python
import zipfile, re
z = zipfile.ZipFile("模板.pptx")
for n in sorted([x for x in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", x)],
                key=lambda s: int(re.findall(r"\d+", s)[0])):
    for m in re.finditer(r"<p:sp>.*?</p:sp>", z.read(n).decode("utf-8"), re.S):
        s = m.group(0)
        if '<p:ph type="title"' in s:
            t = "".join(re.findall(r"<a:t>(.*?)</a:t>", s)).strip()
            print(n, "|", t or "(空占位符)")
```

titles.json：

```json
{
  "titles": [
    {"svg": "slide_03.svg",  "kind": "ch", "title": "调研概况"},
    {"svg": "chapter_03.svg","kind": "ch", "title": "搬厂WMS前置方案"},
    {"svg": "slide_09.svg",  "kind": "pg", "title": "调研议程：四项议题与时间安排"},
    {"svg": "slide_14.svg",  "kind": "pg", "title": "WMS前置方案：老厂预处理、新厂启用",
     "style": {"y": 62.5}}
  ]
}
```

```bash
python3 <S>/add_titles.py projects/<主题>_<日期> titles.json            # 已有标题的页会 SKIP；旧浮动标题自动迁移进占位符
python3 <S>/add_titles.py projects/<主题>_<日期> titles.json --replace  # 覆盖重写
```

| kind | 用途 | 写法 | 默认样式 |
|---|---|---|---|
| pg | 内容页顶部标题栏标题 | 写入原生标题占位符（frame 顶部 y<120） | 自动学习模板已有标题占位符；flux 为 x=87.6 基线 y≈63.29 fs=32 bold #404040 左对齐。无占位符时回退为顶部浮动分组 x=96 y=63 bounds `92 26 1100 48` |
| ch | 章节页标题（色带内） | 写入章节页原生标题占位符（frame 顶部 y≥200，flux 为色带内 shape-2） | 按版式定义：fs=42.67（32pt）bold #FFFFFF 左对齐；x=frame.x+9.6，基线 y=frame 垂直中心+fs×0.36。无占位符时回退为色带上方浮动分组 x=386.81 y=300 fs=40 bold #262626 bounds `382 260 640 56` |

- 日志辨别：`[pg 顶部标题栏·原生占位符 shape-4]`、`[ch 章节页·原生占位符 shape-2]` 是对的；`[… ·浮动回退]` 说明模板没有对应占位符；若看到内容页标题 y=136 或章节页标题浮在色带上方，跑的是旧版脚本或旧式浮动标题未迁移。
- 单个页面要微调 `x/y/fs/fill/bold/anchor/bounds` → 在该页条目加 `"style": {…}`；顶层可加 `"ch": {…}` / `"pg_fallback": {…}` 全局覆盖。
- 章节页带内副标题（`inspect.py` 里该页 index 0/1 的小字）要同步用 `edits.json` 改成补充说明，避免与标题重复。
- 内容页标题一行写完，约 26–28 个汉字以内（标题栏宽约 1100px ÷ 32px）；太长就精炼文案，不缩字号。若模板标题栏左侧 Logo 更宽，用 `style` 把 `x` 往右挪并在预览里确认不压 Logo。

### 已有成品工程的升级（把旧式浮动标题改成原生占位符标题）

旧工程（如 1.0/1.1 版做的成品）如果内容页标题是 `<g id="page-title">` 浮动在页眉线下方、
或章节页标题浮在色带上方，不必手工改 SVG：
1. 写 `titles.json`（章节页 `ch` + 内容页 `pg`，标题文字从旧 `page-title` 里抄）；
2. 直接跑 `add_titles.py <工程> titles.json`（不加 `--replace`）：`pg` 页自动迁移进顶部原生占位符、`ch` 页自动迁移进章节页原生占位符，并清掉对应旧浮动分组；占位符里已有标题的页会 `SKIP`（保留原样，可重复运行）；
3. 依次 `pm.py authoring` → `pm.py check` → `preview.py` → `pm.py export` → `finalize_titles.py` → `pm.py deliver/readback`，覆盖成品前先备份旧 pptx 与 `authoring-svg-flat`。
4. 章节页只改标题、不碰带内 `body` 副标题；迁移后 `finalize_titles.py` 会把章节页标题占位符也还原为原生极简写法（`<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>…`），在 PowerPoint 里才会按版式垂直居中。

## 6. 质量门禁

```bash
python3 <S>/pm.py authoring projects/<主题>_<日期>
python3 <S>/pm.py check     projects/<主题>_<日期>
python3 <S>/preview.py      projects/<主题>_<日期>
python3 <S>/preview.py      projects/<主题>_<日期> --only 1,4,6
```

通过标准（三者都满足）：
- `check` 输出 `[OK] Fully passed: N (100%)`、`With warnings: 0`、`With errors: 0`，退出码 0；完整日志在 `<P>/validation/quality_check.txt`，同时自动刷新 `validation/svg_quality_report.json`（`pm.py check` 内置 `--json`，final 指纹）。
- `preview` 全部 `OK`，逐页目视：内容页标题在顶部标题栏内（Logo 右侧、左端与 Logo 有间距、不压页眉横线、不贴右端），章节页标题在红色色带内（编号右侧、白色粗体、垂直居中、不压副标题），多行文本不溢出色块，页脚完整。
- 失败时按提示改文案或标题坐标，**不要**改母版、不要给上游脚本传 `--no-check` 之类参数绕过。
- 若后续 `export` 的 postflight 报 `quality_gate=stale`，说明 `validation/svg_quality_report.json` 指纹与当前 SVG 不一致（改过 SVG 或报告没刷新）→ 重跑 `pm.py check` 再 `export`；正常结果应为 `status=passed quality_gate=passed`。

## 7. 导出与交付

```bash
python3 <S>/pm.py export   projects/<主题>_<日期>
# -> [pm] EXPORTED=D:\WorkBuddy\<工作区>\projects\<P>\exports\<P>_<时间戳>.pptx

python3 <S>/finalize_titles.py <导出的pptx> projects/<主题>_<日期>
# -> [finalize] 已还原原生标题占位符写法 N 页：slide3<-slide_17.svg, …
#    （原地改写；先确认 <导出的pptx> 就是上一步 EXPORTED 的文件）

python3 <S>/pm.py deliver  <导出的pptx> --save projects/<主题>_<日期>/validation/final.delivery.json
# -> [pm] 交付检查 status=passed-with-advisories | errors=0 | advisories=1 (font_portability)

python3 <S>/pm.py readback <导出的pptx> --out projects/<主题>_<日期>/validation/readback.md
# -> [pm] 回读完成：…（N 页）；[pm] 回读未发现模板占位符残留。
```

- **为什么要 `finalize_titles.py`**：往返导出器会在标题占位符（内容页顶部 + 章节页色带内）里写死 `<p:spPr><a:xfrm>…`、`<a:bodyPr wrap="none" anchor="t" …>` 和 run 字号/加粗/颜色；脚本把它们还原成模板原生写法 `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" altLang="en-US" dirty="0"/><a:t>…</a:t></a:r></a:p></p:txBody>`，让 PowerPoint 里的编辑行为（内容页底对齐、章节页垂直居中、自动换行/缩放）与模板自带标题一致。按 `page_plan.json` 把 `titles.json` 里 `kind:"pg"` 与 `kind:"ch"` 的 svg 映射到输出页，只处理文字与占位符一致者，不一致会 `[SKIP]`；浮动回退页没有占位符也会 `[SKIP]`。
- 真实渲染核对（可选，需本机 PowerPoint）：`PowerShell` 里 `New-Object -ComObject PowerPoint.Application` → `Presentations.Open(pptx,$true,$false,$false)` → 逐页 `Slides.Item(i).Export("…\s{i}.png","PNG",1280,720)` → `Close()` / `Quit()`；用联系表检查内容页标题确在顶部标题栏、章节页标题确在色带内。

- `font_portability` 来自模板自带字体（如 微软雅黑 / Calibri Light），非本次引入，可接受并在汇报里说明。
- 复制成品到工作区根目录并改名：`<主题>_<YYYYMMDD>.pptx`；用 python `shutil.copyfile` 复制，再删除 `exports/` 里的旧导出，保持整洁。
- zip 复核（页数 / 母版 / 版式数不变）：

```python
import zipfile, re
z = zipfile.ZipFile("成品.pptx")
print(len([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]),
      len([n for n in z.namelist() if n.startswith("ppt/slideLayouts/slideLayout")]),
      len([n for n in z.namelist() if n.startswith("ppt/slideMasters/slideMaster")]))
```

- 最终汇报包含：成品路径与页数、逐页"版式 → 内容/新增标题"表、校验结论、取舍说明（如原文长句被压缩、措辞偏口语）。
- `present_files` 参数示例：`files=["D:/WorkBuddy/<工作区>/<主题>_<YYYYMMDD>.pptx"]`。

## 8. 收尾

向 `工作区/.workbuddy/memory/YYYY-MM-DD.md` 追加（append-only）：

```markdown
## <主题> PPT（模板套版）
- 输入：<模板> + <内容文档>；输出 <成品文件名>（N 页，16:9）
- 路线：PPT Master Edit Native PPTX 往返（M 页模板 → N 页输出）
- 校验：质量门禁 N/N 通过；交付检查 errors=0；回读无占位符残留
- 经验/回改记录（如有）
```

临时目录（`preview_check`、测试副本等）用 python 精确删除，不用 `rm -rf` 通配。
