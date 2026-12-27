---
name: flux-ppt-suite
version: 1.2.0
display_name: 按我的模板做PPT（套版）
display_name_en: My PPT Template Suite
description: |-
  【自建】用我自己的 .pptx 模板严格套版生成可编辑 PPT。调用本技能时若还没给内容文档，会先提示我上传内容文档和模板。核心规则：保留模板主题色/字体层级/Logo/页脚/版式，只换文字；页面内容全部取自内容文档、不新增事实；内容页标题写入页面最上面的标题栏（模板原生标题占位符，Logo 右侧、页眉线上方），章节页标题写入章节页标题占位符（红色色带内）；先出输出计划待我确认，再逐页改稿、过质量门禁、导出 .pptx。
  触发词：按模板做PPT、用我的模板做PPT、套模板、按公司模板套版、用这个模板生成PPT、PPT模板套版、照这个版式做PPT、flux模板做PPT、flux-ppt-suite
description_en: Build an editable PPTX strictly from my own .pptx template; asks for the content document first, keeps theme/logo/footer/layout, writes content-page titles into the native top title bar and chapter titles into the native chapter-title placeholder, confirms a page plan, then exports.
category: document
author: 自建
agent_created: true
tags: [PPT, pptx, 模板, 套版, 汇报, 调研]
allowed-tools: Read, Write, Edit, Bash, present_files
---

# 按我的模板做 PPT（严格套版）

把一份**内容文档**装进我指定的 **.pptx 模板**，产出可编辑 PPT：主题色、字体层级、Logo、页脚、版式全部沿用模板，只换文字，并补齐章节页标题与内容页**顶部标题栏**标题（写入模板原生标题占位符，与模板自带标题同款）。

底层引擎走 `qh-ppt-master-zh`（PPT Master）的 **Edit Native PPTX 往返路线**（导入模板 → 改 SVG 文本 → 回写原生 PPTX），本技能把这条路上所有脚本、环境变量、门禁与踩过的坑都封装好了。

> 下文 `<S>` 指本技能 `scripts/` 目录的绝对路径（通常 `C:\Users\Lenovo\.workbuddy\skills\flux-ppt-suite\scripts`）。

---

## 第 0 步：先要材料（强制，每次调用的第一句必须先做）

判断：**用户这次消息里没有附内容文档**（既没有 .docx/.pdf/.md/.txt 附件，也没有直接贴正文文字）时，
不要先做规划、不要先解析模板，**先回一段索要材料的提示**，然后停下等用户上传。

索要话术（按需微调，保持短）：

```
收到，按你的模板套版需要两样东西：

1️⃣ 内容文档（必传）：.docx / .pdf / .md / .txt 都行，或者直接把文字贴过来
2️⃣ 模板 .pptx（选传）：没带的话我默认沿用上次的 flux 模板（如不是请一起上传）

两样齐了我就开工：严格套版只换文字 → 补章节页标题和内容页标题 → 先给你看输出计划 → 确认后导出可编辑 .pptx。
```

规则：
- 只上传了模板、没有内容文档 → 只索要内容文档；只上传了内容文档、没有模板 → 问是否用上次模板（可查工作区历史工程 `projects/*/sources/` 里的原模板），用户说不用模板时改走 `qh-ppt-master-zh` 的自由设计路线。
- 用户已附齐材料 → 跳过话术，直接进第 1 步。
- 用户已经把要求说清楚（如"按模板做""只换文字""补标题"）时，不再重复确认这些规则，直接执行。

## 固定规范（用户规范，每次都要执行，不必再问）

1. **严格套版**：保留原有主题色、字体层级、Logo、页脚、页面结构与版式；不改母版/版式文件，不新增装饰元素；不新增/修改备注与转场动画。
2. **只保留需要的版式页**：从模板里挑出封面、目录、章节页、内容版式页、结尾页组成输出，模板自带的示例页/图表说明页不进输出；同一种版式可复用多页（复制 SVG 副本）。
3. **内容 100% 取自内容文档**：不新增事实、不编数字；长句可压缩改写以适配文本框，但人名、时间、数字、专有名词必须与文档一致。
4. **标题齐全，全部写入模板原生标题占位符**：
   - 每个章节页要有**章节标题**：写入章节页原生的**标题占位符**（`p:ph type="title"`；flux 模板在红色色带内、01 编号右侧，32pt 白色粗体、垂直居中）。**不要**在色带上方另加浮动标题；带内原副标题（`body` 占位符）改成补充说明，避免与标题重复；
   - 每个内容页（非封面、非目录、非章节页、非结尾页）的标题由该页内容提炼，且**必须放在页面最上面的标题栏**：写入模板原生标题占位符（`p:ph type="title"`；flux 模板位于页眉细线上方、Logo 右侧，样式与模板自带「配色说明」页一致）。**不要**放在页眉线下方当普通文字，也不要另加浮动文本框；
   - 只有模板页面确实没有对应占位符时，才回退为浮动标题（章节页回退到色带上方、内容页回退到顶部标题栏位置；`add_titles.py` 自动处理并打 `浮动回退` 日志）；
   - 标题控制在一行内，按可用宽度估算（内容页约 26–28 个汉字，章节页标题栏约 631px 宽）；封面标题、目录标题、结尾页沿用模板原有设计不动。
5. **输出可编辑 `.pptx`**，文件名 `<主题>_<YYYYMMDD>.pptx`，放工作区根目录，并 `present_files` 展示。
6. **先计划后动手**：先给用户看输出计划表（页序 / 模板页 / 版式 / 内容摘要 / 新增标题），用户回复"确认"后再改文字。

---

## 工作流（7 步）

详细命令、示例 JSON、排错见 `references/workflow.md`。

### 1. 读素材
- 内容文档（docx 用 zipfile 读 `word/document.xml`；md/txt 直接读；pdf 先转文字）→ 提炼出"议题—事实—数字—结论—待办"清单。
- 模板用 zipfile 读 `ppt/presentation.xml`、`ppt/slides/slideN.xml`：页数、每页文字、图片数、表格/图表、主题色与字体（记下来，后面写标题配色用）。

### 2. 导入模板为往返工程
```bash
python3 <S>/pm.py import <模板.pptx> --project projects/<主题>_<日期>
python3 <S>/inspect.py projects/<主题>_<日期>          # 列出每页文本槽：index/坐标/字号/frame 尺寸/现文本
```
`pm.py` 会自动定位 `qh-ppt-master-zh` 与官方引擎缓存（首次运行会自动 bootstrap），不需要手写环境变量。

### 3. 写 `page_plan.json` 并把输出计划表给用户确认
```json
{"schema": "ppt-master.roundtrip-page-plan.v1",
 "pages": [
   {"source_slide": 1}, {"source_slide": 2}, {"source_slide": 3},
   {"source_slide": 9},
   {"source_slide": 3, "svg": "chapter_03.svg"},
   {"source_slide": 37}
 ]}
```
- 页序即输出顺序；默认取 `authoring-svg-flat/slide_NN.svg`；复用同一版式时先把该 svg **复制**为 `chapter_0X.svg` / `xxx.svg`，再在 plan 里用 `"svg"` 指定。
- 计划表必须逐页写清：输出页 / 模板页与版式 / 处理方式 / 内容 / 新增标题。等用户"确认"。

### 4. 逐页替换文字（`edits.json` → `apply_edits.py`）
```json
{"edits": [
  {"file": "slide_06.svg", "index": 0, "lines": ["先上WMS、后上MES，轻MES方案待探讨"]},
  {"file": "slide_15.svg", "match": "各区域库容", "lines": ["各区域库容严重不足，现场", "用到极限；成品外堆易刮伤。"]}
]}
```
```bash
python3 <S>/apply_edits.py edits.json projects/<主题>_<日期>      # 先加 --dry-run 可预演
```
- 定位用 `index`（inspect.py 输出的 #n）最稳；或用 `match` 子串（多命中必须给 `nth`）。
- `lines` 一行 = 单行纯文本；多行 = 自动生成 `tspan data-paragraph-line-break` 断行。
- **按框宽反算每行字数**：每行汉字数 ≈ `frame 宽 ÷ (字号 × 1.1)`，保险再减 1 个字。超宽就改写/断行，**不要缩字号**。
- 章节页带内副标题、内容页每栏文字都照此规则写。

### 5. 加标题（`titles.json` → `add_titles.py`）
```json
{"titles": [
  {"svg": "slide_03.svg", "kind": "ch", "title": "调研概况"},
  {"svg": "slide_09.svg", "kind": "pg", "title": "调研议程：四项议题与时间安排"}
]}
```
```bash
python3 <S>/add_titles.py projects/<主题>_<日期> titles.json
```
- `kind: "pg"`（内容页，默认 native）：**写入模板顶部原生标题占位符**（`<g ... data-ph-type="title">` 且 frame 顶部 y<120），输出为 `TITLE slide_XX.svg [pg 顶部标题栏·原生占位符 shape-4] …`。
  - 样式自动学习模板里已经写有标题的占位符页（flux 是「配色说明」页：x=87.6、基线 y≈63.29、32px 粗体 #404040、左对齐），保证与模板自带标题完全同款；学不到样本时用同一组 flux 兜底值。
  - 该页以前用旧式浮动标题（`<g id="page-title">`）也能直接重跑，脚本会自动迁移进占位符；占位符里已有标题则 `SKIP`（`--replace` 可覆盖）。
  - 模板没有顶部标题占位符时自动回退：在 Logo 右侧、页眉线上方新建带 `data-pptx-bounds` 的 `page-title` 分组（x=96 y=63 fs=32 #404040，bounds `92 26 1100 48`），日志显示 `[pg 顶部标题栏·浮动回退]`。
- `kind: "ch"`（章节页，默认 native）：**写入章节页原生标题占位符**（`<g ... data-ph-type="title">` 且 frame 顶部 y≥200，flux 是色带内 shape-2，frame `377.21 341.41 631.27 68.95`），输出为 `TITLE slide_XX.svg [ch 章节页·原生占位符 shape-2] …`。
  - 默认样式按版式定义：fs=42.67（32pt）、fill=#FFFFFF、粗体、左对齐；x=frame.x+9.6，基线 y=frame 垂直中心+fs×0.36（等效 anchor=ctr 垂直居中），与模板自制章节页标题同款。
  - 以前放在色带上方（`<g id="page-title">`）的旧浮动标题会自动清除并迁移进占位符；占位符里已有标题则 `SKIP`（`--replace` 可覆盖）。
  - 模板章节页没有标题占位符时自动回退：色带上方新建带 `data-pptx-bounds="382 260 640 56"` 的 `page-title` 分组（x=386.81 y=300 fs=40 #262626），日志显示 `[ch 章节页·浮动回退]`。
  - 带内 `body` 占位符的副标题（补充说明）不动，由第 4 步 `edits.json` 单独改写。
- 单页微调用 `"style": {"x":..., "y":..., "fs":..., "fill":..., "bold":...}`；`inspect.py` 里会以 `TITLE` 标出原生占位符标题与 page-title 标题。
- 标题要压成一行、别顶到标题栏右端，也不要碰到 Logo；太长就提炼得更短，不要缩字号。

### 6. 质量门禁 + 目视检查
```bash
python3 <S>/pm.py authoring projects/<主题>_<日期>
python3 <S>/pm.py check     projects/<主题>_<日期>      # 必须 Fully passed 100%、errors 0、warnings 0；自动刷新 validation/svg_quality_report.json
python3 <S>/preview.py      projects/<主题>_<日期>      # 渲染 preview_check/p01.png ...（按输出顺序）
```
- 检查器报某页溢出/重叠 → 回到第 4/5 步改文案（压缩、断行）或微调标题坐标，重跑 `check`，直到全通过。
- 用图片查看工具逐页看 `preview_check/*.png`：重点看标题是否在顶部标题栏内、左端与 Logo 是否有间距、是否压到页眉横线或长到贴近右端；再看多行文本块是否超出色块/卡片、页脚是否被盖住。

### 7. 导出、还原原生标题、交付检查、回读、交付
```bash
python3 <S>/pm.py export   projects/<主题>_<日期>       # 打印 EXPORTED=<exports/...pptx>
python3 <S>/finalize_titles.py <导出的pptx> projects/<主题>_<日期>   # 原生标题占位符还原为模板写法（原地改）
python3 <S>/pm.py deliver  <pptx> --save projects/<主题>_<日期>/validation/final.delivery.json
python3 <S>/pm.py readback <pptx> --out projects/<主题>_<日期>/validation/readback.md
```
- **`finalize_titles.py` 必须做**：往返导出器会往标题占位符里写死 `<a:bodyPr wrap="none" anchor="t" …>` 和 run 属性；还原成模板原生的 `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>…` 后，PowerPoint 里再编辑才会像模板自带标题一样继承母版/版式（内容页顶栏底对齐、章节页色带内垂直居中；自动换行/缩放）。处理 `titles.json` 里 `kind: "pg"` 与 `kind: "ch"` 且文字与占位符一致的页，输出 `已还原原生标题占位符写法 N 页`；浮动回退页没有占位符会 `[SKIP]`。
- 有条件时用本机 PowerPoint 把成品导出一遍 PNG（COM `Slides.Item(i).Export(path,"PNG",1280,720)`）核对真实渲染：内容页标题应在 Logo 右侧顶部标题栏内、不压横线；章节页标题应在色带内、编号右侧、垂直居中。
- 把导出的 pptx 复制到 `<工作区根目录>/<主题>_<YYYYMMDD>.pptx`（只留这一份成品在根目录，旧导出删掉）。
- 交付前确认：`deliver` 的 `errors=0`（`font_portability` 提示来自模板自带字体，可接受）；`readback` 页数 = 计划页数，且不报占位符残留；zip 里母版/版式文件数与原模板一致。
- `present_files` 展示成品；简要汇报：页数、逐页版式与内容、新增标题、校验结果、取舍说明。
- 收尾把本次要点追加到 `工作区/.workbuddy/memory/YYYY-MM-DD.md`（append，不覆盖）。

---

## 踩坑速查（都是踩过的）

| 现象 | 原因与做法 |
|---|---|
| 检查器报文本溢出/越界 | 往返文本带原生 frame，按框宽估算行宽（CJK≈1.1×字号）；按框反算字数或断行，别靠缩字号。 |
| 警告"无法校验文本框" | 新增 `<text>` 没有边界分组。仅在回退浮动时用带 `data-pptx-bounds` 的 `<g id="page-title">`（`add_titles.py` 自动生成）；写入原生占位符的标题（pg/ch）不需要额外 bounds。 |
| 内容页标题跑到页眉线下方 | 违反用户规范。`kind:"pg"` 必须写入顶部原生标题占位符（`TITLE … [pg 顶部标题栏·原生占位符 …]`），不是 x=80 y=136 的旧浮动位置。 |
| 章节页标题浮在色带上方 | 违反用户规范。`kind:"ch"` 必须写入章节页原生标题占位符（`TITLE … [ch 章节页·原生占位符 shape-2]`，白色粗体在色带内），不是色带上方 x=386.81 y=300 的浮动标题；旧浮动会自动迁移。 |
| 导出后标题在 PowerPoint 里不换行/不继承母版 | 导出器给占位符（含章节页）写死了 `wrap="none" anchor="t"` 等属性；导出后跑 `finalize_titles.py <pptx> <工程目录>` 还原原生写法。 |
| 导出 postflight 报 `quality_gate=stale` | `pm.py check` 旧版没带 `--json`，没刷新 `validation/svg_quality_report.json`，导出器认为门禁报告过期。1.1.1 起 `pm.py check` 自动带 `--json`；遇到就重跑 `pm.py check` 再 `pm.py export`，postflight 应为 `status=passed quality_gate=passed`。 |
| 导出参数 | 往返导出只加 `--roundtrip`，**不要**再加 `--quick-generate` / `--native-charts-and-tables`。 |
| 预览图里多行文字挤成一行 | authoring SVG 用自定义断行模型，浏览器不认；用 `preview.py`（已内置转换），不要直接截图原 SVG。 |
| 预览 PNG 没生成 | msedge headless 启动器立即返回、子进程稍后落盘；`preview.py` 已轮询等待并重试，仍缺页会自动重跑。 |
| 同版式多页（章节页 03/04/05） | 复制 `slide_03.svg` 为 `chapter_0X.svg` → 改文字 → `page_plan.json` 里用 `"svg"` 指定；章节号 01–05 是独立文本槽，别改错。 |
| 文案被改出事实错误 | 只允许压缩改写，数字/时间/人名/公司名逐字对照文档；文档里的琐事（停车、安全帽）不进正文。 |
| 模板页被写进母版 | 不要动 `slideMasters/`、`slideLayouts/`，往返导出会自动沿用模板原文件。 |
| 清理中间产物 | 不要用 `rm -rf` 通配；用 python `Path.unlink()/shutil.rmtree(精确路径)` 逐个删。 |

## 参考文件
- `references/workflow.md`：素材提取脚本、完整命令清单、三份 JSON 示例、质量门禁判定与输出计划表模板。
