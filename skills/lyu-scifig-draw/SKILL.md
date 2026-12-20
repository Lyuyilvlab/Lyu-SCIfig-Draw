---
name: lyu-scifig-draw
description: 让 AI agent（为 Codex + GPT-6.3 Astra 优化）操控可见的 PowerPoint 画科研机制图、通路图、图形摘要，或照参考图精准还原；操控 Origin 把实验数据画成期刊风格的数据图；都能导出可编辑的 SVG。用户说"照这张图画""画一张机制图""用 Origin 画这组数据""导出 SVG"时使用。
---

# Lyu-SCIfig-Draw：AI 操控 PowerPoint 和 Origin 画科研图

这是"导演层"skill：真正操作 PowerPoint 的是 icebird1998/scientific-illustrator 插件的 `powerpoint_*` MCP 工具。本 skill 负责四件事：精准还原的流程、比对和修正的量化标准、适合录屏的节奏、SVG 交付。

本目录的脚本（`<skill>` 指本 skill 的目录）：
- `scripts/ref_probe.py`：量参考图，给出幻灯片尺寸、像素→磅换算、主色，生成带坐标网格的参考图。
- `scripts/ppt_helper.ps1`：设置幻灯片尺寸、开关描图底图、检查会变成位图的效果。
- `scripts/compare.py`：把导出图和参考图逐格比对，给出分数、整体偏移和需要修的区域（带 PPT 坐标）。
- `scripts/export_svg.ps1`：把幻灯片导出为 SVG。
- `scripts/svg_check.py`：检查 SVG 是否纯矢量、文字是否可编辑。
- `scripts/origin_check.py`：检查能否用 Python 操控 Origin（模式 C）。
- `scripts/origin_plot.py`：按 JSON 说明把数据画成期刊风格的 Origin 图，导出 OPJU / SVG / PDF / PNG（模式 C）。

Python 脚本需要 Pillow 和 numpy；缺的话在本目录建虚拟环境安装，不要动用户的全局 Python。

三种模式：
- 模式 A：照参考图精准还原（PowerPoint）
- 模式 B：按描述画机制图/示意图（PowerPoint）
- 模式 C：实验数据画成数据图（Origin）。折线、散点、柱状、误差棒这类结果图走这个模式。

机制图、示意图用 PowerPoint；有数据表的结果图用 Origin。不用 WPS、draw.io 或 Illustrator。

## 第 0 步：连接和准备（模式 A/B，不出镜）

1. 调 `powerpoint_status`、`powerpoint_get_capabilities`，确认 backend 是 Windows COM 实时模式。如果只能走 OOXML 文件模式，告诉用户"画面不会一笔一笔出现，不适合录屏"，停下等用户决定。
2. 调 `powerpoint_new_presentation` 新建空白演示文稿，不要动用户已打开的其他 PPT。
3. 调 `powerpoint_set_focus_policy(foreground)`，PPT 全程保持在前台。

## 模式 A：照参考图精准还原

参考图就是设计标准，不重新设计、不"优化"、不补内容。

### A1 测量
运行 `python <skill>/scripts/ref_probe.py 参考图 --out-dir <工作目录>/probe`，读取：
- `suggested_slide_pt`：用 `ppt_helper.ps1 -Action set-size -Width W -Height H` 把幻灯片设成和参考图同样的宽高比。
- `pt_per_px`：所有坐标都按"PPT 坐标(pt) = 参考图像素 × pt_per_px"换算，不凭感觉估位置。
- `dominant_colors`：用这些十六进制颜色，不换成自己喜欢的配色。
- `ref_grid.png`：带磅坐标网格的参考图，读位置时看这张。

### A2 拆解（写出 reconstruction_spec 给用户看）
按 `$recreate-scientific-figure` 的要求，先写完再画：
- 区域：4–8 个，每个有编号、边界（pt）、绘制顺序。
- 对象清单：每个形状写类型（圆角矩形/椭圆/自由曲线/文本框/直线/连接线）、左上角坐标、宽高（pt）、填充色、线色、线宽、文字内容、字号、加粗。
- 形状匹配：能用 PowerPoint 预设形状的用预设形状；细胞、细胞器、膜弯曲等不规则轮廓用 freeform（`BuildFreeform` / `AddCurve`）按网格坐标取点。
- 看不清的文字和被遮挡的部分列为"待用户确认"，不要猜。

### A3 描图底图
运行 `ppt_helper.ps1 -Action trace-on -Image 参考图`，参考图会铺满幻灯片、变浅、置底、锁定、命名为 `__TRACE__`。之后所有对象都画在它上面，对齐它。这个底图只是临时参照，不是成品的一部分。

### A4 分区绘制和逐区比对
每个区域按下面顺序：
1. 底色和区室 → 主体形状 → 文字 → 箭头和连接线。
2. 区域画完后：`ppt_helper.ps1 -Action trace-off`，`powerpoint_export_slide_image` 导出 PNG（宽度和参考图一致），运行
   `python <skill>/scripts/compare.py 参考图 导出图 --out-dir <工作目录>/cmp_区域号 --pt-per-px <pt_per_px>`，
   然后 `trace-on` 放回底图继续。
3. 读 `report.json`：
   - `global_shift_px_in_reference` 不是 0：先整体平移所有对象（换算成 pt），再看局部。
   - `bad_cells` 里每一格的 `box_pt_in_slide` 就是 PPT 里要修的位置，`hint` 说明是漏画、多画还是颜色不对。用 `powerpoint_update_shape` 修，不要删掉重画整块。
   - 同时看 `overlay.png` 确认。
4. 只修当前区域的问题，修完再比一次，然后进入下一个区域。

### A5 全图验收
- 去掉底图后全图比对：`overall_score ≥ 0.90`，并且没有任何格子低于 0.75（即 `pass: true`）。不达标继续修，最多三轮；三轮后仍不达标，把剩余问题格子和原因告诉用户。
- 文字逐字核对参考图，一个字都不能错。
- 分数只反映几何和颜色；科学内容（箭头方向、激活还是抑制）要再人工核对一遍。

## 模式 B：按描述设计新图

没有参考图时，按 `$design-scientific-figure` 先写 design_spec：一句话结论、实体清单（名称/类别/颜色）、关系清单、区室、阅读方向、4–6 个区域。关系约定：激活 → 实心箭头，抑制 ⊣ 平头线，转运/转化 → 虚线箭头，结合 = 无箭头细线，反馈 = 弧形箭头。配色最多 5 个语义色：主通路 #3B6FB6，抑制/损伤 #C8553D，代谢物 #E2A33B，区室底 #EEF2F7，文字和线条 #2B2B2B。拿不准的科学关系画成虚线加"?"，列在汇报里，不要编。

## 模式 A/B 都要遵守：保证 SVG 是干净的矢量

- 每个形状都显式设置纯色填充和纯色线条。不用阴影、发光、柔化边缘、渐变、三维效果、艺术字效果，这些在 SVG 里会被转成位图。
- 不插入图片。唯一例外是参考图里的显微照片等无法用形状表达的内容，且要裁到最小。
- 文字一个标签一个文本框，用系统常见字体（Arial / Helvetica / 微软雅黑），否则 SVG 在别的电脑上字体会变。
- 画完后运行 `ppt_helper.ps1 -Action lint`，有问题先修。

## 模式 C：用 Origin 画数据图

不需要 PowerPoint 插件。需要 Windows 上已激活的 Origin（2021 或更新），以及 Python 包 `originpro`、`pandas`、`openpyxl`。

### C1 检查环境
运行 `python <skill>/scripts/origin_check.py`。`connect`、`plot` 都是 OK 才继续；`svg_export` 失败时，交付改用 PDF 和 EMF，并告诉用户。

### C2 读懂数据，写 spec
1. 先打开用户的数据文件，列出列名、行数、数值范围，确认哪列是 x、哪些是 y、有没有 SD/SEM 列。
2. 选图型：随时间或浓度变化用 `linesymb`；分组比较用 `column` 加误差棒；两个连续变量的关系用 `scatter`；密集的连续曲线（光谱、XRD）用 `line`。
3. 写一个 JSON spec（字段见 `origin_plot.py` 开头的说明），保存在用户的数据旁边。坐标轴标题必须带单位，写成 `Time (h)` 这样。
4. 拿不准的事情要问用户，不要猜：误差是 SD 还是 SEM、n 是多少、要不要对数坐标、投稿期刊的尺寸要求。
5. 不改动、不平滑、不删除任何数据点。需要剔除异常值时，先问用户。

### C3 作图
运行 `python <skill>/scripts/origin_plot.py --spec spec.json --out-dir <输出目录> --pace 0.8`。录屏时用 `--pace 0.8`，Origin 窗口会一步一步出现：工作表 → 曲线 → 坐标轴 → 样式；平时用 `--pace 0`。可以先加 `--dry-run` 检查 spec 和数据，不连 Origin。

默认期刊样式：刻度字号 7pt，坐标轴标题 8pt，线宽 1pt，刻度朝外，无网格，无上边框和右边框，图例无边框；配色 `nature`，需要色盲友好时用 `colorblind`；单栏宽 3.5 英寸，双栏 7.2 英寸。

### C4 检查和修改
1. 打开导出的 PNG 自己看：文字有没有重叠，图例有没有挡住数据，坐标范围合不合适，误差棒在不在。
2. 读 `<name>_report.json`：`skipped` 里列出的是没设置成功的样式，其中误差棒失败要特别告诉用户。
3. 要修改时，优先改 spec 重新运行，保证可复现。只有 spec 管不到的细节（比如加显著性星号、标注箭头），才用 `op.lt_exec` 发 LabTalk 命令直接改，并把这些命令记录在汇报里。
4. 运行 `python <skill>/scripts/svg_check.py <输出>.svg`。

### C5 交付
`.opju`（用户可以在 Origin 里继续改）、`.svg`、`.pdf`、`.png`（2000px 宽），再加一段汇报：图型、用了哪些列、误差类型、跳过的样式、待用户确认的事项。保持 Origin 窗口打开，不要退出 Origin。

## 录屏节奏

- 每个区域画完停 1–2 秒再开始下一个，给剪辑留切点。比对（A4 第 2 步）会让画面闪一下，剪辑时剪掉即可。
- 模式 B 整图目标 2–4 分钟；模式 A 区域多时可以更长，后期快放。不要开 Persistent Mode 长时间自主运行。
- 不要用操作系统的鼠标键盘模拟，全部通过 MCP 工具画。

## 交付（模式 A/B）

1. `ppt_helper.ps1 -Action trace-off`，`ppt_helper.ps1 -Action lint` 通过。
2. `powerpoint_save` 保存 `.pptx`（另存，不覆盖用户原文件）。
3. `powershell -ExecutionPolicy Bypass -File <skill>/scripts/export_svg.ps1 -OutPath <输出>.svg`，记下它走的是哪条路线。
4. `python <skill>/scripts/svg_check.py <输出>.svg`：要求没有嵌入位图，文字是 `<text>`。如果文字被转成了轮廓，告诉用户装 Inkscape 或 LibreOffice 后重新导出。
5. 再导出一张 2000px 宽的 PNG 预览。
6. 汇报：模式、最终比对分数（模式 A）、对象数量、SVG 导出路线和检查结果、待用户确认的内容。
