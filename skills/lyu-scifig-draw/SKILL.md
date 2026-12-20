---
name: lyu-scifig-draw
description: 让 AI agent（为 Codex + GPT-6.3 Astra 优化）操控可见的 PowerPoint，现场画科研机制图、通路图、图形摘要，或照着参考图精准还原，最后导出可编辑的 SVG。用户说"照这张图画""还原这张机制图""现场画一张机制图""导出 SVG"时使用。
---

# Lyu-SCIfig-Draw：AI 操控 PowerPoint 画科研图

这是"导演层"skill：真正操作 PowerPoint 的是 icebird1998/scientific-illustrator 插件的 `powerpoint_*` MCP 工具。本 skill 负责四件事：精准还原的流程、比对和修正的量化标准、适合录屏的节奏、SVG 交付。

本目录的脚本（`<skill>` 指本 skill 的目录）：
- `scripts/ref_probe.py`：量参考图，给出幻灯片尺寸、像素→磅换算、主色，生成带坐标网格的参考图。
- `scripts/ppt_helper.ps1`：设置幻灯片尺寸、开关描图底图、检查会变成位图的效果。
- `scripts/compare.py`：把导出图和参考图逐格比对，给出分数、整体偏移和需要修的区域（带 PPT 坐标）。
- `scripts/export_svg.ps1`：把幻灯片导出为 SVG。
- `scripts/svg_check.py`：检查 SVG 是否纯矢量、文字是否可编辑。

Python 脚本需要 Pillow 和 numpy；缺的话在本目录建虚拟环境安装，不要动用户的全局 Python。

只用 PowerPoint，不用 WPS、draw.io 或 Illustrator。

## 第 0 步：连接和准备（不出镜）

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

## 两种模式都要遵守：保证 SVG 是干净的矢量

- 每个形状都显式设置纯色填充和纯色线条。不用阴影、发光、柔化边缘、渐变、三维效果、艺术字效果，这些在 SVG 里会被转成位图。
- 不插入图片。唯一例外是参考图里的显微照片等无法用形状表达的内容，且要裁到最小。
- 文字一个标签一个文本框，用系统常见字体（Arial / Helvetica / 微软雅黑），否则 SVG 在别的电脑上字体会变。
- 画完后运行 `ppt_helper.ps1 -Action lint`，有问题先修。

## 录屏节奏

- 每个区域画完停 1–2 秒再开始下一个，给剪辑留切点。比对（A4 第 2 步）会让画面闪一下，剪辑时剪掉即可。
- 模式 B 整图目标 2–4 分钟；模式 A 区域多时可以更长，后期快放。不要开 Persistent Mode 长时间自主运行。
- 不要用操作系统的鼠标键盘模拟，全部通过 MCP 工具画。

## 交付

1. `ppt_helper.ps1 -Action trace-off`，`ppt_helper.ps1 -Action lint` 通过。
2. `powerpoint_save` 保存 `.pptx`（另存，不覆盖用户原文件）。
3. `powershell -ExecutionPolicy Bypass -File <skill>/scripts/export_svg.ps1 -OutPath <输出>.svg`，记下它走的是哪条路线。
4. `python <skill>/scripts/svg_check.py <输出>.svg`：要求没有嵌入位图，文字是 `<text>`。如果文字被转成了轮廓，告诉用户装 Inkscape 或 LibreOffice 后重新导出。
5. 再导出一张 2000px 宽的 PNG 预览。
6. 汇报：模式、最终比对分数（模式 A）、对象数量、SVG 导出路线和检查结果、待用户确认的内容。
