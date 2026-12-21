# Lyu-SCIfig-Draw

让 AI agent 操控 PowerPoint 和 Origin 画科研图：用 PowerPoint **照参考图精准还原**或**按描述画机制图**，用 Origin **把实验数据画成期刊风格的数据图**，最后都能导出**可编辑的 SVG**。为 Codex + GPT-6.3 Astra 优化，也适用于其他支持 Agent Skills 的 agent。

An Agent Skill that drives live PowerPoint and OriginPro (Windows): redraw scientific figures from a reference image, draw mechanism diagrams, or plot experimental data in journal style, then export clean, editable SVG.

## 功能

- **精准还原**：测量参考图（比例、像素→PPT 坐标换算、主色），把参考图变浅铺在底层当描图纸，分区域绘制；每画完一块就和原图逐格比对，自动定位漏画、多画、颜色不对的位置并修正，全图达到 0.9 分才算通过。
- **按描述画图**：先出设计稿（实体、关系、区室、配色），再分区域绘制；统一激活/抑制/转运箭头规范和配色。
- **Origin 数据图**：agent 接管你已经打开的 Origin 窗口，在前台一步一步建表、出图、改坐标轴、调样式（不是后台跑脚本）。读你的 CSV/Excel，按期刊规范（7–8pt 字号、1pt 线宽、刻度朝外、无上右边框、色盲友好配色、单栏/双栏尺寸）画折线、散点、柱状和误差棒图，支持双 y 轴；多个面板可以自动拼成带 a、b、c 标号的图板，并按参考图复现配色。导出 OPJU（可在 Origin 里继续改）、SVG、PDF、PNG。
- **SVG 导出**：优先用 PowerPoint 自带 SVG 导出，失败时依次用 Inkscape、LibreOffice、pdftocairo 兜底；导出后自动检查有没有混进位图、文字能否编辑。

## 安装

### 1. 安装本 skill

用 [skills CLI](https://github.com/vercel-labs/skills)：

```bash
npx skills add Lyuyilvlab/Lyu-SCIfig-Draw
```

或者直接对 Codex / Claude Code 说：

> 请安装 https://github.com/Lyuyilvlab/Lyu-SCIfig-Draw 里的 skill（skills/lyu-scifig-draw 目录）。

手动安装：把 `skills/lyu-scifig-draw` 整个文件夹复制到 `~/.codex/skills/`（Codex）或 `~/.claude/skills/`（Claude Code）。

### 2. 安装绘图后端

**PowerPoint 模式（A/B）需要：**

本 skill 通过 [icebird1998/scientific-illustrator](https://github.com/icebird1998/scientific-illustrator)（MIT）的 PowerPoint MCP 工具实际作画。在 Codex 里发：

> 请安装 https://github.com/icebird1998/scientific-illustrator。把仓库根目录注册为 Codex Marketplace，然后安装 scientific-illustrator@scientific-illustrator-tools。完成后提醒我重启 Codex。

**Origin 模式（C）需要：** Windows 上已激活的 Origin / OriginPro，以及 `pip install pywin32 pandas openpyxl`。用之前先把 Origin 打开。不需要上面的 PowerPoint 插件。

### 3. 环境要求

- Windows + Microsoft 365 版 PowerPoint（模式 A/B）
- Windows + OriginPro 2021+（模式 C）
- Python 3.9+（脚本用到 Pillow、numpy）
- 可选：[Inkscape](https://inkscape.org) 或 LibreOffice，作为 SVG 导出兜底

## 使用

照参考图还原（先把参考图发给 agent）：

```text
用 $lyu-scifig-draw 模式 A，在 PowerPoint 里精准还原我上传的这张图。
先测量参考图、把幻灯片设成同样比例，给我看 reconstruction_spec，
然后铺描图底图，分区域前台绘制，每个区域画完都跑一次比对并修正，
全图比对通过后保存 PPTX，导出 SVG 并检查。
```

按描述画新图：

```text
用 $lyu-scifig-draw 模式 B，在 PowerPoint 里画一张"铁死亡核心机制图"：
System Xc⁻ 摄入胱氨酸 → GSH 合成 → GPX4 清除脂质过氧化物；铁离子经 Fenton 反应促进脂质过氧化；
Erastin 抑制 System Xc⁻，RSL3 抑制 GPX4。先给我 design_spec，再分区域绘制，最后保存 PPTX 并导出 SVG。
```

用 Origin 画数据图：

```text
我已经打开了 Origin。用 $lyu-scifig-draw 模式 C，在前台操控 Origin，把 D:\data\qpcr.xlsx 里的数据画成期刊风格的折线图：
x 是 Time，y 是 Control 和 Treated，误差列是 Control_SD 和 Treated_SD（SD，n=3）。
单栏尺寸，导出 OPJU、SVG 和 PNG。
```

## 目录

```
skills/lyu-scifig-draw/
├── SKILL.md              # agent 读取的流程
└── scripts/
    ├── ref_probe.py      # 测量参考图，生成坐标网格图
    ├── compare.py        # 导出图与参考图逐格比对
    ├── ppt_helper.ps1    # 幻灯片尺寸、描图底图、效果检查
    ├── export_svg.ps1    # 导出 SVG（多路线兜底）
    ├── svg_check.py      # 检查 SVG 是否纯矢量
    └── origin_live.py    # 前台一步一步操控 Origin
```

## 状态

早期版本。参考图测量、比对、SVG 检查脚本已用测试图验证；PowerShell 脚本和 Origin 脚本需要在 Windows + PowerPoint / Origin 上实测，欢迎提 issue 反馈。

## 许可

MIT
