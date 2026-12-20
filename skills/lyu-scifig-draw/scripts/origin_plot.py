#!/usr/bin/env python3
"""用 Origin（OriginPro 2021+，Windows）把实验数据画成期刊风格的数据图，并导出 OPJU / SVG / PNG / PDF。

依赖：Windows 上已安装并激活的 Origin；Python 包 originpro、pandas、openpyxl（读 xlsx 时）。
  pip install originpro pandas openpyxl

用法：
  python origin_plot.py --spec 图的说明.json --out-dir 输出目录 [--pace 0.8] [--dry-run]

--dry-run 只检查 spec 和数据，不连接 Origin（任何电脑都能跑）。
--pace    每一步之间停顿的秒数，录屏时用 0.6–1.0，平时用 0。

spec 示例（JSON）：
{
  "data": "D:/data/xrd.csv",            # csv / xlsx / txt（制表符分隔）
  "sheet": null,                          # xlsx 的工作表名，可省略
  "type": "line",                         # line | scatter | linesymb | column
  "x": "Time",                            # x 列名
  "y": ["Control", "Treated"],            # 一个或多个 y 列名
  "yerr": ["Control_SD", "Treated_SD"],   # 可省略；与 y 一一对应，没有的写 null
  "xlabel": "Time (h)",                   # 坐标轴标题，单位放括号里
  "ylabel": "Relative expression",
  "xlim": [0, 48], "ylim": null,          # 可省略
  "ylog": false,
  "legend": true,
  "style": "nature",                      # nature | colorblind | mono
  "size_in": [3.5, 2.6],                  # 成图尺寸（英寸）：单栏约 3.5，双栏约 7.2
  "name": "fig2a"                         # 输出文件名
}
"""
import argparse, json, os, sys, time

PALETTES = {
    "nature": ["#3B6FB6", "#C8553D", "#E2A33B", "#5B9E6B", "#7B5EA7", "#2B2B2B"],
    "colorblind": ["#0072B2", "#D55E00", "#009E73", "#E69F00", "#CC79A7", "#56B4E9", "#000000"],
    "mono": ["#000000", "#555555", "#888888", "#BBBBBB"],
}
TEMPLATES = {"line": "line", "scatter": "scatter", "linesymb": "linesymb", "column": "column"}
PLOT_TYPES = {"line": 200, "scatter": 201, "linesymb": 202, "column": 203}  # Origin 绘图类型代码
FONT_PT = {"tick": 7, "title": 8, "legend": 7}
LINE_PT = 1.0


def log(msg):
    print(msg, flush=True)


def load_spec(path):
    with open(path, encoding="utf-8") as f:
        s = json.load(f)
    for k in ("data", "x", "y"):
        if k not in s:
            raise SystemExit(f"spec 缺少字段 {k}")
    if isinstance(s["y"], str):
        s["y"] = [s["y"]]
    s.setdefault("type", "linesymb")
    if s["type"] not in TEMPLATES:
        raise SystemExit(f"type 只能是 {list(TEMPLATES)}")
    s.setdefault("style", "nature")
    if s["style"] not in PALETTES:
        raise SystemExit(f"style 只能是 {list(PALETTES)}")
    s.setdefault("yerr", None)
    if s["yerr"] is not None and len(s["yerr"]) != len(s["y"]):
        raise SystemExit("yerr 的个数要和 y 一样，没有误差的写 null")
    s.setdefault("legend", len(s["y"]) > 1)
    s.setdefault("size_in", [3.5, 2.6])
    s.setdefault("name", os.path.splitext(os.path.basename(s["data"]))[0])
    return s


def load_data(s):
    import pandas as pd
    p = s["data"]
    ext = os.path.splitext(p)[1].lower()
    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(p, sheet_name=s.get("sheet") or 0)
    elif ext in (".txt", ".tsv", ".dat"):
        df = pd.read_csv(p, sep=None, engine="python")
    else:
        df = pd.read_csv(p)
    need = [s["x"]] + s["y"] + [c for c in (s["yerr"] or []) if c]
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise SystemExit(f"数据里找不到这些列：{missing}；现有列：{list(df.columns)}")
    df = df[need]
    bad = [c for c in need if not pd.api.types.is_numeric_dtype(df[c])]
    if bad:
        raise SystemExit(f"这些列不是数字：{bad}")
    return df


def split_label(text):
    """'Time (h)' -> ('Time', 'h')，用于 Origin 的长名称和单位。"""
    if text and text.endswith(")") and " (" in text:
        i = text.rfind(" (")
        return text[:i], text[i + 2:-1]
    return text or "", ""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--pace", type=float, default=0.0)
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    s = load_spec(a.spec)
    df = load_data(s)
    log(f"数据 OK：{len(df)} 行，x={s['x']}，y={s['y']}")
    os.makedirs(a.out_dir, exist_ok=True)
    out_base = os.path.abspath(os.path.join(a.out_dir, s["name"]))
    if a.dry_run:
        log(f"dry-run 结束：将输出 {out_base}.opju / .svg / .png / .pdf")
        return

    import originpro as op

    def pause():
        if a.pace > 0:
            time.sleep(a.pace)

    applied, skipped = [], []

    def step(name, fn):
        try:
            fn()
            applied.append(name)
        except Exception as e:  # 单个样式失败不影响出图
            skipped.append(f"{name}: {e}")
        pause()

    if op.oext:
        op.set_show(True)

    # 1. 工作表
    wks = op.new_sheet("w")
    wks.from_df(df)
    xl, xu = split_label(s.get("xlabel") or s["x"])
    wks.set_label(0, xl, "L")
    if xu:
        wks.set_label(0, xu, "U")
    wks.cols_axis("X", c1=0, c2=0)
    for i, ycol in enumerate(s["y"]):
        idx = 1 + i
        wks.cols_axis("Y", c1=idx, c2=idx)
    if s["yerr"]:
        base = 1 + len(s["y"])
        for j, ec in enumerate([c for c in s["yerr"] if c]):
            wks.cols_axis("E", c1=base + j, c2=base + j)
    log("工作表已写入"); pause()

    # 2. 图
    gp = op.new_graph(template=TEMPLATES[s["type"]])
    gl = gp[0]
    colors = PALETTES[s["style"]]
    err_cols = s["yerr"] or [None] * len(s["y"])
    err_index = {}
    if s["yerr"]:
        k = 1 + len(s["y"])
        for c in s["yerr"]:
            if c:
                err_index[c] = k
                k += 1
    plots = []
    for i, (ycol, ecol) in enumerate(zip(s["y"], err_cols)):
        kwargs = dict(coly=1 + i, colx=0, type=PLOT_TYPES[s["type"]])
        if ecol:
            kwargs["colyerr"] = err_index[ecol]
        try:
            p = gl.add_plot(wks, **kwargs)
        except TypeError:
            kwargs.pop("colyerr", None)
            p = gl.add_plot(wks, **kwargs)
            skipped.append(f"误差棒 {ecol}: 这个版本的 originpro 不支持 colyerr，请在 Origin 里手动加")
        plots.append(p)
        step(f"颜色 {ycol}", lambda p=p, c=colors[i % len(colors)]: setattr(p, "color", c))
        if s["type"] in ("line", "linesymb"):
            step(f"线宽 {ycol}", lambda p=p: p.set_cmd("-w", int(LINE_PT * 500)))
        if s["type"] in ("scatter", "linesymb"):
            step(f"符号 {ycol}", lambda p=p, i=i: (setattr(p, "symbol_kind", 2 + i % 6), setattr(p, "symbol_size", 6)))
        log(f"已画出 {ycol}")
    gl.rescale(); pause()

    # 3. 坐标轴
    step("x 轴标题", lambda: setattr(gl.axis("x"), "title", s.get("xlabel") or s["x"]))
    step("y 轴标题", lambda: setattr(gl.axis("y"), "title", s.get("ylabel") or s["y"][0]))
    if s.get("xlim"):
        step("x 范围", lambda: gl.set_xlim(*s["xlim"]))
    if s.get("ylim"):
        step("y 范围", lambda: gl.set_ylim(*s["ylim"]))
    if s.get("ylog"):
        step("y 对数", lambda: setattr(gl, "yscale", 2))

    # 4. 期刊样式（LabTalk）
    lt = [
        f"layer.x.label.pt={FONT_PT['tick']}", f"layer.y.label.pt={FONT_PT['tick']}",
        f"xb.fsize={FONT_PT['title']}", f"yl.fsize={FONT_PT['title']}",
        "layer.x.ticks=5", "layer.y.ticks=5",  # 刻度朝外
        "layer.x.showGrids=0", "layer.y.showGrids=0",
        "layer.x2.showAxes=0", "layer.y2.showAxes=0",  # 不要上、右边框
    ]
    for cmd in lt:
        step(f"LabTalk {cmd}", lambda cmd=cmd: op.lt_exec(cmd))
    if s["legend"]:
        def legend():
            lg = gl.label("Legend")
            lg.set_int("showframe", 0)
            op.lt_exec(f"legend.fsize={FONT_PT['legend']}")
        step("图例", legend)
    else:
        step("去掉图例", lambda: op.lt_exec("label -r legend"))

    # 5. 导出
    w_in, h_in = s["size_in"]
    gp.activate() if hasattr(gp, "activate") else None
    folder, fname = os.path.dirname(out_base), os.path.basename(out_base)
    for t in ("svg", "pdf", "png"):
        size = "tr1.unit:=2 tr1.width:=2000" if t == "png" else f"tr1.unit:=0 tr1.width:={w_in}"
        cmd = (f'expGraph type:={t} path:="{folder}" filename:="{fname}" '
               f'overwrite:=replace {size};')
        step(f"导出 {t}", lambda cmd=cmd: op.lt_exec(cmd))
    step("保存 OPJU", lambda: op.save(out_base + ".opju"))

    outs = {t: out_base + "." + t for t in ("opju", "svg", "pdf", "png")}
    report = {"outputs": {k: v for k, v in outs.items() if os.path.exists(v)},
              "missing_outputs": [v for v in outs.values() if not os.path.exists(v)],
              "applied": applied, "skipped": skipped}
    with open(out_base + "_report.json", "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    log(json.dumps(report, ensure_ascii=False, indent=2))
    # 不调用 op.exit()：保持 Origin 打开，方便用户继续修改和录屏收尾


if __name__ == "__main__":
    main()
