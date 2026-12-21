#!/usr/bin/env python3
"""让 agent 一步一步操控用户已经打开的 Origin 窗口（Windows，前台可见）。

原理：通过 COM 的 Origin.ApplicationSI 连接用户手动打开的那个 Origin（没打开就启动一个可见的），
每条命令只做一件事，执行后 Origin 窗口立刻变化。agent 连续调用这些命令，就像人在 Origin 里操作。
不使用 originpro（它会另开一个后台 Origin 实例）。

依赖：pip install pywin32 pandas openpyxl

命令（每次调用做一步）：
  status                               连接 Origin，显示并置前，打印版本和打开的窗口
  front                                把 Origin 主窗口拉到前台并最大化
  new-book  --data F [--sheet S] [--name N]
            [--x COL] [--y COL,COL] [--yerr COL,COL] [--labels "Time (h)|Control|..."]
                                       新建工作簿，写入数据，设置长名称/单位/列属性（X/Y/Y误差）
  plot      --book N --y 2,3 [--x 1] [--yerr 4,5] [--type linesymb|line|scatter|column]
            [--template doubley] [--into GRAPH] [--layer 2] [--sheet 1]
                                       在新图（或已有图的第 N 层）里画出指定列；双 y 轴图先用
                                       --template doubley 画左轴，再 --into 图名 --layer 2 画右轴
  axis      [--graph G] [--layer 2] [--xtitle T] [--ytitle T] [--xlim a,b] [--ylim a,b] [--ylog]
  style     [--graph G] [--preset nature|colorblind|mono|soft] [--layer 2] [--offset 1]
                                       --offset 让右轴图层的颜色接着左轴往下排
                                       期刊样式：字号、线宽、刻度、去掉网格和上右边框、配色
  legend    [--graph G] [--off]
  merge     --graphs Graph1,Graph2,... --rows 2 --cols 3 [--width-in 7.2] [--height-in 5]
                                       把几张图拼成一个图板，自动加 a b c 面板标号
  lt        "LabTalk 代码"              执行任意 LabTalk（对当前激活窗口生效）
  snapshot  --out F.png [--graph G]     导出当前图的 PNG，供 agent 检查
  export    --out-base PATH [--graph G] [--formats svg,pdf,png]
  save      --out F.opju                保存项目

公共参数：--pace 秒（每个动作后停顿，需要放慢时用 0.6–1.0）
每条命令输出一行 JSON：{"ok": true/false, ...}，失败时有 "error"。
"""
import argparse, json, os, sys, time

PALETTES = {
    "nature": ["#3B6FB6", "#C8553D", "#E2A33B", "#5B9E6B", "#7B5EA7", "#2B2B2B"],
    "colorblind": ["#0072B2", "#D55E00", "#009E73", "#E69F00", "#CC79A7", "#56B4E9", "#000000"],
    "mono": ["#000000", "#555555", "#888888", "#BBBBBB"],
    # 柔和顶刊风（取自环境/能源类期刊常见配色）：鲑红、青绿、蓝、深红、深青、橙、棕、米色
    "soft": ["#F4A39A", "#8FD0CA", "#5B9BC8", "#B50C05", "#2F776F", "#F28C38", "#A0522D", "#F3D9B1"],
}
PLOT_CODE = {"line": 200, "scatter": 201, "linesymb": 202, "column": 203}
TEMPLATE = {"line": "line", "scatter": "scatter", "linesymb": "linesymb", "column": "column"}
COLTYPE = {"Y": 1, "YERR": 3, "X": 4}  # LabTalk wks.col.type


def out(**kw):
    print(json.dumps(kw, ensure_ascii=False), flush=True)


def connect():
    import win32com.client
    app = win32com.client.Dispatch("Origin.ApplicationSI")  # 连接已打开的 Origin，没有就启动
    try:
        app.Visible = 1  # MAINWND_SHOW
    except Exception:
        pass
    return app


def bring_front():
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    found = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def cb(hwnd, _):
        if user32.IsWindowVisible(hwnd):
            n = user32.GetWindowTextLengthW(hwnd)
            if n:
                buf = ctypes.create_unicode_buffer(n + 1)
                user32.GetWindowTextW(hwnd, buf, n + 1)
                t = buf.value
                if t.startswith("Origin") or " - Origin" in t or "OriginPro" in t:
                    found.append(hwnd)
        return True

    user32.EnumWindows(cb, 0)
    for h in found[:1]:
        user32.ShowWindow(h, 3)  # SW_MAXIMIZE
        user32.SetForegroundWindow(h)
    return bool(found)


def lt(app, code):
    ok = app.Execute(code)
    return bool(ok)


def lt_str(app, expr):
    app.Execute(f'__s$ = "{expr}";')
    return app.LTStr("__s$")


def hex_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def activate(app, name):
    if name:
        if not lt(app, f"win -a {name};"):
            raise RuntimeError(f"找不到窗口 {name}")


def cmd_status(app, a):
    front = bring_front()
    ver = app.LTVar("@V")
    lt(app, '__w$ = ""; doc -e P { __w$ = __w$ + "%H "; };')
    out(ok=True, origin_version=ver, foreground=front, windows=app.LTStr("__w$").split())


def cmd_front(app, a):
    out(ok=bring_front())


def cmd_new_book(app, a):
    import pandas as pd
    p = a.data
    ext = os.path.splitext(p)[1].lower()
    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(p, sheet_name=a.sheet or 0)
    elif ext in (".txt", ".tsv", ".dat"):
        df = pd.read_csv(p, sep=None, engine="python")
    else:
        df = pd.read_csv(p)
    cols = list(df.columns)
    name = app.CreatePage(2, a.name or "", "Origin")  # 2 = 工作表窗口
    lt(app, f"win -a {name}; wks.ncols = {len(cols)};")
    rows = df.astype(object).where(df.notna(), None).values.tolist()
    app.PutWorksheet(f"[{name}]1", rows, 0, 0)
    labels = a.labels.split("|") if a.labels else [str(c) for c in cols]
    for i, lab in enumerate(labels, start=1):
        long, unit = lab, ""
        if lab.endswith(")") and " (" in lab:
            k = lab.rfind(" (")
            long, unit = lab[:k], lab[k + 2:-1]
        lt(app, f'col({i})[L]$ = "{long}";' + (f' col({i})[U]$ = "{unit}";' if unit else ""))
    def idx(c):
        return cols.index(c) + 1 if not str(c).isdigit() else int(c)
    if a.x:
        lt(app, f"wks.col{idx(a.x)}.type = {COLTYPE['X']};")
    for c in (a.y.split(",") if a.y else []):
        lt(app, f"wks.col{idx(c)}.type = {COLTYPE['Y']};")
    for c in (a.yerr.split(",") if a.yerr else []):
        if c:
            lt(app, f"wks.col{idx(c)}.type = {COLTYPE['YERR']};")
    out(ok=True, book=name, rows=len(df), columns=cols)


def cmd_plot(app, a):
    ys = [int(v) for v in a.y.split(",")]
    errs = [int(v) if v else None for v in a.yerr.split(",")] if a.yerr else [None] * len(ys)
    code = PLOT_CODE[a.type]
    results = []
    graph = a.into
    for i, (y, e) in enumerate(zip(ys, errs)):
        rng = f"[{a.book}]{a.sheet}!({a.x},{y}" + (f",{e})" if e else ")")
        if graph:
            ogl = f"[{graph}]{a.layer}!"
        else:
            ogl = f"<new template:={a.template or TEMPLATE[a.type]}>"
        ok = lt(app, f"plotxy iy:={rng} plot:={code} ogl:={ogl};")
        if not graph:
            graph = lt_str(app, "%H")
        results.append({"y": y, "yerr": e, "ok": ok})
        time.sleep(a.pace)
    lt(app, f"win -a {graph}; page.active = {a.layer}; layer -a;")
    out(ok=all(r["ok"] for r in results), graph=graph, layer=a.layer, plots=results)


def cmd_merge(app, a):
    names = [g.strip() for g in a.graphs.split(",") if g.strip()]
    glist = '+char(10)$+'.join(f'"{g}"' for g in names)
    size = f" width:={a.width_in} height:={a.height_in} unit:=inch" if a.width_in and a.height_in else ""
    ok = lt(app, f"merge_graph option:=specified graphs:={glist} row:={a.rows} col:={a.cols} "
                 f"keep:=1 labeltext:=a labelposition:=tlo xgap:=6 ygap:=8{size};")
    merged = lt_str(app, "%H")
    out(ok=ok, merged_graph=merged, sources=names)


def cmd_axis(app, a):
    activate(app, a.graph)
    lt(app, f"page.active = {a.layer};")
    done = {}
    if a.xtitle:
        done["xtitle"] = lt(app, f'xb.text$ = "{a.xtitle}";')
    if a.ytitle:
        obj = "yr" if a.layer > 1 else "yl"  # 双 y 轴图的右轴标题对象是 yr
        done["ytitle"] = lt(app, f'{obj}.text$ = "{a.ytitle}";')
    if a.xlim:
        lo, hi = a.xlim.split(",")
        done["xlim"] = lt(app, f"layer.x.from = {lo}; layer.x.to = {hi};")
    if a.ylim:
        lo, hi = a.ylim.split(",")
        done["ylim"] = lt(app, f"layer.y.from = {lo}; layer.y.to = {hi};")
    if a.ylog:
        done["ylog"] = lt(app, "layer.y.type = 2; layer -a;")
    out(ok=all(done.values()) if done else True, applied=done)


def cmd_style(app, a):
    activate(app, a.graph)
    lt(app, f"page.active = {a.layer};")
    colors = PALETTES[a.preset]
    steps = [
        ("刻度字号", "layer.x.label.pt = 7; layer.y.label.pt = 7;"),
        ("坐标轴标题字号", "xb.fsize = 8; yl.fsize = 8;"),
        ("刻度朝外", "layer.x.ticks = 5; layer.y.ticks = 5;"),
        ("去掉网格", "layer.x.showGrids = 0; layer.y.showGrids = 0;"),
        ("去掉上右边框", "layer.x2.showAxes = 0; layer.y2.showAxes = 0;"),
        ("坐标轴线宽", "layer.x.thickness = 1; layer.y.thickness = 1;"),
    ]
    nplots = int(app.LTVar("layer.numplot") or 0)
    for i in range(1, nplots + 1):
        r, g, b = hex_rgb(colors[(i - 1 + a.offset) % len(colors)])
        steps.append((f"第{i}条颜色", f"layer.plot{i}.color = color({r},{g},{b});"))
        steps.append((f"第{i}条线宽", f"layer.plot{i}.line.width = 1;"))
    res = {}
    for name, code in steps:
        res[name] = lt(app, code)
        time.sleep(a.pace)
    out(ok=all(res.values()), applied=res, plots=nplots)


def cmd_legend(app, a):
    activate(app, a.graph)
    if a.off:
        ok = lt(app, "label -r legend;")
    else:
        ok = lt(app, "legend -r; legend.fsize = 7; legend.showframe = 0;")
    out(ok=ok)


def cmd_lt(app, a):
    out(ok=lt(app, a.code), code=a.code)


def export(app, graph, path, fmt, width_px=None):
    folder, fname = os.path.split(os.path.splitext(os.path.abspath(path))[0])
    os.makedirs(folder, exist_ok=True)
    size = f" tr1.unit:=2 tr1.width:={width_px}" if width_px else ""
    lt(app, f'expGraph type:={fmt} path:="{folder}" filename:="{fname}" overwrite:=replace{size};')
    f = os.path.join(folder, f"{fname}.{fmt}")
    return f if os.path.exists(f) else None


def cmd_snapshot(app, a):
    activate(app, a.graph)
    f = export(app, a.graph, a.out, "png", 1600)
    out(ok=bool(f), png=f)


def cmd_export(app, a):
    activate(app, a.graph)
    files = {}
    for fmt in a.formats.split(","):
        files[fmt] = export(app, a.graph, a.out_base, fmt, 2000 if fmt == "png" else None)
    out(ok=all(files.values()), files=files)


def cmd_save(app, a):
    p = os.path.abspath(a.out)
    ok = lt(app, f'save "{p}";')
    out(ok=ok and os.path.exists(p), opju=p)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pace", type=float, default=0.0)
    sp = ap.add_subparsers(dest="cmd", required=True)
    sp.add_parser("status"); sp.add_parser("front")
    p = sp.add_parser("new-book"); p.add_argument("--data", required=True); p.add_argument("--sheet"); p.add_argument("--name")
    p.add_argument("--x"); p.add_argument("--y"); p.add_argument("--yerr"); p.add_argument("--labels")
    p = sp.add_parser("plot"); p.add_argument("--book", required=True); p.add_argument("--y", required=True); p.add_argument("--x", default="1")
    p.add_argument("--yerr"); p.add_argument("--type", default="linesymb", choices=list(PLOT_CODE)); p.add_argument("--into")
    p.add_argument("--template"); p.add_argument("--layer", type=int, default=1); p.add_argument("--sheet", default="1")
    p = sp.add_parser("merge"); p.add_argument("--graphs", required=True); p.add_argument("--rows", type=int, required=True)
    p.add_argument("--cols", type=int, required=True); p.add_argument("--width-in", type=float); p.add_argument("--height-in", type=float)
    p = sp.add_parser("axis"); p.add_argument("--graph"); p.add_argument("--xtitle"); p.add_argument("--ytitle")
    p.add_argument("--xlim"); p.add_argument("--ylim"); p.add_argument("--ylog", action="store_true")
    p.add_argument("--layer", type=int, default=1)
    p = sp.add_parser("style"); p.add_argument("--graph"); p.add_argument("--preset", default="nature", choices=list(PALETTES))
    p.add_argument("--layer", type=int, default=1); p.add_argument("--offset", type=int, default=0)
    p = sp.add_parser("legend"); p.add_argument("--graph"); p.add_argument("--off", action="store_true")
    p = sp.add_parser("lt"); p.add_argument("code")
    p = sp.add_parser("snapshot"); p.add_argument("--out", required=True); p.add_argument("--graph")
    p = sp.add_parser("export"); p.add_argument("--out-base", required=True); p.add_argument("--graph"); p.add_argument("--formats", default="svg,pdf,png")
    p = sp.add_parser("save"); p.add_argument("--out", required=True)
    a = ap.parse_args()
    if sys.platform != "win32":
        out(ok=False, error="只能在 Windows 上操控 Origin"); sys.exit(1)
    try:
        app = connect()
        globals()["cmd_" + a.cmd.replace("-", "_")](app, a)
        time.sleep(a.pace)
    except Exception as e:
        out(ok=False, error=str(e)); sys.exit(1)


if __name__ == "__main__":
    main()
