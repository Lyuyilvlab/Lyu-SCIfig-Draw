#!/usr/bin/env python3
"""检查这台电脑能不能用 Python 操控 Origin。

用法：python origin_check.py
会依次检查：originpro 包、连接 Origin、版本号、能否建表画图、能否导出 SVG。
测试用的临时工作表和图会在检查结束时删除。
"""
import os, sys, tempfile, json

res = {}
try:
    import originpro as op
    res["originpro"] = "OK"
except ImportError:
    print(json.dumps({"originpro": "未安装：pip install originpro pandas openpyxl"}, ensure_ascii=False, indent=2))
    sys.exit(1)

try:
    if op.oext:
        op.set_show(True)
    res["origin_version"] = op.lt_float("@V")
    res["connect"] = "OK"
except Exception as e:
    res["connect"] = f"失败：{e}（确认 Origin 已安装并激活，且是 Windows）"
    print(json.dumps(res, ensure_ascii=False, indent=2)); sys.exit(1)

try:
    wks = op.new_sheet("w")
    wks.from_list(0, [0, 1, 2, 3], "x"); wks.from_list(1, [0, 1, 4, 9], "y")
    gp = op.new_graph(template="linesymb")
    gp[0].add_plot(wks, coly=1, colx=0); gp[0].rescale()
    res["plot"] = "OK"
    d = tempfile.mkdtemp()
    op.lt_exec(f'expGraph type:=svg path:="{d}" filename:="check" overwrite:=replace;')
    svg = os.path.join(d, "check.svg")
    res["svg_export"] = "OK" if os.path.exists(svg) and os.path.getsize(svg) > 200 else "失败：这个 Origin 版本可能不支持 SVG，改用 PDF/EMF"
    gp.destroy(); wks.get_book().destroy()
except Exception as e:
    res["plot"] = f"失败：{e}"

print(json.dumps(res, ensure_ascii=False, indent=2))
