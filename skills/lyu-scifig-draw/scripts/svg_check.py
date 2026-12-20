#!/usr/bin/env python3
"""检查导出的 SVG 是否是真正的矢量图。

用法：python svg_check.py fig1.svg
检查：是否嵌入了位图（<image>）、文字是 <text> 还是被转成了路径、各类元素数量、画布尺寸。
"""
import json, sys
import xml.etree.ElementTree as ET


def local(tag):
    return tag.rsplit("}", 1)[-1]


def main(path):
    root = ET.parse(path).getroot()
    counts = {}
    texts = []
    raster = []
    for el in root.iter():
        t = local(el.tag)
        counts[t] = counts.get(t, 0) + 1
        if t == "text":
            s = "".join(el.itertext()).strip()
            if s: texts.append(s)
        if t == "image":
            href = el.get("href") or el.get("{http://www.w3.org/1999/xlink}href") or ""
            raster.append(href[:60])
    shapes = sum(counts.get(k, 0) for k in ("path", "rect", "circle", "ellipse", "line", "polyline", "polygon"))
    res = {
        "file": path,
        "width": root.get("width"), "height": root.get("height"), "viewBox": root.get("viewBox"),
        "vector_shapes": shapes,
        "text_elements": len(texts),
        "text_sample": texts[:12],
        "embedded_raster_images": len(raster),
        "verdict": [],
    }
    if raster:
        res["verdict"].append(f"有 {len(raster)} 个嵌入位图：除非是参考图里的显微照片等，应改成矢量对象")
    if not texts:
        res["verdict"].append("没有 <text>：文字被转成了轮廓（不能直接改字）。要可编辑文字，请用 PowerPoint 原生 SVG 导出或装 Inkscape")
    if shapes == 0:
        res["verdict"].append("没有矢量图形，导出可能失败")
    if not res["verdict"]:
        res["verdict"].append("OK：纯矢量，文字是可编辑的 <text>")
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if shapes and not raster and texts else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
