#!/usr/bin/env python3
"""测量参考图：尺寸、建议幻灯片尺寸、像素到磅的换算、主色，并输出带坐标网格的参考图。

用法：
  python ref_probe.py 参考图.png --out-dir 输出目录 [--slide-width-in 13.333] [--grid 20]

输出：
  probe.json        尺寸、换算系数、主色
  ref_grid.png      叠加了坐标网格（单位：磅 pt，PowerPoint 的坐标单位）的参考图，供模型读取位置
"""
import argparse, json, os
from PIL import Image, ImageDraw, ImageFont

PPT_MAX_IN = 56.0


def dominant_colors(img, n=8):
    small = img.convert("RGB").copy()
    small.thumbnail((300, 300))
    q = small.quantize(colors=n, method=Image.Quantize.MEDIANCUT)
    pal = q.getpalette()[: n * 3]
    counts = sorted(q.getcolors(), reverse=True)
    total = sum(c for c, _ in counts)
    out = []
    for c, idx in counts:
        r, g, b = pal[idx * 3: idx * 3 + 3]
        out.append({"hex": f"#{r:02X}{g:02X}{b:02X}", "share": round(c / total, 4)})
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("image")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--slide-width-in", type=float, default=13.333,
                    help="幻灯片宽度（英寸），默认 13.333 = 16:9 宽屏")
    ap.add_argument("--grid", type=int, default=20, help="网格线条数（宽度方向）")
    a = ap.parse_args()
    os.makedirs(a.out_dir, exist_ok=True)

    img = Image.open(a.image).convert("RGB")
    w, h = img.size
    aspect = w / h
    sw_in = a.slide_width_in
    sh_in = sw_in / aspect
    if sh_in > PPT_MAX_IN:
        sh_in = PPT_MAX_IN
        sw_in = sh_in * aspect
    sw_pt, sh_pt = sw_in * 72, sh_in * 72
    scale = sw_pt / w  # pt per px

    # 网格图
    g = img.copy()
    d = ImageDraw.Draw(g, "RGBA")
    try:
        font = ImageFont.truetype("arial.ttf", max(10, w // 90))
    except OSError:
        font = ImageFont.load_default()
    step_px = w / a.grid
    i = 0
    while i * step_px <= w:
        x = i * step_px
        d.line([(x, 0), (x, h)], fill=(255, 0, 0, 70 if i % 5 else 140), width=1)
        if i % 2 == 0:
            d.text((x + 2, 2), f"{x * scale:.0f}", fill=(200, 0, 0, 255), font=font)
        i += 1
    j = 0
    while j * step_px <= h:
        y = j * step_px
        d.line([(0, y), (w, y)], fill=(0, 0, 255, 70 if j % 5 else 140), width=1)
        if j % 2 == 0:
            d.text((2, y + 2), f"{y * scale:.0f}", fill=(0, 0, 200, 255), font=font)
        j += 1
    g.save(os.path.join(a.out_dir, "ref_grid.png"))

    info = {
        "reference_px": [w, h],
        "aspect_ratio": round(aspect, 5),
        "suggested_slide_in": [round(sw_in, 3), round(sh_in, 3)],
        "suggested_slide_pt": [round(sw_pt, 2), round(sh_pt, 2)],
        "pt_per_px": round(scale, 6),
        "how_to_convert": "PowerPoint 坐标(pt) = 参考图像素坐标(px) × pt_per_px；先把幻灯片尺寸设成 suggested_slide_pt",
        "dominant_colors": dominant_colors(img),
        "grid_image": os.path.join(a.out_dir, "ref_grid.png"),
    }
    with open(os.path.join(a.out_dir, "probe.json"), "w", encoding="utf-8") as f:
        json.dump(info, f, ensure_ascii=False, indent=2)
    print(json.dumps(info, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
