#!/usr/bin/env python3
"""比对 PowerPoint 导出图和参考图，找出没还原准的区域。

用法：
  python compare.py 参考图.png 导出图.png --out-dir 输出目录 [--cols 12 --rows 8] [--pt-per-px 0.5]

输出：
  report.json   总分、整体偏移、最差的格子（带 pt 坐标，可直接对应到 PPT 里的位置）
  overlay.png   导出图半透明叠在参考图上，不合格的格子标红
  side_by_side.png  左参考、右导出

判定（每个格子）：
  edge_recall    参考图里的线条/边缘，有多少在导出图附近 3px 内也出现（漏画、画歪会降低）
  edge_precision 导出图里的线条，有多少在参考图里也有（多画、画错位置会降低）
  color_diff     平均颜色差（0-255），配色不对会升高
"""
import argparse, json, os
import numpy as np
from PIL import Image, ImageDraw


def load(path, size=None):
    im = Image.open(path).convert("RGB")
    if size and im.size != size:
        im = im.resize(size, Image.LANCZOS)
    return im


def edges(gray, thr=None):
    gx = np.zeros_like(gray); gy = np.zeros_like(gray)
    gx[:, 1:-1] = gray[:, 2:] - gray[:, :-2]
    gy[1:-1, :] = gray[2:, :] - gray[:-2, :]
    mag = np.hypot(gx, gy)
    if thr is None:
        thr = max(20.0, np.percentile(mag, 90))
    return mag > thr


def dilate(mask, r):
    out = mask.copy()
    for dy in range(-r, r + 1):
        for dx in range(-r, r + 1):
            out |= np.roll(np.roll(mask, dy, 0), dx, 1)
    return out


def global_shift(a, b):
    """相位相关估计整体平移（px）：正值表示导出图相对参考图向右/下偏。"""
    A = np.fft.fft2(a - a.mean()); B = np.fft.fft2(b - b.mean())
    R = A.conj() * B
    R /= np.abs(R) + 1e-9
    r = np.fft.ifft2(R).real
    y, x = np.unravel_index(np.argmax(r), r.shape)
    h, w = a.shape
    if y > h // 2: y -= h
    if x > w // 2: x -= w
    return int(x), int(y)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("reference"); ap.add_argument("render")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--cols", type=int, default=12); ap.add_argument("--rows", type=int, default=8)
    ap.add_argument("--pt-per-px", type=float, default=None, help="来自 ref_probe.py 的 pt_per_px，用于把格子换算成 PPT 坐标")
    ap.add_argument("--tol", type=int, default=3, help="边缘容差 px")
    a = ap.parse_args()
    os.makedirs(a.out_dir, exist_ok=True)

    ref = load(a.reference)
    W, H = ref.size
    # 长边限制到 1600px，加速并统一尺度
    s = min(1.0, 1600 / max(W, H))
    size = (max(1, int(W * s)), max(1, int(H * s)))
    ref = ref.resize(size, Image.LANCZOS)
    ren = load(a.render, size)
    pt_per_px = (a.pt_per_px / s) if a.pt_per_px else None

    R = np.asarray(ref, dtype=np.float32); X = np.asarray(ren, dtype=np.float32)
    rg = R.mean(2); xg = X.mean(2)
    er, ex = edges(rg), edges(xg)
    er_d, ex_d = dilate(er, a.tol), dilate(ex, a.tol)
    shift = global_shift(rg, xg)

    w, h = size
    cw, ch = w / a.cols, h / a.rows
    cells = []
    for j in range(a.rows):
        for i in range(a.cols):
            x0, y0, x1, y1 = int(i * cw), int(j * ch), int((i + 1) * cw), int((j + 1) * ch)
            sr, sx = er[y0:y1, x0:x1], ex[y0:y1, x0:x1]
            nr, nx = sr.sum(), sx.sum()
            recall = float((sr & ex_d[y0:y1, x0:x1]).sum() / nr) if nr > 20 else 1.0
            prec = float((sx & er_d[y0:y1, x0:x1]).sum() / nx) if nx > 20 else 1.0
            cdiff = float(np.abs(R[y0:y1, x0:x1] - X[y0:y1, x0:x1]).mean())
            score = 0.4 * recall + 0.4 * prec + 0.2 * max(0.0, 1 - cdiff / 60)
            cell = {"col": i, "row": j, "score": round(score, 3), "edge_recall": round(recall, 3),
                    "edge_precision": round(prec, 3), "color_diff": round(cdiff, 1),
                    "box_px_in_reference": [round(x0 / s), round(y0 / s), round(x1 / s), round(y1 / s)]}
            if pt_per_px:
                cell["box_pt_in_slide"] = [round(v * pt_per_px, 1) for v in (x0, y0, x1, y1)]
            hint = []
            if recall < 0.85: hint.append("漏画或位置不对")
            if prec < 0.85: hint.append("多画或画到别处")
            if cdiff > 25: hint.append("颜色/填充不一致")
            cell["hint"] = "；".join(hint)
            cells.append(cell)

    overall = float(np.mean([c["score"] for c in cells]))
    bad = sorted([c for c in cells if c["hint"]], key=lambda c: c["score"])

    ov = Image.blend(ref, ren, 0.5).convert("RGBA")
    d = ImageDraw.Draw(ov, "RGBA")
    for c in bad:
        x0, y0 = c["col"] * cw, c["row"] * ch
        d.rectangle([x0, y0, x0 + cw, y0 + ch], fill=(255, 0, 0, 60), outline=(255, 0, 0, 200), width=2)
    ov.convert("RGB").save(os.path.join(a.out_dir, "overlay.png"))
    sb = Image.new("RGB", (w * 2 + 10, h), "white"); sb.paste(ref, (0, 0)); sb.paste(ren, (w + 10, 0))
    sb.save(os.path.join(a.out_dir, "side_by_side.png"))

    report = {
        "overall_score": round(overall, 3),
        "pass": overall >= 0.9 and not any(c["score"] < 0.75 for c in cells),
        "global_shift_px_in_reference": [round(shift[0] / s), round(shift[1] / s)],
        "global_shift_note": "非零说明整体偏移：先整体平移所有对象再修局部",
        "bad_cells": bad[:15],
        "overlay": os.path.join(a.out_dir, "overlay.png"),
    }
    with open(os.path.join(a.out_dir, "report.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({k: report[k] for k in ("overall_score", "pass", "global_shift_px_in_reference")}, ensure_ascii=False))
    for c in bad[:8]:
        print(f"  格子({c['col']},{c['row']}) 分数{c['score']} {c['hint']} 参考图px框{c['box_px_in_reference']}" +
              (f" PPT pt框{c['box_pt_in_slide']}" if 'box_pt_in_slide' in c else ""))


if __name__ == "__main__":
    main()
